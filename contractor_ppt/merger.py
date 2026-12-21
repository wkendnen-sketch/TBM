"""복사할 슬라이드의 관계를 따라 레이아웃, 마스터, 사진, 표, 차트 및 임베딩을 병합한다."""
from __future__ import annotations

import io
import os
import posixpath
import re
import shutil
import tempfile
import uuid
from collections import deque
from copy import deepcopy
from dataclasses import dataclass
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
from urllib.parse import quote, urldefrag
from lxml import etree as E
import pymupdf as pdf
from PIL import Image
from pptx import Presentation

from .work_fonts import preserve_work_fonts
from .documents import (WORK, Company, P, A, R, CT, PKG, NS, RID, convert, xml, xml_bytes, slide_data,
                       rel_path, resolve, PDF_LOCK)
from .report_colors import (ReportColors, apply_report_fills, expected_report_fills,
                            has_green_theme, saved_fills_match)

@dataclass(frozen=True)
class Item:
    key: str
    name: str
    company: Company | None
    kind: str
    path: Path          # 정규화된 PPTX 또는 인쇄된 PDF
    pages: int
    size: tuple[int, int] | None = None
    slide_numbers: tuple[int, ...] = ()  # 원본 1번 장부터 센 번호
    source_key: str = ""

def pdf_image(page):
    w, h = page.rect.width, page.rect.height
    if not w or not h:
        raise ValueError("PDF 페이지 크기가 올바르지 않습니다.")
    # 최대 긴 변 4800px. 작고 촘촘한 A4/A3 공정표에 약 300dpi를 사용한다.
    zoom = min(300/72, 4800/max(w, h))
    pix = page.get_pixmap(matrix=pdf.Matrix(zoom, zoom), colorspace=pdf.csRGB, alpha=False)
    return pix.tobytes("png")

def pdf_deck(item, size, dest):
    prs = Presentation()
    prs.slide_width, prs.slide_height = size
    with PDF_LOCK, pdf.open(item.path) as doc:
        if doc.needs_pass or len(doc) != item.pages:
            raise ValueError("PDF 페이지 수 또는 읽기 상태가 변경되었습니다.")
        for page in doc:
            w, h = page.rect.width, page.rect.height
            factor = min(size[0]/w, size[1]/h)
            cx, cy = round(w*factor), round(h*factor)
            slide = prs.slides.add_slide(prs.slide_layouts[6])
            slide.shapes.add_picture(io.BytesIO(pdf_image(page)), (size[0]-cx)//2, (size[1]-cy)//2, cx, cy)
    prs.save(dest)

def slide_backgrounds(path, directory):
    # 원본 배경만 PDF로 그린다. PPT 본문과 마스터의 도형은 네이티브 개체로 따로 복사한다.
    blank = directory/"backgrounds.pptx"
    with ZipFile(path) as src, ZipFile(blank, "w", ZIP_DEFLATED) as out:
        for entry in src.infolist():
            data = src.read(entry)
            if re.search(r"/(?:slides|slideLayouts|slideMasters)/[^/]+\.xml$", entry.filename):
                node = xml(data)
                for tree in node.findall("p:cSld/p:spTree", NS):
                    for child in list(tree):
                        if child.tag not in (f"{{{P}}}nvGrpSpPr", f"{{{P}}}grpSpPr"):
                            tree.remove(child)
                for el in node.findall("p:timing", NS):
                    node.remove(el)
                data = xml_bytes(node)
            out.writestr(entry, data)
    return convert(blank, directory, "pdf", impress=True)


def white_rect(tree, shape_id, x, y, w, h):
    if w <= 0 or h <= 0:
        return
    rect = tree.add_autoshape(shape_id, "여백", "rect", x, y, w, h)
    sp = rect.spPr
    sp.get_or_change_to_solidFill().get_or_change_to_srgbClr().val = "FFFFFF"
    sp.get_or_add_ln().get_or_change_to_noFill()
    # 기본 도형 스타일의 그림자 제거
    style = rect.find("p:style", NS)
    if style is not None:
        rect.remove(style)

def offset_drawing(root, dx, dy):
    for off in root.xpath(
        "./p:cSld/p:spTree/*/p:spPr/a:xfrm/a:off | "
        "./p:cSld/p:spTree/p:grpSp/p:grpSpPr/a:xfrm/a:off | "
        "./p:cSld/p:spTree/p:graphicFrame/p:xfrm/a:off", namespaces=NS):
        off.set("x", str(int(off.get("x"))+dx))
        off.set("y", str(int(off.get("y"))+dy))

def pad_native_slide(root, bg_page, dims, canvas, add_image_rel):
    from pptx.oxml import parse_xml
    w, h = dims
    W, H = canvas
    dx, dy = (W-w)//2, (H-h)//2
    cs = root.find("p:cSld", NS)
    old = cs.find("p:bg", NS)
    if old is not None:
        cs.remove(old)
    bg = E.Element(f"{{{P}}}bg")
    cs.insert(0, bg)
    props = E.SubElement(bg, f"{{{P}}}bgPr")
    # 단색 배경은 다시 이미지화하지 않아 편집할 수 있다.
    stream = io.BytesIO(pdf_image(bg_page))
    with Image.open(stream) as image:
        extrema = image.getextrema()
        if all(lo == hi for lo, hi in extrema):
            fill = E.SubElement(props, f"{{{A}}}solidFill")
            E.SubElement(fill, f"{{{A}}}srgbClr", val="".join(f"{lo:02X}" for lo, _ in extrema))
        else:
            factor = min(image.width/w, image.height/h, 4800/max(W, H))
            pw, ph = max(1, round(W*factor)), max(1, round(H*factor))
            padded = Image.new("RGB", (pw, ph), "white")
            image.thumbnail((max(1, round(w*factor)), max(1, round(h*factor))), Image.Resampling.LANCZOS)
            padded.paste(image, ((pw-image.width)//2, (ph-image.height)//2))
            data = io.BytesIO()
            padded.save(data, format="PNG")
            fill = E.SubElement(props, f"{{{A}}}blipFill")
            E.SubElement(fill, f"{{{A}}}blip", {f"{{{R}}}embed": add_image_rel(data.getvalue())})
            E.SubElement(E.SubElement(fill, f"{{{A}}}stretch"), f"{{{A}}}fillRect")
    E.SubElement(props, f"{{{A}}}effectLst")
    # 흰 여백에는 원본 페이지 밖에 있던 개체가 나타나지 않게 한다.
    old_tree = cs.find("p:spTree", NS)
    tree = parse_xml(E.tostring(old_tree))
    next_id = max([int(n) for n in tree.xpath(".//p:cNvPr/@id")]+[1])+1
    for v, (x, y, cx, cy) in enumerate([(0, 0, dx, H), (dx+w, 0, W-dx-w, H),
                                      (dx, 0, w, dy), (dx, dy+h, w, H-dy-h)]):
        white_rect(tree, next_id+v, x, y, cx, cy)
    cs.replace(old_tree, tree)

class Package:
    def __init__(self, out, base):
        self.out = out
        self.original = base
        self.taken = set(base.namelist())
        self.p = xml(base.read("ppt/presentation.xml"))
        self.r = xml(base.read("ppt/_rels/presentation.xml.rels"))
        self.ct = xml(base.read("[Content_Types].xml"))
        self.tables = xml(base.read("ppt/tableStyles.xml"))
        self.table_ids = {n.get("styleId"): E.tostring(n, method="c14n") for n in self.tables}
        self.default_types = {n.get("Extension"): n.get("ContentType") for n in self.ct if n.get("Extension")}
        self.slide_ids = self.p.find("p:sldIdLst", NS)
        if self.slide_ids is None:
            self.slide_ids = E.Element(f"{{{P}}}sldIdLst")
            self.p.find("p:sldSz", NS).addprevious(self.slide_ids)
        self.masters = self.p.find("p:sldMasterIdLst", NS)
        self.master_id = 2147500000
        self.counts = {}
        self.expected_paths = []
        self.expected_fills = {}

    def alloc(self, path):
        directory, base = posixpath.split(path)
        stem, ext = posixpath.splitext(base)
        prefix = re.sub(r"\d+$", "", stem) or "part"
        key = (directory, prefix, ext)
        n = self.counts.get(key, 0)
        while True:
            n += 1
            name = posixpath.join(directory, f"{prefix}{n}{ext}")
            if name not in self.taken:
                break
        self.counts[key] = n
        self.taken.add(name)
        return name

    def add_rel(self, rels, kind, target):
        n = len(rels)+1
        used = {r.get("Id") for r in rels}
        while f"rId{n}" in used:
            n += 1
        rid = f"rId{n}"
        E.SubElement(rels, f"{{{PKG}}}Relationship", Id=rid, Type=R+"/"+kind, Target=target)
        return rid

    def content_type(self, path, mime):
        ext = posixpath.splitext(path)[1][1:]
        if self.default_types.get(ext) != mime:
            E.SubElement(self.ct, f"{{{CT}}}Override", PartName="/"+quote(path, safe="/"), ContentType=mime)

    def new_master_id(self):
        self.master_id += 1
        return str(self.master_id)

    def import_deck(self, path, canvas, work, expected, work_material=False):
        with ZipFile(path) as src:
            slides, size = slide_data(src)
            if len(slides) != expected:
                raise ValueError("예상 슬라이드 수가 원본과 다릅니다.")
            if size == canvas:
                self.copy_graph(src, slides, size, canvas, None, work_material)
                return
            backgrounds = slide_backgrounds(path, work)
            with PDF_LOCK, pdf.open(backgrounds) as bg:
                if len(bg) != len(slides):
                    raise ValueError("혼합 비율의 원본 배경 페이지 수가 일치하지 않습니다.")
                self.copy_graph(src, slides, size, canvas, bg, work_material)

    def copy_graph(self, src, slides, size, canvas, bg, work_material):
        report_colors = ReportColors(src) if has_green_theme(src) else None
        manifest = xml(src.read("[Content_Types].xml"))
        from urllib.parse import unquote
        types = {unquote(t.get("PartName")[1:]): t.get("ContentType") for t in manifest if t.get("PartName")}
        defaults = {t.get("Extension"): t.get("ContentType") for t in manifest if t.get("Extension")}
        names = set(src.namelist())
        mapping = {"ppt/presentation.xml": "ppt/presentation.xml"}
        queue = deque()
        def map_part(path):
            if path not in mapping:
                if path not in names:
                    raise ValueError(f"문서 내부의 연결 파일이 없습니다 ({path}).")
                mapping[path] = self.alloc(path)
                queue.append(path)
            return mapping[path]
        def root_ref(part, kind):
            return self.add_rel(self.r, kind, posixpath.relpath(map_part(part), "ppt"))

        positions = {part: i for i, part in enumerate(slides)}
        for part in slides:
            rid = root_ref(part, "slide")
            E.SubElement(self.slide_ids, f"{{{P}}}sldId", {"id": str(256+len(self.slide_ids)), RID: rid})
            self.expected_paths.append(mapping[part])

        pres = xml(src.read("ppt/presentation.xml"))
        presrels = {r.get("Id"): r for r in xml(src.read(rel_path("ppt/presentation.xml")))}
        table_map = {}
        for rel in presrels.values():
            if not rel.get("Type", "").endswith("/tableStyles"):
                continue
            tbl = xml(src.read(resolve("ppt/presentation.xml", rel.get("Target"))))
            for st in tbl:
                key = st.get("styleId")
                value = E.tostring(st, method="c14n")
                if not key:
                    continue
                if key in self.table_ids:
                    if self.table_ids[key] == value:
                        continue
                    new = "{"+str(uuid.uuid4()).upper()+"}"
                    table_map[key] = new
                    st.set("styleId", new)
                    key = new
                self.tables.append(deepcopy(st))
                self.table_ids[key] = value
        fonts = pres.find("p:embeddedFontLst", NS)
        if fonts is not None:
            dest = self.p.find("p:embeddedFontLst", NS)
            if dest is None:
                dest = E.Element(f"{{{P}}}embeddedFontLst")
                self.p.find("p:notesSz", NS).addnext(dest)
            for font in fonts:
                node = deepcopy(font)
                for element in node.iter():
                    if RID in element.attrib:
                        rel = presrels[element.get(RID)]
                        element.set(RID, root_ref(resolve("ppt/presentation.xml", rel.get("Target")), "font"))
                dest.append(node)
            self.p.set("embedTrueTypeFonts", "1")
        while queue:
            old = queue.popleft()
            new = mapping[old]
            mime = types.get(old) or defaults.get(posixpath.splitext(old)[1][1:])
            if not mime:
                raise ValueError(f"파일 형식 정보가 없습니다 ({old}).")
            self.content_type(new, mime)
            rp = rel_path(old)
            rels = xml(src.read(rp)) if rp in names else E.Element(f"{{{PKG}}}Relationships", nsmap={None: PKG})
            for rel in rels:
                if rel.get("TargetMode") == "External":
                    continue
                dest, frag = urldefrag(rel.get("Target"))
                target = map_part(resolve(old, dest)) if dest else new
                rel.set("Target", quote(posixpath.relpath(target, posixpath.dirname(new)), safe="/")+("#"+frag if frag else ""))
            role = mime.split(".")[-1]
            if role in ("slideMaster+xml", "slideLayout+xml", "slide+xml", "notesMaster+xml"):
                root = xml(src.read(old))
                if work_material and role == "slide+xml":
                    preserve_work_fonts(root)
                if role == "slide+xml" and report_colors is not None:
                    changes = report_colors.changes(old, root)
                    if changes:
                        self.expected_fills[new] = expected_report_fills(root, changes)
                        apply_report_fills(changes)
                if role == "slideMaster+xml":
                    rid = self.add_rel(self.r, "slideMaster", posixpath.relpath(new, "ppt"))
                    E.SubElement(self.masters, f"{{{P}}}sldMasterId", {"id": self.new_master_id(), RID: rid})
                    for layout in root.findall("p:sldLayoutIdLst/p:sldLayoutId", NS):
                        layout.set("id", self.new_master_id())
                elif role == "notesMaster+xml" and self.p.find("p:notesMasterIdLst", NS) is None:
                    nm = E.Element(f"{{{P}}}notesMasterIdLst")
                    self.masters.addnext(nm)
                    rid = self.add_rel(self.r, "notesMaster", posixpath.relpath(new, "ppt"))
                    E.SubElement(nm, f"{{{P}}}notesMasterId", {RID: rid})
                if bg is not None and role != "notesMaster+xml":
                    offset_drawing(root, (canvas[0]-size[0])//2, (canvas[1]-size[1])//2)
                    if old in positions:
                        def add_img(data):
                            name = self.alloc("ppt/media/background.png")
                            self.out.writestr(name, data)
                            self.content_type(name, "image/png")
                            return self.add_rel(rels, "image", posixpath.relpath(name, posixpath.dirname(new)))
                        pad_native_slide(root, bg[positions[old]], size, canvas, add_img)
                if table_map:
                    for t in root.iter(f"{{{A}}}tableStyleId"):
                        if t.text in table_map:
                            t.text = table_map[t.text]
                self.out.writestr(new, xml_bytes(root))
            else:
                with src.open(old) as inp, self.out.open(new, "w", force_zip64=True) as dst:
                    shutil.copyfileobj(inp, dst)
            if len(rels):
                self.out.writestr(rel_path(new), xml_bytes(rels))

    def verify_report_colors(self, archive, slides, items):
        detector = ReportColors(archive) if has_green_theme(archive) else None
        if not self.expected_fills and detector is None:
            return
        owners = (item for item in items for _ in range(item.pages))
        for number, (part, item) in enumerate(zip(slides, owners), 1):
            expected = self.expected_fills.get(part)
            slide = xml(archive.read(part))
            if expected is not None:
                ok = saved_fills_match(slide, expected)
            else:
                ok = detector is None or not detector.changes(part, slide)
            if not ok:
                raise SourceMergeError(item, f"통합 {number}장의 위험성평가서 표 색상 검증에 실패했습니다.")

    def finish(self):
        overrides = {"ppt/presentation.xml": self.p, rel_path("ppt/presentation.xml"): self.r,
                   "[Content_Types].xml": self.ct, "ppt/tableStyles.xml": self.tables}
        props = "docProps/app.xml"
        if props in self.original.namelist():
            root = xml(self.original.read(props))
            n = root.find("{*}Slides")
            if n is not None:
                n.text = str(len(self.slide_ids))
            overrides[props] = root
        for entry in self.original.infolist():
            data = xml_bytes(overrides[entry.filename]) if entry.filename in overrides else self.original.read(entry)
            self.out.writestr(entry, data)

class SourceMergeError(ValueError):
    def __init__(self, item, reason):
        self.key = item.source_key or item.key
        self.reason = str(reason) or "원본을 병합할 수 없습니다."
        super().__init__(f"{item.name} — {self.reason}")


def merge_available(items, dest):
    """원본 단위 실패만 격리하고, 임시 패키지를 새로 만들어 장수와 순서를 재검증한다."""
    failed = {}
    while items:
        try:
            return merge(items, dest), failed
        except SourceMergeError as exc:
            failed[exc.key] = exc.reason
            items = [i for i in items if (i.source_key or i.key) != exc.key]
    return 0, failed


def canvas_for(items):
    dims = [item.size for item in items if item.size]
    return (max(s[0] for s in dims), max(s[1] for s in dims)) if dims else (12192000, 6858000)


def merge(items, dest):
    dest = Path(dest).resolve()
    if not items:
        raise ValueError("병합할 파일이 없습니다.")
    canvas = canvas_for(items)
    with tempfile.TemporaryDirectory(dir=dest.parent) as tmp:
        temp = Path(tmp)
        seed = Presentation()
        seed.slide_width, seed.slide_height = canvas
        blank = temp/"base.pptx"
        seed.save(blank)
        pending = temp/"result.pptx"
        with ZipFile(blank) as base, ZipFile(pending, "w", ZIP_DEFLATED, compresslevel=4) as out:
            pkg = Package(out, base)
            # 원본별 한 번만 가져온 뒤 출력 순서로 슬라이드 목록만 재배치한다.
            # 같은 PPT 안에서 서로 다른 업체 장을 가리키는 하이퍼링크도 같은 개체를 참조한다.
            sources = {}
            for item in items:
                sources.setdefault(item.source_key or item.key, []).append(item)
            imported = {}
            for i, (key, parts) in enumerate(sources.items()):
                item = parts[0]
                work = temp / str(i)
                work.mkdir()
                try:
                    source = item.path
                    if any(part.path != source for part in parts):
                        raise ValueError("같은 원본에 서로 다른 파일이 지정되었습니다.")
                    total = sum(part.pages for part in parts)
                    numbers = [n for part in parts for n in
                               (part.slide_numbers or range(1, part.pages + 1))]
                    if sorted(numbers) != list(range(1, total + 1)):
                        raise ValueError("원본 슬라이드가 누락되거나 중복되었습니다.")
                    if source.suffix == ".pdf":
                        source = work / "pages.pptx"
                        pdf_deck(item, canvas, source)
                    begin = len(pkg.expected_paths)
                    # 1번에 올린 혼합 PPT에는 공정표로 분류된 장도 있다.
                    work_material = any(part.kind == WORK or part.slide_numbers for part in parts)
                    pkg.import_deck(source, canvas, work, total, work_material)
                    imported[key] = list(zip(pkg.slide_ids[begin:], pkg.expected_paths[begin:]))
                except Exception as exc:
                    raise SourceMergeError(item, exc) from exc

            ordered = []
            for item in items:
                slides = imported[item.source_key or item.key]
                numbers = item.slide_numbers or range(1, item.pages + 1)
                ordered.extend(slides[n - 1] for n in numbers)
            pkg.slide_ids[:] = [node for node, _ in ordered]
            pkg.expected_paths = [path for _, path in ordered]
            pkg.finish()
        with ZipFile(pending) as final:
            saved, _ = slide_data(final)
            if saved != pkg.expected_paths or len(saved) != sum(f.pages for f in items):
                raise ValueError("저장한 PPTX의 페이지 수 또는 순서가 미리보기와 다릅니다.")
            if len(set(saved)) != len(saved) or final.testzip() is not None:
                raise ValueError("저장한 PPTX의 무결성 검사에 실패했습니다.")
            pkg.verify_report_colors(final, saved, items)
        os.replace(pending, dest)
    return len(saved)
