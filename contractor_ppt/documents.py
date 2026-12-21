"""문서 식별, 업체 판독, Excel 인쇄 및 Linux 문서 변환."""
from __future__ import annotations

import hashlib
import os
import posixpath
import re
import shutil
import signal
import subprocess
import tempfile
import unicodedata
from dataclasses import dataclass
from pathlib import Path
from threading import Lock, RLock
from urllib.parse import unquote
from zipfile import ZipFile, ZIP_DEFLATED

from lxml import etree as E
from openpyxl.utils import get_column_letter, range_boundaries
import pymupdf as pdf

# 기존 번호와 병합 순서는 고정한다. 신규 업체는 뒤에만 추가한다.
COMPANIES = (
    "원영건업㈜", "㈜진솔", "청오건설", "㈜우신에이스", "엠에스건설산업㈜", "㈜케이씨씨",
    "주식회사케이씨씨글라스", "서원상협", "대동철강공업㈜", "씨즌텍㈜", "㈜승일실업",
    "㈜경풍산업", "동방건영㈜", "대한건축(주)", "태명실업", "㈜현대리바트", "㈜정봉건설",
    "한얼알앤디", "장한건설", "㈜장원조경", "청암기업㈜", "㈜유셀네트웍스", "티케이엘리베이터",
    "(유)엠케이지", "㈜금성설비기술공영", "㈜이일엔지니어링", "㈜웰시스템",
    "㈜대오정공", "㈜디에스시스템", "㈜매송시스템", "㈜삼현종합", "㈜새턴바스",
    "㈜에이치애비뉴앤컴퍼니", "효성굿스프링스㈜", "㈜경희마스타", "엘엑스하우시스",
    "한국공조에스에이㈜", "동림건설산업 주식회사", "㈜유원테크", "미진정공㈜",
    "㈜세진에스엠씨", "㈜신영기초개발", "금성전설산업㈜", "파로스산업",
    "르그랑코리아 주식회사", "㈜알프스21", "이스트파워", "주식회사더지코",
    "유한책임회사 세익", "이건산업주식회사", "삼목에스폼", "㈜대영파워펌프",
    "㈜국제곤도라", "태주공업㈜", "㈜서인", "㈜에코스",
    "㈜그린환경", "주식회사다래파크텍", "㈜지구레미콘", "㈜이둔",
    "현대에이치티㈜", "㈜동진피앤아이", "에이치디현대일렉트릭 주식회사", "주식회사 그린휀스",
    "㈜케이이씨", "주식회사신화기전", "신우개발주식회사",
    "㈜동영조경", "㈜우노건설", "대천건축㈜", "동광엔지니어링",
    "디엠이엔씨㈜", "에스앤제이개발㈜", "제이엠에스건설㈜", "케이티건설㈜",
)
ALIASES = {
    '㈜에이치애비뉴앤컴퍼니': ('에이치애비뉴',),
    '원영건업㈜': ('원영',),
    '청오건설': ('청오', '청오방수'),
    '㈜우신에이스': ('우신',),
    '엠에스건설산업㈜': ('MS건설산업', 'MS건설', '엠에스건설'),
    '㈜케이씨씨': ('KCC',),
    '주식회사케이씨씨글라스': ('KCC글라스', 'KCCGLASS', '케이씨씨글래스'),
    '대동철강공업㈜': ('대동철강',),
    '씨즌텍㈜': ('시즌텍',),
    '㈜현대리바트': ('리바트',),
    '한얼알앤디': ('한얼R&D',),
    '장한건설': ('장한',),
    '㈜장원조경': ('장원',),
    '청암기업㈜': ('청암',),
    '㈜유셀네트웍스': ('유셀네트워크', '유셀'),
    '티케이엘리베이터': ('TK엘리베이터', 'TKE', '티케이엘리베이터코리아'),
    '(유)엠케이지': ('MKG', '엠케이지', '엠케이쥐'),
    '㈜금성설비기술공영': ('금성설비', '금성'),
    '㈜이일엔지니어링': ('이일엔지니어링',),
    '㈜웰시스템': ('웰시스템',),
    '태명실업': ('태명실업 천안공장',),
    '㈜케이이씨': ('KEC',),
    '엘엑스하우시스': ('LX하우시스',),
    '유한책임회사 세익': ('세익',),
}
OFFICE_LOCK = Lock()  # 여러 사용자 요청이 작은 서버에서 LibreOffice를 동시에 띄우지 않도록 한다.
PDF_LOCK = RLock()  # 여러 Streamlit 세션에서 같은 프로세스의 PDF 엔진 동시 호출을 방지한다.
SCHEDULE, WORK = "공정표", "작업자료"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
X = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS = dict(p=P, a=A, r=R, x=X)
RID = "{%s}id" % R
LABEL = re.compile(r"업체\s*명|협력\s*(?:사|업체)|시공\s*사|상\s*호")

def normalize(value):
    text = unicodedata.normalize("NFKC", str(value)).casefold()
    for short in ("kcc", "mkg", "ms", "tke", "tk"):
        spaced = r"[\s_]*".join(short)
        text = re.sub(r"(?<![a-z])" + spaced + r"(?![a-z])", short, text)
    text = re.sub(r"kcc[\s_]+glass", "kccglass", text)
    text = re.sub(r"(?<=[a-z])[\s_]+(?=[a-z])", "|", text)
    return re.sub(r"유한책임회사|주식회사|유한회사|\(\s*[주유]\s*\)|[\s_·ㆍ]+", "", text)

_ALIAS = {normalize(alias): i for i, co in enumerate(COMPANIES)
          for alias in (co, *ALIASES.get(co, ()))}
_pattern = []
for name in sorted(_ALIAS, key=len, reverse=True):
    token = re.escape(name)
    if name[0].isascii() and name[0].isalpha():
        token = r"(?<![a-z])" + token
    if name[-1].isascii() and name[-1].isalpha():
        token += r"(?![a-z])"
    _pattern.append(token)
MATCH = re.compile("|".join(_pattern))

def hits(text):
    matched = {m.group() for m in MATCH.finditer(normalize(text))}
    result = {_ALIAS[name] for name in matched}
    if "금성" in matched:
        result.add(_ALIAS["금성전설산업"])
    return result

Company = int | str
OWNER_FIELD = re.compile(
    r"^\s*(?:협력\s*(?:사|업체)(?:\s*명)?|업체\s*명|회사\s*명|시공\s*사(?:\s*명)?|상호(?:\s*명)?)"
    r"(?=[\s:：]|$)\s*[:：]?\s*"
)
CORPORATE = re.compile(r"주식회사|유한책임회사|유한회사|\(\s*[주유]\s*\)")
NON_NAMES = {"내용", "검토내용", "의견", "서명", "직종", "성명", "업체명", "협력사", "협력사명",
             "공정명", "공종", "공종명", "회사명", "출력일시", "해당없음", "없음", "미정", "미입력",
             "업체확인필요", "확인필요", "검토", "작성자", "공구", "현장명", "미상", "공정표", "작업자료", "업체별", "통합", "회의", "현장", "일일", "주간", "양식", "샘플", "제출용", "최종", "건설", "설비", "전기"}
COMPANY_ENDING = re.compile(r"(?:건설|건업|산업|정공|공업|전기|설비|조경|개발|시스템|테크|기술|통신|엔지니어링|건축|금속|공조|환경|기전|전설|토건|건영)$")


def company_label(company):
    return COMPANIES[company] if isinstance(company, int) else company


def company_rank(company):
    if isinstance(company, int):
        return (0, company)
    return (2, "") if company is None else (1, company)


def named_companies(value):
    """업체명 칸의 값을 판독한다. 등록 밖의 상호에도 동일한 묶음 키를 부여한다."""
    text = unicodedata.normalize("NFKC", str(value)).strip()
    key = normalize(text)
    if key in _ALIAS:
        return hits(text)
    pieces = re.split(r"[/,;、\n]|\s(?:및|외|공동|and)\s", text, flags=re.I)
    if len(pieces) > 1:
        parts = [named_companies(piece) for piece in pieces]
        return set.union(*parts) if all(parts) else set()
    short = "".join(CORPORATE.sub("", text).split())
    if (not re.fullmatch(r"[가-힣A-Za-z0-9][가-힣A-Za-z0-9&.·-]{1,39}", short)
            or not re.search(r"[가-힣A-Za-z]", short) or short in NON_NAMES
            or re.fullmatch(r"[0-9.~-]+(?:년|월|일|주차|주간|차|차수)(?:[0-9.~-]+(?:월|일|주차))?(?:예정|계획|실적)?", short)
            or re.fullmatch(r"(?:현대(?:ENG|엔지니어링)?|HS)?오산(?:더클래스)?(?:신축공사)?", short, re.I)
            or re.search(r"공정표|평가서|작업자료|일일안전회의|확인필요|업체명|협력사명", short)):
        return set()
    return {short.upper()}


def file_companies(filename):
    stem = Path(filename).stem
    parts = re.split(r"[_\s-]+(?:주간공정표|공정표|위험성평가서?|작업자료|위평|작업계획)(?=\W|\d|$)", stem, maxsplit=1)
    name = re.sub(r"(?:[-_ ]+\d+)$", "", parts[0]).strip()
    explicit = CORPORATE.search(unicodedata.normalize("NFKC", name))
    if explicit or len(parts) > 1 or COMPANY_ENDING.search(name):
        candidates = named_companies(name)
        if candidates:
            return candidates
    return hits(stem)


def natural(name):
    return tuple((1, int(s)) if s.isdecimal() else (0, s) for s in
                 re.split(r"(\d+)", unicodedata.normalize("NFKC", name).casefold()))

@dataclass(frozen=True)
class Detection:
    company: Company | None
    candidates: tuple[Company, ...]
    reason: str

class Evidence:
    def __init__(self):
        self.levels = [set(), set(), set()]
        self.has_text = False
        self.image_dominant = False

    def add_field(self, label, following=""):
        match = OWNER_FIELD.match(label)
        if match:
            value = label[match.end():].strip() or following.strip()
            self.levels[0].update(named_companies(value))

    def add(self, text, level=2):
        if text and str(text).strip():
            self.has_text = True
            self.levels[0 if LABEL.search(str(text)) else level].update(hits(text))
            lines = [line.strip() for line in str(text).splitlines() if line.strip()]
            for i, line in enumerate(lines):
                self.add_field(line, lines[i + 1] if i + 1 < len(lines) else "")

def classify(filename, kind, evidence):
    names = file_companies(filename)
    body = set.union(*evidence.levels)
    priority = ([names, *evidence.levels] if kind == WORK else [*evidence.levels, names])
    candidates = tuple(dict.fromkeys(i for group in priority for i in sorted(group, key=company_rank)))
    if names and body and names != body:
        reason = "파일명과 본문의 업체가 다릅니다."
    elif len(candidates) > 1:
        reason = "여러 업체가 표시되어 있습니다."
    elif kind == SCHEDULE and (not evidence.has_text or (not body and evidence.image_dominant)):
        reason = "본문에서 업체명을 확인할 수 없습니다."
    elif not candidates:
        reason = "등록된 업체명을 찾지 못했습니다."
    else:
        return Detection(candidates[0], candidates, "")
    return Detection(None, candidates, reason)

def xml(data):
    return E.fromstring(data, E.XMLParser(resolve_entities=False, no_network=True))

def xml_bytes(el):
    return E.tostring(el, encoding="UTF-8", xml_declaration=True, standalone=True)

def rel_path(part):
    folder, name = posixpath.split(part)
    return posixpath.join(folder, "_rels", name+".rels")

def resolve(part, target):
    return posixpath.normpath(posixpath.join(posixpath.dirname(part), unquote(target))).lstrip("/")

def relations(z, part):
    return {r.get("Id"): r for r in xml(z.read(rel_path(part)))}

def part_for(z, part, rid):
    return resolve(part, relations(z, part)[rid].get("Target"))

def slide_data(z):
    part = "ppt/presentation.xml"
    root = xml(z.read(part))
    rels = relations(z, part)
    slides = [resolve(part, rels[n.get(RID)].get("Target")) for n in root.findall("p:sldIdLst/p:sldId", NS)]
    if not slides:
        raise ValueError("슬라이드가 없는 파일입니다.")
    size = root.find("p:sldSz", NS)
    return slides, (int(size.get("cx")), int(size.get("cy")))

def read_ppt(path):
    ev = Evidence()
    with ZipFile(path) as z:
        slides, size = slide_data(z)
        for part in slides:
            root = xml(z.read(part))
            for shape in root.xpath(".//p:sp | .//p:graphicFrame", namespaces=NS):
                ph = shape.find(".//p:ph", NS)
                off = shape.find("./p:spPr/a:xfrm/a:off", NS)
                top = (ph is not None and ph.get("type") in ("title", "ctrTitle", "subTitle")) or (
                    off is not None and int(off.get("y", "0")) < size[1]*0.23)
                # 종속된 표의 각 셀과 같은 행에 있는 명칭도 읽는다.
                for p in shape.findall(".//a:p", NS):
                    ev.add("".join(p.xpath(".//a:t/text()", namespaces=NS)), 1 if top else 2)
                for row in shape.findall(".//a:tr", NS):
                    cells = ["".join(c.xpath(".//a:t/text()", namespaces=NS)).strip()
                             for c in row.findall("a:tc", NS)]
                    cells = [value for value in cells if value]
                    for label, following in zip(cells, cells[1:]):
                        ev.add_field(label, following)
    return ev, len(slides), size

def read_pdf(path):
    ev = Evidence()
    with PDF_LOCK, pdf.open(path) as doc:
        if doc.needs_pass:
            raise ValueError("암호가 설정된 PDF입니다.")
        if not doc.page_count:
            raise ValueError("페이지가 없는 PDF입니다.")
        for page in doc:
            if not any(ev.levels):
                page_area = page.rect.get_area()
                images = page.get_image_info()
                covered = sum((pdf.Rect(img["bbox"]) & page.rect).get_area() for img in images)
                ev.image_dominant |= bool(images and covered >= 0.45 * page_area)
            blocks = [b for b in page.get_text("blocks") if b[6] == 0]
            for block in blocks:
                value = block[4].strip()
                ev.add(value, 1 if block[1] < page.rect.height*0.27 else 2)
                if OWNER_FIELD.fullmatch(value):
                    # PDF 표에서 표제와 값이 별개 텍스트 블록으로 저장된 경우.
                    center = (block[1] + block[3]) / 2
                    neighbors = [other for other in blocks if other[0] >= block[2] - 1
                                 and other[0] - block[2] < page.rect.width * 0.25
                                 and other[1] <= center <= other[3]]
                    if neighbors:
                        right = min(neighbors, key=lambda other: other[0])
                        ev.add_field(value, right[4].strip().splitlines()[0])
        return ev, len(doc)

def convert(path, folder, target, *, impress=False):
    folder = Path(folder).resolve()
    binary = shutil.which("soffice") or shutil.which("libreoffice")
    if not binary:
        raise ValueError("LibreOffice 실행 파일을 찾지 못했습니다.")
    folder.mkdir(parents=True, exist_ok=True)
    ext = target.split(":", 1)[0]
    final = folder/(path.stem+"."+ext)
    if final.is_file():
        return final
    with tempfile.TemporaryDirectory(dir=folder) as tmp:
        temp = Path(tmp)
        profile = temp/"profile"
        user = profile/"user"
        user.mkdir(parents=True)
        (user/"registrymodifications.xcu").write_text(
            '<oor:items xmlns:oor="http://openoffice.org/2001/registry">'
            '<item oor:path="/org.openoffice.Office.Common/Security/Scripting">'
            '<prop oor:name="MacroSecurityLevel" oor:op="fuse"><value>3</value></prop>'
            '</item></oor:items>', encoding="utf-8")
        if impress and ext == "pdf":
            target = 'pdf:impress_pdf_Export:{"ExportHiddenSlides":{"type":"boolean","value":"true"}}'
        command = [
            binary, "-env:UserInstallation=" + profile.as_uri(), "--headless",
            "--nologo", "--nodefault", "--norestore", "--convert-to", target,
            "--outdir", str(temp), str(path.resolve()),
        ]
        environment = dict(os.environ, MAX_CONCURRENCY="2", OMP_NUM_THREADS="2")
        with OFFICE_LOCK:
            with subprocess.Popen(command, env=environment, start_new_session=True,
                                  stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL) as process:
                try:
                    code = process.wait(timeout=240)
                except subprocess.TimeoutExpired as exc:
                    try:
                        os.killpg(process.pid, signal.SIGKILL)
                    except ProcessLookupError:
                        pass
                    process.wait()
                    raise ValueError("문서 변환 시간이 초과되었습니다.") from exc
        built = temp / final.name
        if code or not built.exists() or built.stat().st_size == 0:
            raise ValueError("LibreOffice 변환에 실패했습니다. 다시 시도하거나 원본의 손상·암호 여부를 확인하세요.")
        os.replace(built, final)
    return final

def normalize_office(path, folder):
    ext = path.suffix.lower()
    with path.open("rb") as f:
        hdr = f.read(8)
    ole = hdr == bytes.fromhex("D0CF11E0A1B11AE1")
    if ole and ext in (".xlsx", ".pptx"):
        raise ValueError("암호화된 Office 문서이거나 확장자가 실제 형식과 다릅니다.")
    if ext in (".xls", ".ppt"):
        if not ole:
            raise ValueError("구형 Office 바이너리 형식과 확장자가 일치하지 않습니다.")
        return convert(path, folder, "xlsx:Calc MS Excel 2007 XML" if ext == ".xls" else "pptx:Impress MS PowerPoint 2007 XML")
    return path

@dataclass
class Sheet:
    name: str
    part: str
    visible: bool
    bounds: str | None
    evidence: Evidence
    worksheet: bool = True

def workbook_sheets(path):
    part = "xl/workbook.xml"
    with ZipFile(path) as z:
        root = xml(z.read(part))
        rels = relations(z, part)
        shared = []
        for rel in rels.values():
            if rel.get("Type", "").endswith("/sharedStrings"):
                strings = xml(z.read(resolve(part, rel.get("Target"))))
                shared = ["".join(si.xpath("./x:t/text() | ./x:r/x:t/text()", namespaces=NS)) for si in strings]
        sheets = []
        for sh in root.findall("x:sheets/x:sheet", NS):
            rel = rels[sh.get(RID)]
            target = resolve(part, rel.get("Target"))
            ev = Evidence()
            ev.add(sh.get("name"), 1)
            ev.levels[1].update(file_companies(sh.get("name")))
            if not rel.get("Type", "").endswith("/worksheet"):
                sheets.append(Sheet(sh.get("name"), target, sh.get("state", "visible") == "visible",
                                    None, ev, worksheet=False))
                continue
            sheet = xml(z.read(target))
            left, top, right, bottom = 16385, 1048577, 0, 0
            def include(box):
                nonlocal left, top, right, bottom
                l, t, r, b = box
                left, top, right, bottom = min(left, l), min(top, t), max(right, r), max(bottom, b)
            merged_seeds = {}
            for merged in sheet.findall("x:mergeCells/x:mergeCell", NS):
                box = range_boundaries(merged.get("ref"))
                merged_seeds[box[:2]] = box
            label_neighbors = set()
            owner_neighbors = []
            neighbor_values = {}
            for row in sheet.findall(".//x:sheetData/x:row", NS):
                for cell in row.findall("x:c", NS):
                    value = cell.findtext("x:v", default="", namespaces=NS)
                    if cell.get("t") == "s" and value:
                        value = shared[int(value)]
                    elif cell.get("t") == "inlineStr":
                        value = "".join(cell.xpath("./x:is/x:t/text() | ./x:is/x:r/x:t/text()", namespaces=NS))
                    if not str(value).strip() and cell.find("x:f", NS) is None:
                        continue
                    box = range_boundaries(cell.get("r"))
                    col, row_num = box[:2]
                    merged = merged_seeds.get((col, row_num), box)
                    include(merged)
                    level = 0 if (col, row_num) in label_neighbors else (1 if row_num <= 8 else 2)
                    ev.add(value, level)
                    if (col, row_num) in label_neighbors:
                        neighbor_values[(col, row_num)] = str(value)
                    if OWNER_FIELD.fullmatch(str(value).strip()):
                        owner_neighbors.append(((merged[2] + 1, row_num), (col, merged[3] + 1)))
                        label_neighbors.update(owner_neighbors[-1])
                    if LABEL.search(str(value)):
                        label_neighbors.update(((merged[2] + 1, row_num), (col, merged[3] + 1)))
            for right_cell, lower_cell in owner_neighbors:
                value = neighbor_values.get(right_cell) or neighbor_values.get(lower_cell, "")
                ev.levels[0].update(named_companies(value))
            for drawing in sheet.findall("x:drawing", NS):
                dr = xml(z.read(part_for(z, target, drawing.get(RID))))
                for anchor in dr:
                    pts = []
                    for e in anchor:
                        if E.QName(e).localname in ("from", "to"):
                            c = e.findtext("{*}col")
                            r = e.findtext("{*}row")
                            if c is not None and r is not None:
                                pts.append((int(c)+1, int(r)+1))
                    if pts:
                        c, r = pts[0]
                        endc, endr = pts[-1]
                        if len(pts) == 1: # Excel 기본 열/행 크기로 단일 앵커 그림의 끝을 추정
                            extent = anchor.find("{*}ext")
                            if extent is not None:
                                endc += int(extent.get("cx", "0"))//609600+1
                                endr += int(extent.get("cy", "0"))//190500+1
                        include((c, r, min(endc, 16384), min(endr, 1048576)))
            bounds = f"${get_column_letter(left)}${top}:${get_column_letter(right)}${bottom}" if right else None
            sheets.append(Sheet(sh.get("name"), target, sh.get("state", "visible") == "visible", bounds, ev))
    if not sheets:
        raise ValueError("워크시트가 없습니다.")
    return sheets

def selected_evidence(sheets):
    ev = Evidence()
    for s in sheets:
        for i, values in enumerate(s.evidence.levels):
            ev.levels[i].update(values)
        ev.has_text |= s.evidence.has_text
    return ev

def trim_empty_formatting(sheet_xml, bounds):
    """내용 범위 밖 서식이 인쇄 면적에 영향을 주지 않게 한다."""
    sheet = xml(sheet_xml)
    left, top, right, bottom = range_boundaries(bounds)
    data = sheet.find("x:sheetData", NS)
    if data is not None:
        for row in list(data):
            r = int(row.get("r"))
            if r < top or r > bottom:
                data.remove(row)
                continue
            for cell in row.findall("x:c", NS):
                col = range_boundaries(cell.get("r"))[0]
                if not left <= col <= right:
                    row.remove(cell)
    for cols in sheet.findall("x:cols", NS):
        for col in list(cols):
            if int(col.get("min")) > right:
                cols.remove(col)
            elif int(col.get("max")) > right:
                col.set("max", str(right))
    merges = sheet.find("x:mergeCells", NS)
    if merges is not None:
        for cell in list(merges):
            c1, r1, c2, r2 = range_boundaries(cell.get("ref"))
            if c1 > right or r1 > bottom or c2 < left or r2 < top:
                merges.remove(cell)
        if len(merges):
            merges.set("count", str(len(merges)))
        else:
            sheet.remove(merges)
    dimension = sheet.find("x:dimension", NS)
    if dimension is not None:
        dimension.set("ref", bounds.replace("$", ""))
    return xml_bytes(sheet)


def print_sheet(path, sheets, index, folder):
    folder.mkdir(exist_ok=True, parents=True)
    result = folder / "selected.pdf"
    if result.is_file():
        return result
    selected = sheets[index]
    if not selected.worksheet:
        raise ValueError("일반 워크시트가 아닙니다. 해당 탭을 PDF로 제출하거나 시트 선택에서 제외하세요.")
    dest = folder / "selected.xlsx"
    with ZipFile(path) as src:
        book = xml(src.read("xl/workbook.xml"))
        defs = book.find("x:definedNames", NS)
        explicit_area = False
        if defs is not None:
            for entry in list(defs):
                if entry.get("name") != "_xlnm.Print_Area":
                    continue
                if entry.get("localSheetId") == str(index):
                    explicit_area = True
                elif entry.get("localSheetId") is not None:
                    defs.remove(entry)
        if not explicit_area and not selected.bounds:
            raise ValueError(f"'{selected.name}' 시트에 인쇄할 내용이 없습니다.")
        for i, sh in enumerate(book.findall("x:sheets/x:sheet", NS)):
            sh.set("state", "visible" if i == index else "hidden")
        for view in book.findall("x:bookViews/x:workbookView", NS):
            view.set("activeTab", str(index))
            view.set("firstSheet", str(index))
        # 참조 수식을 계산할 수 있도록 선택하지 않은 시트도 원본 통합문서 안에 둔다.
        with ZipFile(dest, "w", ZIP_DEFLATED) as out:
            for entry in src.infolist():
                data = src.read(entry)
                if entry.filename == "xl/workbook.xml":
                    data = xml_bytes(book)
                elif entry.filename == selected.part and not explicit_area:
                    data = trim_empty_formatting(data, selected.bounds)
                out.writestr(entry, data)
    return convert(dest, folder, "pdf:calc_pdf_Export")


def print_workbook(path, sheets, selected, folder):
    if not selected:
        raise ValueError("변환할 시트를 한 개 이상 선택하세요.")
    ids = [i for i, s in enumerate(sheets) if s.name in selected]
    if len(ids) != len(set(selected)):
        raise ValueError("선택한 시트를 찾을 수 없습니다.")
    # 원본 탭 순서로 합친다. 시트별 변환은 명시적/자동 인쇄 범위가 섞인 통합문서도 처리한다.
    cache_key = hashlib.sha256(repr(ids).encode()).hexdigest()
    result = folder / (cache_key + ".pdf")
    if result.exists():
        return result
    parts = []
    for i in ids:
        try:
            parts.append(print_sheet(path, sheets, i, folder / str(i)))
        except Exception as exc:
            raise ValueError(f"{sheets[i].name} — {exc}") from exc
    if len(parts) == 1:
        return parts[0]
    with tempfile.TemporaryDirectory(dir=folder) as tmp:
        intermediate = Path(tmp) / "selection.pdf"
        with PDF_LOCK, pdf.open() as out:
            for part in parts:
                with pdf.open(part) as src:
                    out.insert_pdf(src)
            out.save(intermediate, garbage=3, deflate=True)
        os.replace(intermediate, result)
    return result
