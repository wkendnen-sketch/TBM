"""위험성평가 PPT의 작성 업체와 공정표 페이지를 원본 슬라이드 단위로 판독한다."""
from dataclasses import dataclass
from pathlib import Path
import re
from zipfile import ZipFile

from .documents import ALIASES, COMPANIES, NS, SCHEDULE, WORK, hits, normalize, slide_data, xml


FIELD = re.compile(r"^\s*(?:협력\s*(?:사|업체)(?:\s*명)?|업체\s*명|시공\s*사(?:\s*명)?)(?=[\s:：]|$)\s*[:：]?\s*")
SCHEDULE_TITLE = re.compile(r"(?:공정표|공정계획표)(?:\s*[/·-]\s*위험성\s*평가)?(?:\s*[（(]?\d+\s*/\s*\d+[)）]?)?\s*$")
EXACT_NAMES = {normalize(name) for name in COMPANIES}
EXACT_NAMES.update(normalize(name) for group in ALIASES for name in group)


@dataclass(frozen=True)
class Assignment:
    company: int | None
    kind: str
    reason: str


@dataclass
class SlideEvidence:
    owners: set
    headings: set
    mentions: set
    unregistered_names: tuple[str, ...]
    has_text: bool
    schedule: bool


def shape_text(shape, paragraph_path):
    paragraphs = shape.findall(paragraph_path, NS)
    return " ".join(text for p in paragraphs if (text := "".join(p.xpath(".//a:t/text()", namespaces=NS)).strip()))


def slide_evidence(root, height):
    owners, headings, mentions = set(), set(), set()
    has_text = schedule = False
    unregistered = []

    def read_field(value, following=""):
        field = FIELD.match(value)
        if not field:
            return
        name = value[field.end():].strip() or following.strip()
        if name in {"내용", "검토내용", "검토 내용", "의견", "서명"}:
            return
        if name:
            candidates = hits(name)
            owners.update(candidates)
            if not candidates and name not in unregistered:
                unregistered.append(name)

    # 형제 텍스트 상자로 된 '협력사명'과 값, 표의 인접 셀(병합 셀 포함)을 처리한다.
    shapes = root.xpath(".//p:sp", namespaces=NS)
    texts = [shape_text(shape, "p:txBody/a:p") for shape in shapes]
    for i, (shape, text) in enumerate(zip(shapes, texts)):
        if not text:
            continue
        has_text = True
        candidates = hits(text)
        mentions.update(candidates)
        read_field(text, texts[i+1] if i+1 < len(texts) else "")
        ph = shape.find(".//p:ph", NS)
        off = shape.find("p:spPr/a:xfrm/a:off", NS)
        title = ph is not None and ph.get("type") in ("title", "ctrTitle", "subTitle")
        top = off is not None and int(off.get("y", "0")) < height * 0.25
        short_name = normalize(text) in EXACT_NAMES
        schedule_heading = len(text) <= 100 and SCHEDULE_TITLE.search(text) is not None
        work_heading = top and len(text) <= 85 and any(
            term in text.replace(" ", "") for term in ("위험성평가", "위평", "작업자료", "작업계획")
        )
        if title or short_name or work_heading or schedule_heading:
            headings.update(candidates)
            schedule |= schedule_heading

    for row in root.xpath(".//a:tbl/a:tr", namespaces=NS):
        cells = [shape_text(cell, "a:txBody/a:p") for cell in row.findall("a:tc", NS)]
        cells = [cell for cell in cells if cell]
        if cells:
            has_text = True
            mentions.update(hits(" / ".join(cells)))
        for i, cell in enumerate(cells):
            read_field(cell, cells[i+1] if i+1 < len(cells) else "")
    return SlideEvidence(owners, headings, mentions, tuple(unregistered), has_text, schedule)


def read_work_slides(path, filename):
    with ZipFile(path) as z:
        slides, size = slide_data(z)
        evidence = [slide_evidence(xml(z.read(part)), size[1]) for part in slides]
    names = hits(Path(filename).stem)
    mentioned = set().union(*(e.mentions for e in evidence))
    # 제목으로 시작한 구간, 또는 양쪽의 업체가 일치하는 후속 장에만 소속을 이어 준다.
    following = [None] * len(evidence)
    next_owner = None
    for i in reversed(range(len(evidence))):
        e = evidence[i]
        following[i] = next_owner
        markers = e.owners | e.headings
        if markers or e.unregistered_names:
            next_owner = next(iter(markers)) if len(markers) == 1 and not e.unregistered_names else None
    result = []
    context = section = None
    for i, e in enumerate(evidence):
        strong = e.owners | e.headings
        candidates = strong or e.mentions
        company = None
        reason = ""
        if e.unregistered_names:
            reason = "등록 목록에 없는 업체명 · " + " / ".join(e.unregistered_names)
        elif len(candidates) > 1:
            reason = "이 장에서 여러 업체가 판독되었습니다."
        elif candidates:
            candidate = next(iter(candidates))
            if not strong and context is not None and context != candidate:
                reason = "본문 언급과 앞 구간의 업체가 다릅니다."
            else:
                company = candidate
                reason = "업체명 항목" if e.owners else ("슬라이드 제목" if e.headings else "본문 업체명")
        elif context is not None and e.has_text and (section == context or following[i] == context):
            company = context
            reason = "앞 업체 구간에서 이어지는 장"
        elif len(names) == 1 and not (mentioned - names):
            company = next(iter(names))
            reason = "파일명 기준"
        else:
            reason = "이 장의 소속 업체를 지정하세요."

        if strong or company is None:
            context = company
            if company is None or section != company:
                section = None
            if e.headings and company is not None:
                section = company
        if company is not None and names and company not in names:
            company = None
            reason = "파일명과 이 장의 업체가 다릅니다."
        result.append(Assignment(company, SCHEDULE if e.schedule else WORK, reason))
    return tuple(result), size
