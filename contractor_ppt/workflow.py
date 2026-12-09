"""업로드 자료를 검사하고 화면과 생성기에 동일한 병합 순서를 제공한다."""
from dataclasses import dataclass
from pathlib import Path
from lxml.etree import XMLSyntaxError
from pymupdf import FileDataError
from zipfile import BadZipFile

from .documents import (
    COMPANIES, SCHEDULE, WORK, classify, natural, normalize_office, print_workbook,
    read_pdf, read_ppt, selected_evidence, workbook_sheets,
)
from .merger import Item


@dataclass
class Source:
    key: str
    name: str
    kind: str
    path: Path
    sheets: list | None = None
    evidence: object = None
    pages: int = 0
    size: tuple | None = None


def inspect(key, name, kind, path):
    extensions = {".ppt", ".pptx"}
    if kind == SCHEDULE:
        extensions.update({".pdf", ".xls", ".xlsx"})
    if path.suffix.lower() not in extensions:
        raise ValueError("지원하지 않는 파일 형식입니다.")
    path = normalize_office(path, path.parent / "office")
    doc = Source(key, name, kind, path)
    if path.suffix.lower() == ".xlsx":
        doc.sheets = workbook_sheets(path)
    elif path.suffix.lower() == ".pdf":
        doc.evidence, doc.pages = read_pdf(path)
    else:
        doc.evidence, doc.pages, doc.size = read_ppt(path)
    return doc


def prepare(doc, selection=()):
    path, pages, evidence = doc.path, doc.pages, doc.evidence
    if doc.sheets is not None:
        path = print_workbook(doc.path, doc.sheets, selection, doc.path.parent / "sheets")
        printed, pages = read_pdf(path)
        evidence = selected_evidence([s for s in doc.sheets if s.name in selection])
        for level, candidates in enumerate(printed.levels):
            evidence.levels[level].update(candidates)
        evidence.image_dominant = printed.image_dominant
    detection = classify(doc.name, doc.kind, evidence)
    item = Item(doc.key, doc.name, detection.company, doc.kind, path, pages, doc.size)
    return item, detection


def group_key(item):
    return (len(COMPANIES) if item.company is None else item.company, int(item.kind == WORK))


def arrange(items, orders=None):
    """지정한 같은 그룹의 순서만 적용하고, 새 파일은 자연 정렬한다."""
    orders = orders or {}
    positions = {group: {key: i for i, key in enumerate(keys)} for group, keys in orders.items()}
    def ordering(item):
        group = group_key(item)
        ranks = positions.get(group, {})
        return group, ranks.get(item.key, len(ranks)), natural(item.name), item.name, item.key
    return sorted(items, key=ordering)


def message(exc):
    if isinstance(exc, FileDataError):
        return "PDF를 읽을 수 없습니다. 파일 내용과 확장자를 확인하세요."
    if isinstance(exc, XMLSyntaxError):
        return "문서 내부의 XML을 읽을 수 없습니다. 원본을 열어 다시 저장해 주세요."
    if isinstance(exc, BadZipFile):
        return "문서의 압축 구조를 읽을 수 없습니다. 파일 손상 또는 확장자를 확인하세요."
    if isinstance(exc, KeyError):
        return f"필수 문서 구성 요소를 찾지 못했습니다 ({exc})."
    return str(exc) or "파일을 읽을 수 없습니다."
