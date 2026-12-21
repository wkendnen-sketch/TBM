"""1번 작업자료에서 한글이 동아시아 테마 글꼴로 대체되는 현상을 방지한다."""
import re
from lxml import etree as E
from .documents import A

MALGUN = "맑은 고딕"
KOREAN = re.compile(r"[가-힣ㄱ-ㆎᄀ-ᇿ]")
A_TAG = "{" + A + "}"
PROPS = tuple(A_TAG + tag for tag in ("rPr", "defRPr", "endParaRPr"))
AFTER_EA = {A_TAG + tag for tag in ("cs", "sym", "hlinkClick", "hlinkMouseOver", "rtl", "extLst")}


def face(element):
    return "" if element is None else "".join(element.get("typeface", "").casefold().split())


def dengxian(name):
    return name in {"dengxian", "dengxianlight", "等线", "等线light", "等线细体"}


def preserve_work_fonts(root):
    for props in root.iter(*PROPS):
        latin = props.find(A_TAG + "latin")
        ea = props.find(A_TAG + "ea")
        western, eastern = face(latin), face(ea)
        # 명시된 다른 동아시아 글꼴(굴림, 현대하모니 등)은 그대로 둔다.
        if eastern and not eastern.startswith("+") and not dengxian(eastern) and eastern not in {"맑은고딕","malgungothic"}:
            continue
        text = props.getparent().findtext(A_TAG + "t") or ""
        korean = bool(KOREAN.search(text))
        language = props.get("lang", "").lower()
        malgun = western in {"맑은고딕", "malgungothic"}
        if not malgun and not (korean and (dengxian(eastern) or dengxian(western)
                or ((not western or western.startswith("+")) and language.startswith(("zh", "ko"))))):
            continue
        if not korean and re.search(r"[一-鿿ぁ-ヿ]", text):
            continue
        if korean and language.startswith("zh"):
            props.set("lang", "ko-KR")
        if korean and dengxian(western):
            latin.attrib.clear()
            latin.set("typeface", MALGUN)
        if eastern in {"맑은고딕", "malgungothic"}:
            continue
        if ea is None:
            # DrawingML 글꼴 순서 latin → ea → cs → sym → 하이퍼링크
            index = next((i for i, child in enumerate(props) if child.tag in AFTER_EA), len(props))
            ea = E.Element(A_TAG + "ea")
            props.insert(index, ea)
        ea.attrib.clear()
        ea.set("typeface", MALGUN)
