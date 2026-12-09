"""위험성 평가서 양식에서 표 전체가 LibreOffice 녹색으로 지정된 경우를 보정한다."""
from .documents import A, NS, rel_path, relations, resolve, xml


def cell_text(cell):
    return "".join("".join(t.text or "" for t in cell.iter(f"{{{A}}}t")).split())


def table_rows(table):
    return [row.findall("a:tc", NS) for row in table.findall("a:tr", NS)]


RISK_HEADERS = {"단위작업", "작업단계", "유해·위험요인", "감소대책", "등급"}
OPINION_HEADERS = {"성명", "직종", "협력사", "내용", "작성일시"}


def report_fills(slide):
    """검증된 평가서에서만 (색상 요소, 양식의 RGB 값)을 반환한다."""
    tables = [table_rows(t) for t in slide.findall(".//a:tbl", NS)]
    roles = {}
    for rows in tables:
        if not rows:
            continue
        first = {cell_text(cell) for cell in rows[0]}
        if "위험성평가서" in first:
            labels = {cell_text(c) for row in rows[1:3] for c in row}
            if {"프로젝트명", "협력사명"} <= labels:
                roles["metadata"] = rows
        elif any(v.startswith("출력자:") for v in first) and any(v.startswith("출력일시:") for v in first):
            roles["footer"] = rows
        elif RISK_HEADERS <= first and first.isdisjoint({"적정여부", "최종등급"}):
            roles["risk"] = rows
    if not {"metadata", "footer"} <= roles.keys() or len(roles) != len(tables):
        return []
    updates = []
    for role, rows in roles.items():
        headers = [cell_text(c) for c in rows[0]]
        for i, row in enumerate(rows):
            opinion_header = role == "metadata" and i >= 3 and OPINION_HEADERS <= {cell_text(c) for c in row}
            for j, cell in enumerate(row):
                fill = cell.find("a:tcPr/a:solidFill", NS)
                if fill is None:
                    continue
                if (len(fill) != 1 or fill[0].tag != f"{{{A}}}schemeClr"
                        or fill[0].get("val") != "accent1" or len(fill[0])):
                    return []
                rgb = "FFFFFF"
                if opinion_header or (role == "risk" and i == 0):
                    rgb = "C0C0C0"
                elif (role == "risk" and j < len(headers) and headers[j] in {"유해·위험요인", "감소대책"}
                      and cell_text(cell).startswith(("[추가:", "[수정:"))):
                    rgb = "FCBA03"
                updates.append((fill[0], rgb))
    cell_count = sum(len(row) for rows in roles.values() for row in rows)
    # 일부 셀만 녹색인 양식은 원래의 강조 표시로 취급한다.
    return updates if len(updates) >= 0.9 * cell_count else []


class ReportColors:
    def __init__(self, archive):
        self.archive = archive
        self.names = set(archive.namelist())
        self.layouts = {}

    def linked_part(self, part, kind):
        if rel_path(part) not in self.names:
            return None
        links = list(relations(self.archive, part).values())
        if any(r.get("Type", "").endswith("/themeOverride") for r in links):
            return None
        targets = [resolve(part, r.get("Target")) for r in links
                   if r.get("Type", "").endswith("/" + kind) and r.get("TargetMode") != "External"]
        return targets[0] if len(targets) == 1 and targets[0] in self.names else None

    @staticmethod
    def keeps_accent(root):
        override = root.find("p:clrMapOvr/a:overrideClrMapping", NS)
        return override is None or override.get("accent1") == "accent1"

    def green_layout(self, layout):
        root = xml(self.archive.read(layout))
        master = self.linked_part(layout, "slideMaster")
        if not master or not self.keeps_accent(root):
            return False
        color_map = xml(self.archive.read(master)).find("p:clrMap", NS)
        theme = self.linked_part(master, "theme")
        if not theme or color_map is None or color_map.get("accent1") != "accent1":
            return False
        scheme = xml(self.archive.read(theme)).find("a:themeElements/a:clrScheme", NS)
        if scheme is None or scheme.get("name") != "LibreOffice":
            return False
        accent = scheme.find("a:accent1/a:srgbClr", NS)
        return accent is not None and accent.get("val", "").upper() == "18A303" and not len(accent)

    def changes(self, part, slide):
        layout = self.linked_part(part, "slideLayout")
        if not layout or not self.keeps_accent(slide):
            return []
        if layout not in self.layouts:
            self.layouts[layout] = self.green_layout(layout)
        return report_fills(slide) if self.layouts[layout] else []


def has_green_theme(archive):
    return any(b"18A303" in archive.read(n).upper() for n in archive.namelist()
               if n.startswith("ppt/theme/") and n.endswith(".xml") and "/_rels/" not in n)


def apply_report_fills(changes):
    for color, rgb in changes:
        color.tag = f"{{{A}}}srgbClr"
        color.set("val", rgb)


def expected_report_fills(slide, changes):
    by_element = dict(changes)
    return tuple(by_element.get(cell.find("a:tcPr/a:solidFill/a:schemeClr", NS))
                 for cell in slide.iter(f"{{{A}}}tc"))


def saved_fills_match(slide, expected):
    cells = list(slide.iter(f"{{{A}}}tc"))
    if len(cells) != len(expected):
        return False
    for cell, rgb in zip(cells, expected):
        if rgb is None:
            continue
        fill = cell.find("a:tcPr/a:solidFill", NS)
        if fill is None or len(fill) != 1:
            return False
        color = fill[0]
        if color.tag != f"{{{A}}}srgbClr" or len(color) or color.get("val") != rgb:
            return False
    return True
