import tempfile
import unittest
from copy import copy
from pathlib import Path
from zipfile import ZipFile

from pptx import Presentation
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.util import Inches

from contractor_ppt.documents import A, NS, WORK, slide_data, xml, xml_bytes
from contractor_ppt.merger import Item, merge
from contractor_ppt.report_colors import has_green_report


class ReportColorTest(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.directory = Path(temporary.name)

    def fixture(self, *, theme="LibreOffice", shade="18A303", override=False, mixed=False, sparse=False):
        deck = Presentation()
        page = deck.slides.add_slide(deck.slide_layouts[6])
        def table(data):
            result = page.shapes.add_table(len(data), len(data[0]), 0, 0, Inches(6), Inches(2)).table
            for row, values in zip(result.rows, data):
                for cell, text in zip(row.cells, values):
                    cell.text = text
                    cell.fill.solid()
                    cell.fill.fore_color.theme_color = MSO_THEME_COLOR.ACCENT_1
            return result
        table([["위험성 평가서", ""], ["프로젝트명", "예시"], ["협력사명", "원영"]])
        body = table([["단위작업", "작업단계", "유해·위험 요인", "감소 대책", "등급"],
                      ["예시", "", "위험", "[추가: 예시] 대책", "C"]])
        if mixed:
            body.cell(1, 0).fill.fore_color.brightness = 0.25
        if sparse:
            for cell in body.rows[1].cells:
                cell.fill.background()
        table([["출력자: 예시", "출력일시: 예시"]])
        unrelated = deck.slides.add_slide(deck.slide_layouts[6])
        page = unrelated
        table([["기타 업체 양식", "의도한 녹색"]])
        original, path = self.directory / "seed.pptx", self.directory / "sample.pptx"
        deck.save(original)
        with ZipFile(original) as source, ZipFile(path, "w") as out:
            for info in source.infolist():
                buf = source.read(info)
                if info.filename == "ppt/theme/theme1.xml":
                    root = xml(buf)
                    scheme = root.find("a:themeElements/a:clrScheme", NS)
                    scheme.set("name", theme)
                    scheme.find("a:accent1/a:srgbClr", NS).set("val", shade)
                    buf = xml_bytes(root)
                elif override and info.filename == "ppt/slides/slide1.xml":
                    root = xml(buf)
                    child = root.find("p:clrMapOvr/a:masterClrMapping", NS)
                    child.tag = f"{{{A}}}overrideClrMapping"
                    child.set("accent1", "accent2")
                    buf = xml_bytes(root)
                out.writestr(copy(info), buf)
        return path

    def test_repair_scoped_to_report_and_optional(self):
        src = self.fixture()
        self.assertTrue(has_green_report(src))
        with ZipFile(src) as z:
            _, size = slide_data(z)
        item = Item("sample", "예시", 0, WORK, src, 2, size)
        for enabled in (False, True):
            out = self.directory / f"out-{enabled}.pptx"
            self.assertEqual(merge([item], out, repair_report_colors=enabled), 2)
            with ZipFile(out) as z:
                first, other = slide_data(z)[0]
                body = xml(z.read(first)).findall(".//a:tbl", NS)[1]
                colors = body.xpath("a:tr/a:tc/a:tcPr/a:solidFill/*/@val", namespaces=NS)
                self.assertEqual(colors, ["C0C0C0"]*5 + ["FFFFFF"]*3 + ["FCBA03", "FFFFFF"]
                                 if enabled else ["accent1"]*10)
                self.assertEqual(xml(z.read(other)).xpath(".//a:tcPr/a:solidFill/*/@val", namespaces=NS),
                                 ["accent1", "accent1"])
                self.assertEqual("".join(body.xpath("a:tr[2]/a:tc[4]//a:t/text()", namespaces=NS)),
                                 "[추가: 예시] 대책")

    def test_distinguishes_normal_theme_overrides_and_deliberate_fills(self):
        for settings in [dict(theme="Office"), dict(shade="4472C4"), dict(override=True), dict(mixed=True), dict(sparse=True)]:
            with self.subTest(settings=settings):
                self.assertFalse(has_green_report(self.fixture(**settings)))
