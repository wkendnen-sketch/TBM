import tempfile
import unittest
from pathlib import Path

import pymupdf
from openpyxl import Workbook
from pptx import Presentation
from pptx.util import Inches

from contractor_ppt.documents import COMPANIES, SCHEDULE, WORK, company_label, file_companies, hits
from contractor_ppt.workflow import arrange, inspect, prepare_schedule, work_items


class UnlistedCompanies(unittest.TestCase):
    def test_nested_names_and_ambiguous_abbreviation(self):
        self.assertEqual(len(COMPANIES), 75)
        for name in ("금성전설산업", "금성설비기술공영", "케이이씨", "케이씨씨", "케이씨씨글라스"):
            match, = hits(name)
            self.assertIn(name, COMPANIES[match])
        self.assertEqual(len(hits("금성")), 2)
        self.assertEqual(file_companies("주식회사 가온토건_작업자료-2.pptx"), {"가온토건"})

    def test_unknowns_group_across_formats_at_end(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            deck = Presentation()
            for name in ("(주)한빛토건", "새빛산업", "원영건업", "주식회사 한빛토건"):
                slide = deck.slides.add_slide(deck.slide_layouts[6])
                table = slide.shapes.add_table(1, 2, 0, 0, Inches(8), Inches(1)).table
                table.cell(0, 0).text, table.cell(0, 1).text = "협력사명", name
            path = root / "혼합.pptx"
            deck.save(path)
            doc = inspect("work", path.name, WORK, path)
            work = work_items(doc, [(a.company, a.kind) for a in doc.assignments])
            workbook = Workbook()
            workbook.active.append(["업체명", "한빛토건(주)"])
            path = root / "주간공정표.xlsx"
            workbook.save(path)
            doc = inspect("xlsx", path.name, SCHEDULE, path)
            xlsx, _ = prepare_schedule(doc, [workbook.active.title])
            path = root / "주간공정표.pdf"
            with pymupdf.open() as pdf:
                page = pdf.new_page()
                page.insert_text((30, 42), "업체명: 새빛산업", fontname="korea")
                pdf.save(path)
            schedule, _ = prepare_schedule(inspect("pdf", path.name, SCHEDULE, path))
            plan = arrange([*reversed(work), schedule, xlsx])
            self.assertEqual([(company_label(i.company), i.kind, i.pages) for i in plan],
                             [(COMPANIES[0], WORK, 1), ("새빛산업", SCHEDULE, 1),
                              ("새빛산업", WORK, 1), ("한빛토건", SCHEDULE, 1), ("한빛토건", WORK, 2)])

    def test_roster_and_site_labels(self):
        from contractor_ppt.documents import named_companies
        for i, name in enumerate(COMPANIES):
            self.assertEqual(hits(name), {i})
            self.assertEqual(named_companies(name), {i})
        self.assertEqual(hits("제이엠에스건설"), {COMPANIES.index("제이엠에스건설㈜")})
        self.assertEqual(hits("에이치애비뉴"), hits("에이치애비뉴앤컴퍼니"))
        self.assertFalse(named_companies("56주차예정"))
        self.assertFalse(file_companies("현대 오산 공정표(26.12.28_27.01.10).xlsx"))

    def test_failure_removes_only_the_broken_source(self):
        from contractor_ppt.merger import Item, merge_available
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            deck = Presentation()
            deck.slides.add_slide(deck.slide_layouts[5]).shapes.title.text = "확인 전"
            deck.save(root / "unknown.pptx")
            bad = root / "broken.pptx"
            bad.write_bytes(b"broken")
            items = [Item("bad1", bad.name, 0, WORK, bad, 1, None, (1,), "bad"),
                     Item("ok", "unknown.pptx", None, WORK, root / "unknown.pptx", 1),
                     Item("bad2", bad.name, None, WORK, bad, 1, None, (2,), "bad")]
            count, failed = merge_available(items, root / "out.pptx")
            self.assertEqual((count, list(failed)), (1, ["bad"]))
            self.assertEqual(Presentation(root / "out.pptx").slides[0].shapes.title.text, "확인 전")

    def test_download_without_manual_assignment(self):
        import io
        import sys
        from unittest.mock import MagicMock, patch
        from importlib import import_module
        with patch.dict(sys.modules, {"streamlit": MagicMock()}):
            section = import_module("contractor_ppt.section")
        def upload(name, title):
            stream = io.BytesIO()
            stream.name = stream.file_id = name
            if title:
                deck = Presentation()
                deck.slides.add_slide(deck.slide_layouts[5]).shapes.title.text = title
                deck.save(stream)
            return stream
        for partial in (False, True):
            st = MagicMock()
            st.session_state = {}
            st.container.return_value = st
            st.columns.return_value = [MagicMock(), MagicMock(), MagicMock()]
            for column in st.columns.return_value:
                column.button.return_value = False
            st.columns.side_effect = lambda n: st.columns.return_value[:2] if n == 2 else st.columns.return_value
            files = [upload("진솔.pptx", "청오건설"), upload("주간.pptx", "미정")]
            if partial:
                files += [upload("손상.pptx", None), upload("가온토건.pptx", "기타"),
                          upload("우노건설.pptx", "우노건설"), upload("원영.pptx", "원영")]
            st.columns.return_value[0].file_uploader.return_value = files
            st.columns.return_value[1].file_uploader.return_value = []
            st.columns.return_value[2].file_uploader.return_value = []
            st.selectbox.side_effect = lambda label, options, index, **kw: options[index]
            st.button.side_effect = lambda *a, **kw: not kw["disabled"]
            saved = []
            st.download_button.side_effect = lambda *a, data, **kw: saved.append(Presentation(data))
            with patch.object(section, "st", st):
                section.render_controls()
            st.session_state["contractor_merge_state"]["workspace"].cleanup()
            st.error.assert_not_called()
            self.assertEqual(len(saved), 1)
            titles = [s.shapes.title.text for s in saved[0].slides]
            self.assertEqual(titles, (["원영", "우노건설", "기타"] if partial else []) + ["미정", "청오건설"])
            if partial:
                st.success.assert_not_called()
                self.assertIn("손상.pptx", str(st.warning.call_args_list))
