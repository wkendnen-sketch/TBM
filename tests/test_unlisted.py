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
        self.assertEqual(len(COMPANIES), 67)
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
