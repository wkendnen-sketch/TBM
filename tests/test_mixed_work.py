"""python -m unittest discover -s tests"""
import io
import tempfile
import unittest
from pathlib import Path
from dataclasses import replace

import pymupdf
from pptx import Presentation
from pptx.util import Inches
from PIL import Image

from contractor_ppt.documents import COMPANIES, SCHEDULE, WORK
from contractor_ppt.merger import merge
from contractor_ppt.workflow import arrange, inspect, prepare_schedule, work_items


class MixedWork(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.folder = Path(self.temp.name)
        self.deck = Presentation()

    def add(self, title, owner=None):
        slide = self.deck.slides.add_slide(self.deck.slide_layouts[5])
        slide.shapes.title.text = title
        if owner is not None:
            table = slide.shapes.add_table(1, 3, Inches(1), Inches(2), Inches(7), Inches(1)).table
            for cell, text in zip(table.rows[0].cells, ["협력사명", owner, ""]):
                cell.text = text
        return slide

    def inspect(self, name="위평.pptx"):
        src = self.folder / name
        self.deck.save(src)
        return inspect("risk", src.name, WORK, src)

    def test_group_by_slide_and_preserve_internal_links(self):
        first = self.add("유리 작업", "KCC글라스")
        second = self.add("도장 작업", "KCC")
        self.add("유리 점검", "KCC글라스")
        link = first.shapes.add_textbox(Inches(1), Inches(3), Inches(2), Inches(1))
        link.text = "관련 페이지"
        link.click_action.target_slide = second
        doc = self.inspect()
        parts = work_items(doc, [(a.company, a.kind) for a in doc.assignments])
        pdf = self.folder / "KCC.pdf"
        with pymupdf.open() as d:
            d.new_page().insert_text((50, 60), "KCC schedule")
            d.save(pdf)
        schedule, _ = prepare_schedule(inspect("schedule", pdf.name, SCHEDULE, pdf))
        plan = arrange(parts + [schedule])
        self.assertEqual([(i.company,i.kind,i.pages) for i in plan],
                         [(5,SCHEDULE,1),(5,WORK,1),(6,WORK,2)])
        out = self.folder / "out.pptx"
        self.assertEqual(merge(plan, out), 4)
        slides = list(Presentation(out).slides)
        self.assertEqual([s.shapes.title.text for s in slides[1:]], ["도장 작업","유리 작업","유리 점검"])
        self.assertEqual(slides[2].shapes[-1].click_action.target_slide.slide_id, slides[1].slide_id)
        with self.assertRaisesRegex(ValueError, "누락되거나 중복"):
            merge([parts[0], replace(parts[1], slide_numbers=(1,))], out)

    def test_ambiguous_pages_and_manual_assignment(self):
        self.add("진솔·원영 합동 작업")
        self.add("진솔 2주간 공정표/위험성평가")
        self.add("현장 점검")
        slide = self.deck.slides.add_slide(self.deck.slide_layouts[6])
        picture = io.BytesIO()
        Image.new("RGB", (10,10)).save(picture,"PNG")
        slide.shapes.add_picture(io.BytesIO(picture.getvalue()), 0, 0)
        self.add("시공 계획", "미등록회사")
        self.add("작업자료", "원영")
        doc = self.inspect()
        self.assertEqual([a.company for a in doc.assignments], [None,1,1,None,"미등록회사",0])
        self.assertEqual(doc.assignments[4].reason, "업체명 항목")
        self.assertEqual(doc.assignments[1].kind, SCHEDULE)
        assigned = [((0 if a.company is None else a.company),a.kind) for a in doc.assignments]
        parts = arrange(work_items(doc,assigned))
        self.assertEqual([p.slide_numbers for p in parts], [(1,4,6),(2,),(3,),(5,)])
        self.assertEqual(merge(parts,self.folder / "out.pptx"), 6)

    def test_filename_conflict_is_local(self):
        self.add("평가서", "진솔")
        self.add("평가서", "원영")
        doc = self.inspect("진솔.pptx")
        self.assertEqual([a.company for a in doc.assignments], [1,None])
        self.assertIn("파일명", doc.assignments[1].reason)

    def test_new_contractors_follow_existing_order_in_mixed_deck(self):
        firms = ["대오정공", "디에스시스템", "매송시스템", "삼현종합", "새턴바스"]
        self.assertEqual(COMPANIES[26:32], ("㈜웰시스템", *("㈜" + name for name in firms)))
        for name in reversed(firms):
            self.add("위험성 평가서", "(주) " + name)
        self.add("위험성 평가서", "주식회사 웰시스템")
        doc = self.inspect()
        plan = arrange(work_items(doc, [(a.company, a.kind) for a in doc.assignments]))
        self.assertEqual([(i.company, i.slide_numbers) for i in plan],
                         [(26, (6,)), (27, (5,)), (28, (4,)), (29, (3,)), (30, (2,)), (31, (1,))])
