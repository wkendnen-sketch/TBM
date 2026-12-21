import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile

from pptx import Presentation
from pptx.util import Inches
from contractor_ppt.documents import A, NS, SCHEDULE, WORK, slide_data, xml
from contractor_ppt.merger import Item, merge
from contractor_ppt.work_fonts import preserve_work_fonts


class WorkFonts(unittest.TestCase):
    def test_east_asian_font_and_language(self):
        for eastern in ("+mn-ea", "等线", "DengXian", "굴림", "현대하모니 L"):
            run = xml(f'''<a:r xmlns:a="{A}"><a:rPr lang="zh-CN" b="1" sz="1300">
                <a:latin typeface="Malgun Gothic"/><a:ea typeface="{eastern}"/>
                <a:cs typeface="Times New Roman"/></a:rPr><a:t>위험성 평가서</a:t></a:r>'''.encode())
            preserve_work_fonts(run)
            preserve_work_fonts(run)
            props = run[0]
            keep = eastern in ("굴림", "현대하모니 L")
            self.assertEqual(props[1].get("typeface"), eastern if keep else "맑은 고딕")
            self.assertEqual(props.get("lang"), "zh-CN" if keep else "ko-KR")
            self.assertEqual((props.get("b"), props.get("sz"), len(props)), ("1","1300",3))

    def test_only_work_upload_changes(self):
        with tempfile.TemporaryDirectory() as folder:
            src = Path(folder)/"risk.pptx"
            out = Path(folder)/"out.pptx"
            deck = Presentation()
            slide = deck.slides.add_slide(deck.slide_layouts[6])
            cell = slide.shapes.add_table(1,1,0,0,Inches(8),Inches(1)).table.cell(0,0)
            cell.text = "협력사명"
            run = cell.text_frame.paragraphs[0].runs[0]
            run.font.name = "맑은 고딕"
            run._r.get_or_add_rPr().set("lang", "zh-CN")
            deck.save(src)
            size = (deck.slide_width, deck.slide_height)
            merge([Item("a",src.name,0,SCHEDULE,src,1,size),
                   Item("b",src.name,0,WORK,src,1,size)],out)
            with ZipFile(out) as z:
                before, after = [xml(z.read(p)).find(".//a:r/a:rPr",NS) for p in slide_data(z)[0]]
                self.assertIsNone(before.find("a:ea",NS))
                self.assertEqual(after.find("a:ea",NS).get("typeface"), "맑은 고딕")
                self.assertEqual(after.get("lang"), "ko-KR")
