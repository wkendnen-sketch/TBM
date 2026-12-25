import io
import sys
import unittest
from importlib import import_module
from unittest.mock import MagicMock, patch
from PIL import Image
from pptx import Presentation
from pptx.util import Cm


def upload(name):
    f = io.BytesIO()
    f.file_id = f.name = name
    return f


class ContractorPhotos(unittest.TestCase):
    def test_standalone_and_appended(self):
        with patch.dict(sys.modules, {"streamlit": MagicMock()}):
            section = import_module("contractor_ppt.section")
        photos = []
        for number in [9, 2, 4, 5, 1, 7, 3]:
            file = upload(f"{number}.png")
            Image.new("RGB", (20, 60) if number % 2 else (60, 20), (number*20,0,0)).save(file,"PNG")
            photos.append(file)
        deck = Presentation()
        deck.slides.add_slide(deck.slide_layouts[5]).shapes.title.text = "청오건설"
        work = upload("진솔.pptx")
        deck.save(work)
        st = MagicMock()
        st.session_state = {}
        left, right, photo_col = MagicMock(), MagicMock(), MagicMock()
        st.columns.return_value = [left, right, photo_col]
        right.file_uploader.return_value = []
        st.selectbox.side_effect = lambda label, options, index, **kw: options[index]
        st.button.side_effect = lambda *a, **kw: not kw["disabled"]
        saved = []
        st.download_button.side_effect = lambda *a, data, **kw: saved.append(Presentation(data))
        with patch.object(section, "st", st):
            for mixed in (False, True):
                left.file_uploader.return_value = [work] if mixed else []
                photo_col.file_uploader.return_value = photos + ([upload("손상.jpg")] if mixed else [])
                section.render_controls()
                st.error.assert_not_called()
                out = saved[-1]
                self.assertEqual(len(out.slides), 2 + int(mixed))
                if mixed:
                    self.assertEqual(out.slides[0].shapes.title.text, "청오건설")
                    self.assertIn("손상.jpg", str(st.warning.call_args_list))
                else:
                    self.assertNotIn("미확인", str(st.success.call_args_list))
                sheets = list(out.slides)[int(mixed):]
                self.assertEqual([len(s.shapes) for s in sheets], [6, 1])
                pics = [p for s in sheets for p in s.shapes]
                for i, pic in enumerate(pics):
                    self.assertEqual(pic.name, f"{i+1}. {photos[i].name}")
                    self.assertEqual((pic.width, pic.height), (4147200, 2048400))
                    self.assertEqual((pic.crop_left,pic.crop_top,pic.crop_right,pic.crop_bottom), (0,0,0,0))
                    self.assertLessEqual(pic.left+pic.width, out.slide_width)
                    self.assertLessEqual(pic.top+pic.height, out.slide_height)
                    self.assertEqual(pic.left, pics[0].left + i%2*(pic.width+Cm(0.2)))
                    self.assertEqual(pic.top, pics[0].top + i%6//2*(pic.height+Cm(0.2)))
            st.button.return_value = False
            st.button.side_effect = None
            photo_col.file_uploader.return_value = photos[::-1]
            section.render_controls()
            self.assertEqual(len(saved), 2)
            st.session_state["contractor_merge_state"]["workspace"].cleanup()
