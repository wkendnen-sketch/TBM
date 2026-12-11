"""운영 PPT 양식에 삽입된 사진의 배치, 비율 및 네 모서리를 검사한다."""
import io
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from PIL import Image, ImageDraw, ImageOps
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Cm

import app


class PhotoFrames(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.photos = []
        # 네 모서리와 중앙을 구별해 잘림, 회전, 이전 사진의 중복 삽입을 검출한다.
        self.corners = [(210, 15, 15), (15, 145, 35), (25, 35, 195), (235, 175, 5)]
        for i, size in enumerate([(640, 160), (160, 640), (320, 320), (640, 160)]):
            path = Path(tmp.name) / f"photo{i}.png"
            image = Image.new("RGB", size, (35 + i * 30, 65, 85))
            w, h = size
            draw = ImageDraw.Draw(image)
            marker = min(size) // 4
            for color, (x, y) in zip(self.corners, [(0, 0), (w-marker, 0),
                                                    (0, h-marker), (w-marker, h-marker)]):
                draw.rectangle((x, y, x+marker-1, y+marker-1), fill=color)
            exif = Image.Exif()
            if i == 3:
                exif[274] = 6
            image.save(path, exif=exif)
            self.photos.append(path)

    def assert_frame(self, pic, box, original, *, padded=False):
        self.assertEqual((pic.left, pic.top, pic.width, pic.height), box)
        self.assertEqual((pic.crop_left, pic.crop_right, pic.crop_top, pic.crop_bottom, pic.rotation),
                         (0, 0, 0, 0, 0))
        with Image.open(original) as before, Image.open(io.BytesIO(pic.image.blob)) as after:
            photo = ImageOps.exif_transpose(before)
            w, h = photo.size
            expected_size = photo.size
            if padded:
                ratio = box[2] / box[3]
                expected_size = max(w, round(h * ratio)), max(h, round(w / ratio))
            self.assertEqual(after.size, expected_size)
            x, y = (after.width-w)//2, (after.height-h)//2
            for u, v in ((3, 3), (w-4, 3), (3, h-4), (w-4, h-4), (w//2, h//2)):
                expected, actual = photo.getpixel((u, v)), after.getpixel((x+u, y+v))
                self.assertLess(max(abs(a-b) for a, b in zip(expected, actual)), 18)
            if max(x, y) > 5:
                self.assertGreater(min(after.getpixel((0, 0))), 245)

    @staticmethod
    def box(slide, marker):
        _, shape = app.find_text_target(slide, marker)
        return shape.left, shape.top, shape.width, shape.height

    @staticmethod
    def pictures(slide):
        return [s for s in slide.shapes if s.shape_type == MSO_SHAPE_TYPE.PICTURE]

    def test_daily_photos_materials_and_hold_points(self):
        source = Presentation(app.DAILY_TEMPLATE_PPT)
        bad_box = self.box(source.slides[app.find_slide_index_by_text(source, app.DAILY_PHOTO_BOX_TEXT)],
                           app.DAILY_PHOTO_BOX_TEXT)
        material_box = self.box(source.slides[app.find_slide_index_by_text(source, app.TIME_BOX_TEXT)],
                                app.TIME_BOX_TEXT)
        bad = [app.DailySlideData(path, "점검") for path in self.photos]
        work = [app.MaterialWorkItem(path) for path in self.photos]
        slides = Presentation(app.build_daily_ppt(bad, work, work)).slides
        expected = [(box, path) for box in (bad_box, material_box, material_box) for path in self.photos]
        pictures = [s for slide in slides for s in self.pictures(slide)
                    if (s.left, s.top, s.width, s.height) in (bad_box, material_box)
                    and s.image.ext == "jpg"]
        self.assertEqual(len(pictures), len(expected))
        for pic, (box, path) in zip(pictures, expected):
            self.assert_frame(pic, box, path, padded=True)

    def test_tbm_overflow_uses_blank_template(self):
        template = Presentation(app.TEMPLATE_PPT)
        paths = [self.photos[i % len(self.photos)] for i in range(len(template.slides)+1)]
        deck = Presentation(app.build_ppt([app.SlideData(p, "점검", "중", "베", "미") for p in paths]))
        self.assertEqual(len(deck.slides), len(paths))
        for i, (slide, path) in enumerate(zip(deck.slides, paths)):
            base = template.slides[i if i < len(template.slides) else 0]
            existing = self.pictures(base)
            pics = self.pictures(slide)
            self.assertEqual([p.image.sha1 for p in pics[:-1]], [p.image.sha1 for p in existing])
            x, y, w, h = self.box(base, app.PHOTO_BOX_TEXT)
            margin = Cm(0.1)
            frame = (x + margin, y + margin, w - 2*margin, h - 2*margin)
            self.assert_frame(pics[-1], frame, path)
            marker = app.find_text_target(slide, app.PHOTO_BOX_TEXT)[1]
            self.assertEqual(marker.text, "")
            self.assertEqual(str(marker.fill.fore_color.rgb), "FFFFFF")

    def test_theme_fixed_slots_and_page_continuation(self):
        template = app.find_theme_template()
        original = Presentation(template)
        inspection = (self.photos*2)[:7]
        actions = (self.photos*2)[:5]
        uploads = []
        for path in inspection + actions:
            stream = io.BytesIO(path.read_bytes())
            stream.name = path.name
            uploads.append(stream)
        deck = Presentation(app.build_theme_ppt(template, uploads[:7], uploads[7:]))
        self.assertEqual(len(deck.slides), len(original.slides)+2)
        for slide_index, start, paths, w, h, cols in [
            (6, 6, inspection, Cm(7.64), Cm(6.15), 3),
            (8, 9, actions, Cm(10.91), Cm(6.29), 2),
        ]:
            slots = app.theme_photo_slots(original.slides[slide_index]._element, w, h, cols)
            for n in range(0, len(paths), len(slots)):
                slide = deck.slides[start + n//len(slots)]
                pics = [p for p in self.pictures(slide) if p.name.startswith("테마점검 사진 ")]
                pics.sort(key=lambda pic: int(pic.name.rsplit(" ", 1)[1]))
                chunk = paths[n:n+len(slots)]
                self.assertEqual(len(pics), len(chunk))
                for pic, slot, path in zip(pics, slots, chunk):
                    self.assert_frame(pic, (slot.x, slot.y, w, h), path)
