"""업로드 순서대로 개별 선택 가능한 사진을 빈 슬라이드에 배치한다."""
import io
from PIL import Image, ImageOps
from pptx import Presentation
from pptx.util import Cm

from .merger import Item, canvas_for

PHOTO = "주요 부적합 사진대지"
WIDTH, HEIGHT, GAP = Cm(11.52), Cm(5.69), Cm(0.2)


def prepare_photo(upload, target):
    target.parent.mkdir(exist_ok=True)
    with Image.open(io.BytesIO(upload.getbuffer())) as original:
        image = ImageOps.exif_transpose(original)
        image.thumbnail((2400, 2400), Image.Resampling.LANCZOS)
        if "A" in image.getbands() or "transparency" in image.info:
            image.convert("RGBA").save(target, format="PNG")
        else:
            image.convert("RGB").save(target, format="JPEG", quality=95)
    return target


def photo_sheet(items, photos, dest):
    # 원본 자료와 같은 캔버스에 삽입해 병합 시 사진 크기가 바뀌지 않도록 한다.
    width, height = canvas_for(items)
    width, height = max(width, WIDTH), max(height, HEIGHT)
    cols = max(1, (width - GAP) // (WIDTH + GAP))
    rows = max(1, (height - GAP) // (HEIGHT + GAP))
    left = (width - cols * WIDTH - (cols - 1) * GAP) // 2
    top = (height - rows * HEIGHT - (rows - 1) * GAP) // 2
    deck = Presentation()
    deck.slide_width, deck.slide_height = width, height
    for index, (name, path) in enumerate(photos):
        slot = index % (cols * rows)
        if slot == 0:
            slide = deck.slides.add_slide(deck.slide_layouts[6])
        row, col = divmod(slot, cols)
        picture = slide.shapes.add_picture(
            str(path), left + col * (WIDTH + GAP), top + row * (HEIGHT + GAP), WIDTH, HEIGHT
        )
        picture.name = f"{index + 1}. {name}"
    deck.save(dest)
    return Item("photos", f"사진 {len(photos)}개", None, PHOTO, dest, len(deck.slides), (width, height))
