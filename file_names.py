"""사용자가 보는 파일명에 한국 날짜를 한 번만 붙인다."""
from datetime import datetime, timedelta, timezone
from pathlib import Path
import os
import re
import tempfile

KST = timezone(timedelta(hours=9))


def tbm_name():
    now = datetime.now(KST)
    period = "오후" if 8 * 60 <= now.hour * 60 + now.minute <= 13 * 60 else "오전"
    return f"{now:%y.%m.%d} 조회자료({period}).pptx"


def dated_name(filename, number=1, day=None, *, already_dated=False):
    day = day or datetime.now(KST).strftime("%Y%m%d")
    name = str(filename).replace(chr(92), "/").rsplit("/", 1)[-1]
    name = re.sub(r'[\x00-\x1f<>:"|?*]', "_", name).rstrip(" .") or "파일"
    name = name.removeprefix(day + "_")
    stem, ext = os.path.splitext(name)
    suffix = f" ({number})" if number > 1 else ""
    prefix = "" if already_dated else day + "_"
    budget = 255 - len((prefix + suffix + ext).encode("utf-8"))
    if budget < 4:
        raise ValueError("파일 확장자가 너무 깁니다.")
    stem = stem.encode("utf-8")[:budget].decode("utf-8", "ignore")
    return prefix + stem + suffix + ext


def save_dated(directory, filename, data, remaining, *, deduplicate=True, already_dated=False):
    """Linux에서 완성된 파일만 공개하고 동시 저장 시 기존 파일을 덮어쓰지 않는다."""
    directory = Path(directory)
    day = datetime.now(KST).strftime("%Y%m%d")
    number = 1
    while True:
        path = directory / dated_name(filename, number, day, already_dated=already_dated)
        if path.exists():
            try:
                if deduplicate and path.is_file() and path.stat().st_size == len(data):
                    with path.open("rb") as existing:
                        if all(existing.read(65536) == data[i:i+65536] for i in range(0, len(data), 65536)):
                            return str(path), False
            except FileNotFoundError:
                continue
            number += 1
            continue
        if len(data) > remaining:
            raise OverflowError("보관함 용량 초과")
        with tempfile.NamedTemporaryFile(dir=directory, prefix=".pending-") as tmp:
            tmp.write(data)
            tmp.flush()
            try:
                os.link(tmp.name, path)
            except FileExistsError:
                continue
        return str(path), True
