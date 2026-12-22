from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from datetime import datetime, timezone
from unittest.mock import patch

from file_names import dated_name, save_dated, KST


class FileNames(TestCase):
    def test_korea_midnight(self):
        with patch("file_names.datetime") as clock:
            clock.now.return_value = datetime(2026,12,21,15,0,tzinfo=timezone.utc).astimezone(KST)
            name = dated_name("점검사진 (1).JPG")
            clock.now.assert_called_with(KST)
            self.assertEqual(name, "20261222_점검사진 (1).JPG")
            self.assertEqual(dated_name(name), name)

    def test_duplicate_and_collision(self):
        with TemporaryDirectory() as d:
            def save(data):
                return save_dated(d, "작업(1).pptx", data, 1024)
            first, new = save(b"abc")
            self.assertTrue(new)
            second, new = save(b"def")
            self.assertTrue(new)
            self.assertTrue(second.endswith("작업(1) (2).pptx"))
            self.assertEqual(save(b"def"), (second, False))
            self.assertEqual(Path(first).read_bytes(), b"abc")
            self.assertEqual(Path(second).read_bytes(), b"def")
            with self.assertRaises(OverflowError):
                save_dated(d, "기타.pdf", b"overflow", 2)

    def test_long_name(self):
        name = dated_name("../" + "공정표"*60 + ".xlsx", 2)
        self.assertNotIn("/", name)
        self.assertLessEqual(len(name.encode()), 255)
        self.assertTrue(name.endswith(" (2).xlsx"))
