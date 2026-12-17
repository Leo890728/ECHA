import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from unittest import mock

import log_file


class LogFileTest(unittest.TestCase):
    def setUp(self) -> None:
        self._dir = tempfile.TemporaryDirectory()
        self.path = Path(self._dir.name) / "echa.log"

    def tearDown(self) -> None:
        self._dir.cleanup()

    def test_format_and_append(self) -> None:
        time = datetime(2026, 12, 17, 13, 49, 57)
        log_file.append(time, "error", "抓取失敗", ["71-43-2・分類報告：逾時"], path=self.path)
        log_file.append(time, "success", "完成", path=self.path)
        self.assertEqual(
            self.path.read_text(encoding="utf-8"),
            "2026-12-17 13:49:57 ERROR 抓取失敗\n"
            "    71-43-2・分類報告：逾時\n"
            "2026-12-17 13:49:57 OK    完成\n",
        )

    def test_rotates_when_too_large(self) -> None:
        self.path.write_text("x" * 50, encoding="utf-8")
        with mock.patch.object(log_file, "LOG_MAX_BYTES", 10):
            log_file.append(datetime(2026, 1, 1), "info", "new", path=self.path)
        self.assertEqual(
            (self.path.parent / "echa.log.1").read_text(encoding="utf-8"), "x" * 50
        )
        self.assertTrue(self.path.read_text(encoding="utf-8").endswith("new\n"))

    def test_unwritable_path_is_ignored(self) -> None:
        log_file.append(datetime(2026, 1, 1), "info", "x", path=Path(self._dir.name))


if __name__ == "__main__":
    unittest.main()
