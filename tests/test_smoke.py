import subprocess
import sys
import tempfile
import unittest
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook


ROOT = Path(__file__).resolve().parents[1]


def workbook(path, rows):
    book = Workbook()
    for row in rows:
        book.active.append(row)
    book.save(path)


class DateSmokeTests(unittest.TestCase):
    def test_column_first_and_only_mixed_date_types_and_three_pairs(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            workbook(root / "first.xlsx", [
                ["Dato"], [datetime(2026, 1, 15, 17)], ["15.01.2026"], ["2026-02-02"]
            ])
            workbook(root / "next.xlsx", [["Annet", "Dato"], [1, "2026-01-15"], [2, None]])
            workbook(root / "last.xlsx", [["Dato"], ["02.02.2026"]])
            subprocess.run(
                [sys.executable, str(ROOT / "main.py"), "first.xlsx", "next.xlsx", "last.xlsx"],
                cwd=root, check=True, capture_output=True,
            )
            report = (root / "rapport_over_dato_kraesjer.txt").read_text(encoding="utf-8")
            self.assertEqual(report.count("2026-01-15"), 1)
            self.assertEqual(report.count("2026-02-02"), 1)
            self.assertIn("Ingen overlappende datoer mellom next.xlsx og last.xlsx.", report)

    def test_missing_column_fails_without_writing_report(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            workbook(root / "bad.xlsx", [["Datoer"], ["2026-01-15"]])
            workbook(root / "ok.xlsx", [["Dato"], ["2026-01-15"]])
            result = subprocess.run(
                [sys.executable, str(ROOT / "main.py"), "bad.xlsx", "ok.xlsx"],
                cwd=root, text=True, capture_output=True,
            )
            self.assertNotEqual(result.returncode, 0)
            self.assertIn("bad.xlsx", result.stderr)
            self.assertFalse((root / "rapport_over_dato_kraesjer.txt").exists())
