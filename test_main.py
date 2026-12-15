import csv
import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

from main import export, parse_details


class TestExporter(unittest.TestCase):
    def test_details(self):
        info = parse_details("متراژ\nساخت\nاتاق\n۸۵\n۱۳۹۹\n۲\nطبقه\n۴\nتوضیحات\nطبقه\n۸")
        self.assertEqual(info, dict(area_m2="۸۵", year="۱۳۹۹", rooms="۲", floor="۴"))

    def test_missing(self):
        self.assertEqual(parse_details("توضیحات\nخانه"), {})

    def test_formats(self):
        with tempfile.TemporaryDirectory() as folder:
            path = export([dict(title="خانه", summary="=1+1")], Path(folder))
            with path.with_suffix(".csv").open(encoding="utf-8-sig", newline="") as file:
                rows = list(csv.reader(file))
            self.assertEqual(rows[1], ["خانه", "'=1+1"])
            book = load_workbook(path.with_suffix(".xlsx"))
            self.assertEqual(list(book.active.values), list(map(tuple, rows)))
            book.close()
