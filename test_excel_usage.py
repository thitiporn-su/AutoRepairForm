from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch
from openpyxl import Workbook, load_workbook
from location_pool import choose_location, reset_locations


class ExcelUsageTests(TestCase):
    def test_usage(self):
        with TemporaryDirectory() as folder:
            path = Path(folder) / "codes.xlsx"
            book = Workbook()
            book.active.title = "SUM"
            book.active.append(["No.", "Location code"])
            book.active.append([1, "R41"])
            book.create_sheet("CONFIG")["A1"] = "keep"
            book.save(path)

            def check(n, color):
                book = load_workbook(path)
                self.assertEqual(book["CONFIG"]["A1"].value, "keep")
                self.assertEqual(book["SUM"]["C2"].value, n)
                self.assertEqual(book["SUM"]["B2"].fill.fgColor.rgb[-6:], color)
                self.assertEqual(book["SUM"]["D2"].value, ["Unused", "Used once", "Used twice"][n])
                self.assertEqual(list(Path(folder).iterdir()), [path])
                book.close()

            with patch.object(Path, "replace", side_effect=PermissionError):
                with self.assertRaisesRegex(RuntimeError, "Close"):
                    with choose_location(["R41"], workbook=path):
                        pass
            with choose_location(["R41"], workbook=path):
                pass
            check(1, "FFDF80")
            with choose_location(["R41"], preview=True, workbook=path):
                pass
            check(1, "FFDF80")
            with choose_location(["R41"], workbook=path):
                pass
            check(2, "FF9999")
            reset_locations(workbook=path)
            check(0, "000000")
            with choose_location(["R41"], workbook=path) as (_, use):
                self.assertEqual(use, 1)
