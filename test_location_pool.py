from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from location_pool import choose_location, reset_locations


class RotationTests(unittest.TestCase):
    def setUp(self):
        folder = TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.path = Path(folder.name) / "usage.xlsx"

        from openpyxl import Workbook
        book = Workbook()
        book.active.title = "SUM"
        book.active.append(["No.", "Location code"])
        for i, code in enumerate("ABC"):
            book.active.append([i, code])
        book.save(self.path)

    def pick(self, codes):
        with choose_location(codes, self.path) as result:
            return result

    @patch("location_pool.random.choice", side_effect=lambda pool: pool[0])
    def test_two_rounds(self, choice):
        codes = ["A", "B", "C"]
        for use in (1, 2):
            self.assertCountEqual([self.pick(codes) for _ in codes],
                                  [(code, use) for code in codes])
        with self.assertRaisesRegex(RuntimeError, "exhausted"):
            self.pick(codes)
        reset_locations(self.path)
        self.assertEqual(self.pick(codes)[1], 1)

    def test_existing_mixed_history(self):
        self.pick(["A"])
        self.pick(["A"])
        self.pick(["B"])
        codes = ["A", "B", "C"]
        self.assertEqual(self.pick(codes), ("C", 1))
        self.assertCountEqual([self.pick(codes), self.pick(codes)], [("B", 2), ("C", 2)])
