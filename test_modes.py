import unittest
from unittest.mock import Mock, patch

from repair_gui import complete_repair


class ModeTests(unittest.TestCase):
    def setUp(self):
        self.form = Mock()
        self.cancel = self.form.child_window.return_value
        self.main = Mock()
        self.log = Mock()
        self.ok = self.enterContext(patch("repair_gui.ClickOK"))
        self.finish = self.enterContext(patch("repair_gui.ClickFinish"))

    def test_cancel_only(self):
        complete_repair(self.form, self.main, self.log, test_mode=True)
        self.cancel.click.assert_called_once()
        self.form.wait_not.assert_called_once()
        self.ok.assert_not_called()
        self.finish.assert_not_called()

    def test_missing_cancel(self):
        self.cancel.wait.side_effect = TimeoutError
        with self.assertRaises(TimeoutError):
            complete_repair(self.form, self.main, self.log, test_mode=True)
        self.ok.assert_not_called()
        self.finish.assert_not_called()

    def test_real(self):
        complete_repair(self.form, self.main, self.log, test_mode=False)
        self.ok.assert_called_once_with(self.form)
        self.finish.assert_called_once_with(self.main, self.log)
        self.cancel.click.assert_not_called()

    def test_preview_preserves_remaining_use(self):
        from tempfile import TemporaryDirectory
        from pathlib import Path
        from location_pool import choose_location, check_availability
        with TemporaryDirectory() as folder:
            path = Path(folder) / "usage.xlsx"
            from openpyxl import Workbook
            book = Workbook()
            book.active.title = "SUM"
            book.active.append(["No.", "Location code"])
            book.active.append([1, "R41"])
            book.save(path)
            for preview, expected in [(False, 1), (True, 2), (True, 2), (False, 2)]:
                with choose_location(["R41"], path, preview=preview) as (_, uses):
                    self.assertEqual(uses, expected)
            with self.assertRaisesRegex(RuntimeError, "exhausted"):
                check_availability(["R41"], path)


class OutcomeTests(unittest.TestCase):
    def test_return_to_entry(self):
        from repair_gui import repair_outcome, GREEN, AMBER
        main, entry = Mock(), Mock()
        self.assertEqual(repair_outcome(main, entry), ("REPAIR SUBMITTED", GREEN))
        entry.child_window.return_value.wait.side_effect = TimeoutError
        self.assertEqual(repair_outcome(main, entry), ("CHECK REPAIR-REV", AMBER))

    def test_missing_finish(self):
        from repair_gui import ClickFinish
        main = Mock()
        main.descendants.return_value = []
        with self.assertRaises(RuntimeError):
            ClickFinish(main, Mock())

    def test_station_is_not_defect(self):
        from repair_gui import FindErrorCodeEdit
        main = Mock()
        fields = [Mock(), Mock()]
        for field, value in zip(fields, ["TOUCH_UP", "F560"]):
            field.class_name.return_value = "TDBEdit"
            field.texts.return_value = [value]
        main.descendants.return_value = fields
        self.assertIs(FindErrorCodeEdit(main), fields[1])
