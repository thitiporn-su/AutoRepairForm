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
            db = Path(folder) / "usage.db"
            for preview, expected in [(False, 1), (True, 2), (True, 2), (False, 2)]:
                with choose_location(["R41"], db, preview=preview) as (_, uses):
                    self.assertEqual(uses, expected)
            with self.assertRaisesRegex(RuntimeError, "exhausted"):
                check_availability(["R41"], db)
