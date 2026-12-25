from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import Mock, patch

import repair_gui
import reset_password


class PasswordTests(TestCase):
    def test_key(self):
        with TemporaryDirectory() as directory:
            key = Path(directory) / "test.key"
            with self.assertRaises(ValueError):
                reset_password.configure("test-only", "mismatch", key)
            reset_password.configure("test-only", "test-only", key)
            self.assertTrue(reset_password.verify("test-only", key))
            self.assertFalse(reset_password.verify("incorrect", key))
            with self.assertRaises(FileExistsError):
                reset_password.configure("new-test", "new-test", key)

    @patch("repair_gui.reset_locations")
    @patch("repair_gui.read_codes", return_value=["A"])
    @patch("repair_gui.messagebox")
    @patch("repair_gui.simpledialog")
    @patch("repair_gui.reset_password")
    def test_reset_requires_both(self, auth, dialog, messages, codes, reset):
        gui = Mock(running=False)
        for exists, password, valid, confirm in [
            (False, "test", True, True), (True, None, True, True),
            (True, "wrong", False, True), (True, "test", True, False),
            (True, "test", True, True)
        ]:
            auth.PASSWORD_FILE.is_file.return_value = exists
            dialog.askstring.return_value = password
            auth.verify.return_value = valid
            messages.askyesno.return_value = confirm
            repair_gui.RepairGUI._reset_locations(gui)
            self.assertEqual(reset.called, bool(exists and password and valid and confirm))
        reset.assert_called_once()
