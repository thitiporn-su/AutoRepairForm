from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import Mock, patch

import repair_gui as app


class ActivityTests(TestCase):
    @patch("repair_gui.reset_locations")
    @patch("repair_gui.read_codes", return_value=["R41"])
    @patch("repair_gui.messagebox")
    @patch("repair_gui.simpledialog")
    @patch("repair_gui.reset_password")
    def test_history_survives_reset(self, auth, dialog, messages, codes, reset):
        with TemporaryDirectory() as folder:
            path = Path(folder) / "Active.log"
            gui = app.RepairGUI.__new__(app.RepairGUI)
            gui.running = False
            gui.root = Mock()
            gui.root.after.side_effect = lambda delay, call: call()
            for name in ("log_text", "sn_var", "last_sn", "sn_entry", "_set_status", "_set_result"):
                setattr(gui, name, Mock())
            dialog.askstring.return_value = "private-test-value"
            auth.verify.side_effect = [False, True]
            messages.askyesno.return_value = True
            append = app.append_activity
            with patch("repair_gui.append_activity", side_effect=lambda msg: append(msg, path)):
                gui._log("Previous scan")
                gui._reset_locations()
                gui._reset_locations()
                gui._clear_log()
            history = path.read_text(encoding="utf-8")
            self.assertIn("Previous scan", history)
            self.assertIn("Location reset denied", history)
            self.assertIn("Location reset complete", history)
            self.assertNotIn(dialog.askstring.return_value, history)
            reset.assert_called_once()
