import unittest
from unittest.mock import MagicMock, Mock, patch
import ctypes
from PIL import Image, ImageDraw
from repair_gui import capture_grid, first_red_row


class GridTests(unittest.TestCase):
    @patch("repair_gui.win32gui")
    def test_wrong_parent(self, gui):
        gui.IsChild.return_value = False
        with self.assertRaises(RuntimeError):
            capture_grid(Mock(handle=11), Mock(handle=42))
        gui.GetDC.assert_not_called()

    @patch("repair_gui.ctypes.windll")
    @patch("repair_gui.win32gui")
    def test_capture_child_only(self, gui, dll):
        gui.GetClientRect.return_value = (0, 0, 199, 526)
        gui.CreateCompatibleDC.return_value = 88
        bitmap_handle = MagicMock()
        bitmap_handle.__int__.return_value = 99
        gui.CreateCompatibleBitmap.return_value = bitmap_handle
        def render(bitmap, size, data):
            self.assertEqual(bitmap.value, 99)
            ctypes.memmove(data, bytes([0, 0, 255, 0]), 4)
            return size
        dll.gdi32.GetBitmapBits.side_effect = render
        img = capture_grid(Mock(handle=11), Mock(handle=42))
        gui.IsChild.assert_called_once_with(11, 42)
        gui.GetDC.assert_called_once_with(42)
        hwnd, dc, flags = dll.user32.PrintWindow.call_args.args
        self.assertEqual((hwnd.value, dc.value, flags), (42, 88, 1))
        self.assertEqual(img.size, (199, 526))
        self.assertEqual(img.getpixel((0, 0)), (255, 0, 0))
        gui.DeleteDC.assert_called_once_with(88)
        gui.DeleteObject.assert_called_once_with(bitmap_handle)

    def test_first_row(self):
        img = Image.new("RGB", (199, 526), "white")
        draw = ImageDraw.Draw(img)
        draw.text((55, 5), "Error Code", fill="black")
        self.assertIsNone(first_red_row(img))
        draw.rectangle((17, 25, 159, 45), fill="red")
        draw.text((20, 27), "000000004824", fill="yellow")
        self.assertEqual(first_red_row(img), 35)

    def test_bad_crop(self):
        img = Image.new("RGB", (199, 526), "white")
        ImageDraw.Draw(img).rectangle((0, 419, 198, 525), fill="black")
        with self.assertRaises(ValueError):
            first_red_row(img)
