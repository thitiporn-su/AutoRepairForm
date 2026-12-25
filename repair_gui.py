import ctypes
import traceback

def SetDPIAware():
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass

SetDPIAware()

import time
import threading
import win32gui
import win32api
import win32file
import win32con
from ntsecuritycon import FILE_APPEND_DATA
from datetime import datetime
from PIL import Image
from contextlib import ExitStack
import tkinter as tk
from tkinter import messagebox, simpledialog
import sys
import reset_password
from location_pool import BASE, WORKBOOK, check_availability, choose_location, read_config, read_codes, reset_locations
from tkinter import font as tkfont
from pywinauto import Application, Desktop

# ============================================================
#  COLOR PALETTE
# ============================================================
BG_PAGE   = "#F8FAFC"
BG_PANEL  = "#FFFFFF"
BG_INPUT  = BG_PANEL
BORDER    = "#CBD5E1"
TEXT_PRI  = "#0F172A"
TEXT_SEC  = "#64748B"
TEXT_MONO = TEXT_PRI

# Background, accent, and text for each status.
BLUE_BG, BLUE, BLUE_HOVER = "#EFF6FF", "#2563EB", "#1E40AF"
RED_BG, RED_ERR, RED_TEXT = "#FEF2F2", "#DC2626", "#991B1B"
GREEN_BG, GREEN, GREEN_TEXT = "#F0FDF4", "#16A34A", "#166534"
YELLOW_BG, AMBER, YELLOW_TEXT = "#FEFCE8", "#EAB308", "#854D0E"
STATUS_BG = {BLUE: BLUE_BG, GREEN: GREEN_BG, AMBER: YELLOW_BG, RED_ERR: RED_BG}
STATUS_TEXT = {BLUE: BLUE_HOVER, GREEN: GREEN_TEXT, AMBER: YELLOW_TEXT, RED_ERR: RED_TEXT}

# ============================================================
#  DPI HELPER
# ============================================================

def GetDPI():
    ''' 
    Get screen resolution and 96 is default DPI (100% scaling) 
    
    '''
    try:
        hdc = ctypes.windll.user32.GetDC(0)
        dpi = ctypes.windll.gdi32.GetDeviceCaps(hdc, 88)
        ctypes.windll.user32.ReleaseDC(0, hdc)
        return dpi
    except Exception:
        return 96


# ============================================================
#  GRAB WINDOW
# ============================================================

def capture_grid(main_form, grid):
    """Render only the child grid client area, independent of desktop offsets."""
    hwnd = grid.handle
    if not win32gui.IsChild(main_form.handle, hwnd) or not win32gui.IsWindowVisible(hwnd):
        raise RuntimeError("Error grid is not visible inside the selected Repair-Rev window")
    _, _, width, height = win32gui.GetClientRect(hwnd)
    if width < 60 or height < 40:
        raise RuntimeError("Error grid too small to capture")

    with ExitStack() as cleanup:
        dc = win32gui.GetDC(hwnd)
        cleanup.callback(win32gui.ReleaseDC, hwnd, dc)
        bitmap = win32gui.CreateCompatibleBitmap(dc, width, height)
        cleanup.callback(win32gui.DeleteObject, bitmap)
        target = win32gui.CreateCompatibleDC(dc)
        cleanup.callback(win32gui.DeleteDC, target)
        old = win32gui.SelectObject(target, bitmap)
        cleanup.callback(win32gui.SelectObject, target, old)
        # PW_CLIENTONLY excludes the grid border and scrollbars.
        if not ctypes.windll.user32.PrintWindow(
                ctypes.c_void_p(hwnd), ctypes.c_void_p(target), 1):
            raise RuntimeError("Repair-Rev could not render the error grid")
        data = ctypes.create_string_buffer(width * height * 4)
        size = ctypes.windll.gdi32.GetBitmapBits(ctypes.c_void_p(int(bitmap)), len(data), data)
        if size != len(data):
            raise RuntimeError("Incomplete grid image. Check display color depth.")
        return Image.frombytes("RGB", (width, height), data.raw, "raw", "BGRX", 0, 1)


def first_red_row(img):
    width, height = img.size
    if width < 60 or height < 40:
        raise ValueError("Error grid too small")
    # The Error Code header contains dark text on a light background.
    header = img.crop((width * 3 // 10, 3, width * 65 // 100, 21)).convert("L")
    low, high = header.getextrema()
    if low > 150 or high < 180:
        raise ValueError("Missing grid header or invalid capture. Check debug_grid.png")
    pixels = img.load()
    start = None
    for y in range(height):
        if sum(is_red_bg(*pixels[x, y]) for x in range(width)) > width * 0.05:
            if start is None:
                start = y
        elif start is not None:
            if y - start >= 3:
                return (start + y - 1) // 2
            start = None
    if start is not None and height - start >= 3:
        return (start + height - 1) // 2
    return None


def is_red_bg(r, g, b):
    '''
    Dynamic red detection

    '''
    if r < 80:
        return False
    total = r + g + b
    if total < 100:
        return False

    r_ratio = r / total
    if r_ratio < 0.50:          
        return False
    if g / total > 0.30:       
        return False
    if b / total > 0.30:      
        return False
    if r < g + 30:           
        return False
    if r < b + 30:           
        return False

    return True


# ============================================================
#  WINDOW HELPERS
# ============================================================

def WaitForMainForm(timeout=10):
    '''
    Detect the main form (TfrmMain) that appears after clicking Repair
    Note : TfrmMain is the main form class in Repair-Rev where the error code grid is located
    
    '''
    start = time.time()
    while time.time() - start < timeout:
        for w in Desktop(backend="win32").windows(title_re=r"^Repair-Rev"):
            if w.class_name() == "TfrmMain":
                return w
        time.sleep(0.5)
    raise RuntimeError(f"Timeout {timeout}s: TfrmMain did not appear")


def WaitForRepairWindow(timeout=10):
    start = time.time()
    while time.time() - start < timeout:
        wins = Desktop(backend="win32").windows(title_re=r"^Repair Window")
        if wins:
            return wins[0]
        time.sleep(0.5)
    raise RuntimeError(f"Timeout {timeout}s: Repair Window did not appear")


# ============================================================
#  FIND CONTROLS
# ============================================================
def FindErrorCodeDBGrid(main_form):

    '''
    Finds all TDBGrid and use heuristics button to identify the correct grid.
    Note : TDBGrid is the grid class used in Repair-Rev to display error codes, but there may be multiple grids for different purposes.
    
    '''

    all_grids = []
    for child in main_form.descendants():
        try:
            if child.class_name() == "TDBGrid" and child.is_visible():
                all_grids.append(child)
        except Exception:
            pass

    if not all_grids:
        return None

    for child in main_form.descendants():
        try:
            if child.class_name() == "TBitBtn" and child.texts()[0] in ("New", "Remove"):
                btn_rect = child.rectangle()
                for grid in all_grids:
                    r = grid.rectangle()
                    if r.bottom <= btn_rect.top and abs(r.left - btn_rect.left) < 50:
                        return grid
        except Exception:
            pass

    leftmost = min(all_grids, key=lambda g: g.rectangle().left)
    return leftmost


def FindErrorCodeEdit(main_form):
    '''
    Finds TDBEdit that likely contains the error code after clicking the red row by textstart or length of text.
    Note : TDBEdit is used to display and edit a specific database field through a textbox UI.

    '''
    all_edits = []
    for child in main_form.descendants():
        try:
            if child.class_name() == "TDBEdit" and child.is_visible():
                all_edits.append(child)
        except Exception:
            pass

    for edit in all_edits:
        value = edit.texts()[0].strip()
        if ((len(value) == 12 and value.startswith("0") and value.isdigit())
                or (value.startswith("F") and value[1:].isdigit())):
            return edit
    return None


def SelectPhenomenon(repair_win_handle, value):
    '''
    Select the phenomenon from the dropdown in the Repair Window by detecting first char.
    Note : TComboBox is a dropdown list combined with a text box.

    '''
    try:
        app = Desktop(backend="win32")
        form = app.window(handle=repair_win_handle.handle)
        form.set_focus()
        time.sleep(0.3)

        all_combos = []
        for cb in form.descendants():
            try:
                if cb.class_name() == "TComboBox" and cb.is_visible():
                    r = cb.rectangle()
                    all_combos.append((cb, r))
            except Exception:
                pass

        if not all_combos:
            return False

        target_cb = min(all_combos, key=lambda x: (x[1].top, x[1].left))[0]
        r = target_cb.rectangle()
        target_cb.click_input(coords=(r.width() // 2, r.height() // 2))
        time.sleep(0.2)
        target_cb.set_focus()
        time.sleep(0.2)

        try:
            target_cb.select(value)
            return True
        except Exception:
            pass

        first_char = value[0] if value else ""
        if first_char:
            form.set_focus()
            time.sleep(0.2)
            form.type_keys(first_char)
            time.sleep(0.1)
            form.type_keys("{ENTER}")
            time.sleep(0.1)
            form.type_keys("{TAB}")
            return True

        return False

    except Exception as e:
        return False

def GetPanelEdits(form):
    '''
    Find all visible TEdit fields on the left side of the form and return them sorted from top to bottom.
    
    '''
    form_rect = form.rectangle()
    form_mid  = form_rect.left + (form_rect.right - form_rect.left) // 2

    top_panel    = []  # Failure Code, Failure Desc
    middle_panel = []  # LinkMonumber, Location Code, Part No.

    for c in form.descendants():
        try:
            if c.class_name() == "TEdit" and c.is_visible():
                r = c.rectangle()
                if r.left >= form_mid:
                    continue  # ข้ามฝั่งขวา (Repairer, Memo)

                # แยกด้วย top — 2 panel อยู่คนละช่วง y
                # panel บน (Failure) top น้อย, panel กลาง (Location) top มากกว่า
                top_panel.append((c, r))
        except:
            pass

    top_panel.sort(key=lambda x: x[1].top)
    return [c for c, r in top_panel]


def FocusFailureCode(form):
    '''
    Set focus on the 'Failure Code' edit field.
    
    '''
    edits = GetPanelEdits(form)
    # index 0 = Failure Code
    if edits:
        edits[0].click_input()
        return edits[0]
    return None


def FocusLocationCode(form):
    '''
    Set focus on the 'Location Code' edit field.

    '''
    edits = GetPanelEdits(form)
    # index 3 = Location Code (skip Failure Code, Failure Desc, LinkMonumber)
    if len(edits) >= 4:
        edits[3].click_input()
        return edits[3]
    return None


def FillDutyCombos(form, duty_code, reason_code, handling, duty_department, log_fn):
    '''
    Fill the duty-related combo boxes with the provided values.
    
    '''
    targets = []
    for c in form.descendants():
        try:
            if c.class_name() == "TComboBox" and c.is_visible():
                targets.append((c, c.rectangle()))
        except:
            pass

    targets.sort(key=lambda x: x[1].top)

    # index → field mapping จาก debug
    fields = [
        (2, duty_code,       "Duty Code"),
        (3, reason_code,     "Reason Code"),
        (4, handling,        "Handling"),
        (5, duty_department, "Duty Department"),
    ]

    for idx, value, label in fields:
        if idx >= len(targets):
            log_fn(f"  │  └ ✗ {label} index={idx} not found", RED_ERR)
            continue

        c = targets[idx][0]
        log_fn(f"  │ [{label}] = '{value}'", BLUE)
        try:
            c.select(value)
            log_fn(f"  │  └ ✓ Set via select()", GREEN)
        except Exception:
            try:
                c.click_input()
                time.sleep(0.1)
                c.type_keys(value[:2])
                time.sleep(0.1)
                c.type_keys("{ENTER}")
                log_fn(f"  │  └ ✓ Set via type_keys()", GREEN)
            except Exception as e:
                log_fn(f"  │  └ ✗ Failed: {e}", RED_ERR)

def complete_repair(form, main_form, log_fn, *, test_mode):
    if test_mode:
        cancel = form.child_window(title_re=r"(?i)^&?Cancel$")
        cancel.wait("visible enabled", timeout=3)
        cancel.click()
        form.wait_not("visible", timeout=5)
        log_fn("TEST: Cancel clicked. Finish skipped. Location usage unchanged.", BLUE)
        return
    ClickOK(form)
    form.wait_not('visible', timeout=5)
    ClickFinish(main_form, log_fn)


def ClickOK(form):
    '''
    Click the OK button on the form.
    
    '''
    try:
        form.child_window(title="OK", class_name="TBitBtn").click()
        time.sleep(0.3)
    except Exception as e:
        raise

def ClickFinish(main_form, log_fn):
    for button in main_form.descendants():
        if (button.class_name() == "TBitBtn" and button.window_text() == "Finish"
                and button.is_visible() and button.is_enabled()):
            button.click_input()
            log_fn("Finish clicked. Checking for serial entry...", BLUE)
            return
    raise RuntimeError("Finish unavailable. Check Repair-Rev before retrying.")


def repair_outcome(main, entry):
    try:
        main.wait_not("visible", timeout=6)
        for control in (entry.child_window(title="Repair", class_name="TBitBtn", found_index=0),
                        entry.child_window(class_name="TEdit", found_index=0)):
            control.wait("ready", timeout=3)
    except Exception:
        return "CHECK REPAIR-REV", AMBER
    return "REPAIR SUBMITTED", GREEN


def GetFirstRedErrorCode(main_form, phenomenon_value,
                         failure_code,
                         duty_code, reason_code, handling, duty_department,
                         log_fn, status_fn, *, test_mode):
    '''
    UI flow to detect red row, click it, read error code, open Repair Window, fill details, and submit.
    
    '''

    code          = None
    found_red_row = False

    # ── Step 1: หา Grid ─────────────────────────────────────
    status_fn("FINDING GRID", AMBER)
    log_fn("  ┌ Step 1/7 · Finding Error Code Grid...", BLUE)
    target_grid = FindErrorCodeDBGrid(main_form)
    if not target_grid:
        log_fn("  └ ✗ Error Code Grid not found", RED_ERR)
        raise RuntimeError("Error Code Grid not found")
    status_fn("SCANNING", AMBER)
    for attempt in range(3):
        if attempt:
            time.sleep(0.4)
        img = capture_grid(main_form, target_grid)
        debug_path = BASE / "debug_grid.png"
        img.save(debug_path)
        log_fn(f"Grid capture {attempt + 1} saved to {debug_path}", BLUE)
        row = first_red_row(img)
        if row is not None:
            break
    else:
        log_fn("No red rows in three grid captures", GREEN)
        return None, False

    found_red_row = True
    status_fn("SELECTING", AMBER)
    coords = (img.width // 2, row)
    click_x, first_red_y = win32gui.ClientToScreen(target_grid.handle, coords)
    if (win32gui.GetClientRect(target_grid.handle)[2:] != img.size or
            win32gui.WindowFromPoint((click_x, first_red_y)) != target_grid.handle):
        raise RuntimeError("Error grid resized or covered before selection")
    target_grid.click_input(coords=coords)
    time.sleep(0.5)
    log_fn(f"  └ ✓ Clicked at X={click_x}, Y={first_red_y}", GREEN)

    # ── Step 5: Read error code ──────────────────────────────
    status_fn("READING CODE", AMBER)
    log_fn("  ┌ Step 5/7 · Reading error code from TDBEdit...", BLUE)
    error_code_edit = FindErrorCodeEdit(main_form)
    if error_code_edit:
        raw_text = error_code_edit.texts()[0].strip()
        if raw_text:
            code = raw_text
            log_fn(f"  └ ✓ Error code: '{code}'", GREEN)
        else:
            log_fn("  └ ⚠ TDBEdit found but EMPTY", AMBER)
    else:
        log_fn("  └ ✗ TDBEdit not found", RED_ERR)

    # ── Step 6: Click Add ────────────────────────────────────
    status_fn("OPENING FORM", AMBER)
    log_fn("  ┌ Step 6/7 · Clicking Add button...", BLUE)
    try:
        add_btn = main_form.child_window(title="Add", class_name="TBitBtn")
        if not add_btn.exists():
            log_fn("  └ ⚠ Add button not found — skipping", AMBER)
            raise RuntimeError("Add button unavailable")

        codes = read_codes()
        check_availability(codes)
        add_btn.click()
        log_fn("  │ ✓ Add clicked · waiting for Repair Window...", GREEN)

        repair_win = WaitForRepairWindow(timeout=5)
        log_fn("  └ ✓ Repair Window opened", GREEN)

        # ── Step 7: Fill Repair Window ───────────────────────
        log_fn("  ┌ Step 7/7 · Filling Repair Window...", BLUE)

        # 7a Phenomenon
        log_fn(f"  │ [7a] Phenomenon = '{phenomenon_value}'", BLUE)
        ok = SelectPhenomenon(repair_win, phenomenon_value)
        if ok:
            log_fn("  │  └ ✓ Phenomenon set", GREEN)
        else:
            log_fn("  │  └ ⚠ Phenomenon may not be set", AMBER)

        rapp  = Application(backend="win32").connect(handle=repair_win.handle)
        rform = rapp.window(handle=repair_win.handle)

        # 7b Failure Code
        log_fn(f"  │ [7b] Failure Code = '{failure_code}'", BLUE)
        edit = FocusFailureCode(rform)
        if edit:
            time.sleep(0.2)
            edit.type_keys("^a{BACKSPACE}")
            edit.type_keys(failure_code)
            edit.type_keys("{ENTER}")
            log_fn("  │  └ ✓ Failure Code set", GREEN)
        else:
            log_fn("  │  └ ✗ Failure Code field not found", RED_ERR)

        # 7c Location Code
        loc_edit = FocusLocationCode(rform)
        if not loc_edit:
            raise RuntimeError("Location Code field not found")
        with choose_location(codes, preview=test_mode, workbook=WORKBOOK) as (location_code, uses):
            try:
                loc_edit.set_edit_text(location_code)
                log_fn("  │  └ ✓ Location Code set", GREEN)
            except Exception as e:
                log_fn(f"  │  └ ⚠ set_edit_text failed: {e} · trying clipboard", AMBER)
                import pyperclip
                pyperclip.copy(location_code)
                loc_edit.click_input()
                time.sleep(0.1)
                loc_edit.type_keys("^a^v")
                log_fn("  │  └ ✓ Location Code set via clipboard", GREEN)
            if loc_edit.window_text().strip() != location_code:
                raise RuntimeError("Location Code verification failed")
        usage = "preview" if test_mode else f"use {uses}/2"
        log_fn(f"  Location: {location_code} ({usage})", GREEN)

        # 7d Duty
        log_fn("  │ [7d] Filling Duty fields...", BLUE)
        FillDutyCombos(rform, duty_code, reason_code, handling, duty_department, log_fn)

        status_fn("CANCELLING TEST" if test_mode else "SUBMITTING", AMBER)
        complete_repair(rform, main_form, log_fn, test_mode=test_mode)


    except Exception as e:
        print(f"[ERROR] {e}")
        log_fn(f"  └ ✗ Add/Repair error: {e}", RED_ERR)
        raise

    return code, found_red_row

# ============================================================
#  MAIN PROCESS
# ============================================================
def RunRepairProcess(sn, log_fn, status_fn, *, test_mode):
    '''
    Main process to run the repair workflow.
    
    '''
    try:
        cfg = read_config()
        phenomenon_value = cfg["PHENOMENON_VALUE"]
        failure_code     = cfg["FAILURE_CODE"]
        duty_code        = cfg["DUTY_CODE"]
        reason_code      = cfg["REASON_CODE"]
        handling         = cfg["HANDLING"]
        duty_department  = cfg["DUTY_DEPARTMENT"]

        log_fn(f"· Config loaded:", BLUE)
        log_fn(f"  Phenomenon : {phenomenon_value}", TEXT_SEC)
        log_fn(f"  Failure    : {failure_code}", TEXT_SEC)
        log_fn(f"  Duty Code  : {duty_code}", TEXT_SEC)
        log_fn(f"  Reason     : {reason_code}", TEXT_SEC)
        log_fn(f"  Handling   : {handling}", TEXT_SEC)
        log_fn(f"  Department : {duty_department}", TEXT_SEC)

        log_fn("━" * 42, AMBER)
        log_fn(f"  Serial Number : {sn}", TEXT_PRI)
        log_fn("━" * 42, AMBER)

        # ── หา Repair-Rev window ─────────────────────────────
        status_fn("CONNECTING", AMBER)
        log_fn("· Connecting to Repair-Rev window...", BLUE)
        repair_windows = Desktop(backend="win32").windows(
            title_re=r"^Repair-Rev",
            top_level_only=True,
            visible_only=True,
        )
        if not repair_windows:
            raise RuntimeError("Repair-Rev window not found")

        foreground_handle = ctypes.windll.user32.GetForegroundWindow()
        window = next(
            (w for w in repair_windows if w.handle == foreground_handle),
            repair_windows[0]
        )
        log_fn("✓ Connected to Repair-Rev", GREEN)

        app        = Application(backend="win32").connect(handle=window.handle)
        input_form = app.window(handle=window.handle)
        input_form.set_focus()

        # ── กรอก SN ──────────────────────────────────────────
        log_fn("· Filling serial number...", BLUE)
        sn_input = input_form.child_window(class_name="TEdit", found_index=0)
        sn_input.set_edit_text(sn)
        log_fn("✓ Serial number filled", GREEN)

        # ── Click Repair ─────────────────────────────────────
        log_fn("· Clicking Repair button...", BLUE)
        input_form.child_window(
            title="Repair", class_name="TBitBtn", found_index=0
        ).click()
        log_fn("✓ Repair clicked", GREEN)

        # ── รอ TfrmMain ──────────────────────────────────────
        status_fn("LOADING", AMBER)
        log_fn("· Waiting for main form...", BLUE)
        main_window = WaitForMainForm(timeout=10)
        repair_app  = Application(backend="win32").connect(handle=main_window.handle)
        repair_form = repair_app.window(handle=main_window.handle)
        repair_form.set_focus()
        time.sleep(1)
        log_fn("✓ Main form ready", GREEN)

        # ── Detect + Fill ─────────────────────────────────────
        status_fn("DETECTING", AMBER)
        log_fn("· Starting detection & repair flow...", BLUE)
        code, red_row_exists = GetFirstRedErrorCode(
            repair_form, phenomenon_value,
            failure_code,
            duty_code, reason_code, handling, duty_department,
            log_fn, status_fn, test_mode=test_mode
        )

        # ── Result ───────────────────────────────────────────
        log_fn("━" * 42, AMBER)
        if not red_row_exists:
            outcome, color = "NO DEFECT FOUND", GREEN
            code = "None"
        elif test_mode:
            outcome, color = "TEST COMPLETE", BLUE
        else:
            status_fn("CHECKING RESULT", AMBER)
            outcome, color = repair_outcome(repair_form, input_form)
        log_fn(f"{sn}  /  {outcome}", color)
        status_fn(outcome, color)
        code = code or "Unreadable"
        return code

    except Exception as e:
        log_fn(f"✗ EXCEPTION : {e}", RED_ERR)
        status_fn("FAILED", RED_ERR)
        return False


# ============================================================
#  GUI
# ============================================================
def append_activity(message, path=BASE / "Active.log"):
    """Append a complete UTF-8 event without truncating other stations' logs."""
    timestamp = datetime.now().astimezone().isoformat(timespec="milliseconds")
    station = win32api.GetComputerName()
    user = win32api.GetUserName()
    text = " ".join(str(message).splitlines())
    record = f"{timestamp} [{station}] [{user}] {text}\r\n".encode("utf-8")
    handle = win32file.CreateFile(
        str(path), FILE_APPEND_DATA,
        win32con.FILE_SHARE_READ | win32con.FILE_SHARE_WRITE,
        None, win32con.OPEN_ALWAYS, win32con.FILE_ATTRIBUTE_NORMAL, None)
    try:
        _, written = win32file.WriteFile(handle, record)
        if written != len(record):
            raise OSError("Incomplete Active.log entry")
    finally:
        handle.Close()


class RepairGUI:
    '''
    A simple GUI for the repair automation process. 
    It allows the user to input a serial number, run the detection process, 
    and see logs and status updates in real time. 
    
    '''
    def __init__(self, root):
        self.root = root
        self.root.title("Repair Automation")
        self.root.configure(bg=BG_PAGE)
        self.root.minsize(630, 650)
        self.root.geometry("680x760")

        self._build_fonts()
        self._build_ui()
        self._log("Application started", TEXT_SEC)
        self._set_ready()
        self.sn_entry.focus_set()

    def _build_fonts(self):
        def face(size, family="Segoe UI"):
            return tkfont.Font(family=family, size=-size)

        self.f_title = face(21, "Segoe UI Semibold")
        self.f_label = face(14)
        self.f_entry = face(21, "Consolas")
        self.f_status = face(28, "Segoe UI Semibold")
        self.f_log = face(13, "Consolas")
        self.f_btn = face(14, "Segoe UI Semibold")
        self.f_badge = face(12, "Segoe UI Semibold")
        self.f_value = face(17, "Consolas")

    def _build_ui(self):
        def row(parent, top=0, inset=0):
            frame = tk.Frame(parent, bg=parent["bg"])
            frame.pack(fill="x", padx=inset, pady=(top, 0))
            return frame

        def label(parent, text, font, color=TEXT_PRI):
            return tk.Label(parent, text=text, font=font, bg=parent["bg"],
                            fg=color, bd=0, padx=0, pady=0, anchor="w")

        def action(parent, text, command):
            return tk.Button(parent, text=text, command=command, font=self.f_btn,
                             bg=parent["bg"], fg=TEXT_SEC, activebackground=BORDER,
                             activeforeground=TEXT_PRI, cursor="hand2", relief="flat",
                             bd=0, padx=8, pady=4, disabledforeground=TEXT_MONO)

        header = row(self.root, 18, 24)
        mark = tk.Canvas(header, width=34, height=34, bg=BG_PAGE, highlightthickness=0)
        mark.pack(side="left", padx=(0, 12))
        mark.create_oval(2, 2, 32, 32, outline=BLUE, width=2)
        mark.create_line(10, 17, 15, 22, 25, 11, fill=BLUE, width=3, capstyle="round")
        label(header, "Repair Automation", self.f_title).pack(side="left")
        self.clock_lbl = label(header, "", self.f_log, TEXT_SEC)
        self.clock_lbl.pack(side="right")
        self._tick_clock()

        self.status_card = row(self.root, 18, 24)
        self.status_card.config(bg=STATUS_BG[BLUE])
        self.accent = tk.Frame(self.status_card, width=4, bg=BLUE)
        self.accent.pack(side="left", fill="y")
        self.status_inner = tk.Frame(self.status_card, bg=STATUS_BG[BLUE])
        self.status_inner.pack(fill="x", padx=20, pady=15)
        self.status_lbl = label(self.status_inner, "Ready", self.f_status, BLUE_HOVER)
        self.status_lbl.pack(anchor="w")
        self.hint = label(self.status_inner, "Scan a serial number to begin.", self.f_label)
        self.hint.pack(anchor="w", pady=(3, 0))

        details = row(self.root, 2, 24)
        details.config(bg=BG_PANEL)
        details.columnconfigure((0, 1), weight=1, uniform="fields")

        def detail(column, title):
            group = tk.Frame(details, bg=BG_PANEL)
            group.grid(row=0, column=column, sticky="ew", padx=20, pady=12)
            label(group, title, self.f_badge, TEXT_SEC).pack(anchor="w")
            value = label(group, "?", self.f_value)
            value.pack(fill="x", pady=(4, 0))
            return value

        self.last_sn = detail(0, "SCANNED SERIAL")
        self.result_lbl = detail(1, "DETECTED DEFECT")

        modes = row(self.root, 20, 24)
        self.test_mode = tk.BooleanVar(value=True)
        self.mode_buttons = []
        for value in (True, False):
            button = tk.Radiobutton(
                modes, variable=self.test_mode, value=value, indicatoron=False,
                font=self.f_btn, command=self._style_mode, cursor="hand2",
                relief="flat", offrelief="flat", bd=0, pady=9, width=1,
                activebackground=BORDER, activeforeground=TEXT_PRI)
            button.pack(side="left", expand=True, fill="x",
                        padx=(0, 3) if value else (3, 0))
            self.mode_buttons.append(button)

        caption = row(self.root, 16, 24)
        label(caption, "Serial number", self.f_btn).pack(side="left")
        label(caption, "Press Enter to run", self.f_label, TEXT_SEC).pack(side="right")
        scan = row(self.root, 7, 24)
        self.run_btn = tk.Button(scan, font=self.f_btn, width=14,
                                 bg=BLUE, fg=BG_PANEL, activebackground=BLUE_HOVER,
                                 activeforeground=BG_PANEL, relief="flat", bd=0,
                                 command=lambda: self._on_scan(None), cursor="hand2")
        self.run_btn.pack(side="right", fill="y", padx=(10, 0))
        field = tk.Frame(scan, bg=BG_INPUT, highlightthickness=1, highlightbackground=BLUE)
        field.pack(fill="x")
        self.sn_var = tk.StringVar()
        self.sn_entry = tk.Entry(field, textvariable=self.sn_var, font=self.f_entry,
                                 bg=BG_INPUT, fg=TEXT_PRI, disabledbackground=BG_INPUT,
                                 disabledforeground=TEXT_SEC, insertbackground=BLUE,
                                 relief="flat", bd=0)
        self.sn_entry.pack(fill="x", padx=12, pady=11)
        self.sn_entry.bind("<Return>", self._on_scan)
        self._style_mode()

        tools = row(self.root, 6, 16)
        self.reset_btn = action(tools, "Reset screen", self._reset)
        self.reset_btn.pack(side="left")
        self.locations_btn = action(tools, "Reset location usage", self._reset_locations)
        self.locations_btn.pack(side="right")
        tk.Frame(self.root, bg=BORDER, height=1).pack(fill="x", padx=24, pady=(14, 0))
        lh = row(self.root, 8, 24)
        label(lh, "Activity log", self.f_btn).pack(side="left")
        action(lh, "Clear view", self._clear_log).pack(side="right")

        lf = tk.Frame(self.root, bg=BG_PANEL,
                      highlightbackground=BORDER, highlightthickness=1)
        lf.pack(fill="both", expand=True, padx=24, pady=(6, 20))
        self.log_text = tk.Text(
            lf, font=self.f_log, bg=BG_PANEL, fg=TEXT_MONO,
            insertbackground=BLUE, relief="flat", bd=0,
            state="disabled", wrap="word", padx=14, pady=10, spacing3=3, width=1, height=3)
        self.log_text.pack(side="left", fill="both", expand=True)
        scroll = tk.Scrollbar(
            lf, command=self.log_text.yview,
            bg=BG_PANEL, troughcolor=BG_PANEL,
            activebackground=BORDER, relief="flat", bd=0)
        scroll.pack(side="right", fill="y")
        self.log_text.config(yscrollcommand=scroll.set)

        # tags
        self.log_text.tag_config("green",  foreground=STATUS_TEXT[GREEN])
        self.log_text.tag_config("red",    foreground=STATUS_TEXT[RED_ERR])
        self.log_text.tag_config("amber",  foreground=STATUS_TEXT[AMBER])
        self.log_text.tag_config("blue",   foreground=STATUS_TEXT[BLUE])
        self.log_text.tag_config("dim",    foreground=TEXT_SEC)
        self.log_text.tag_config("white",  foreground=TEXT_PRI)
        self.log_text.tag_config("normal", foreground=TEXT_MONO)

    def _style_mode(self):
        testing = self.test_mode.get()
        for button, value, name, color in zip(
                self.mode_buttons, (True, False),
                ("Test   /   Cancel without saving", "Real   /   Submit repair"),
                (BLUE, AMBER)):
            selected = testing == value
            button.config(text=("?   " if selected else "?   ") + name,
                          bg=BG_PANEL, selectcolor=STATUS_BG[color],
                          highlightthickness=1, highlightbackground=color if selected else BORDER,
                          fg=STATUS_TEXT[color] if selected else TEXT_SEC, disabledforeground=TEXT_SEC)
        self.run_btn.config(text="Run test" if testing else "Run repair")
        self.sn_entry.focus_set()

    def _tick_clock(self):
        self.clock_lbl.config(text=datetime.now().strftime("%Y-%m-%d  %H:%M:%S"))
        self.root.after(1000, self._tick_clock)

    def _set_ready(self):
        self.running = False
        self.sn_entry.config(state="normal")
        self.run_btn.config(state="normal", bg=BLUE)
        self.reset_btn.config(state="normal")
        self.locations_btn.config(state="normal")
        for button in self.mode_buttons:
            button.config(state="normal")

    def _set_busy(self):
        self.running = True
        self.sn_entry.config(state="disabled")
        self.run_btn.config(state="disabled", bg=BORDER, disabledforeground=TEXT_PRI)
        self.reset_btn.config(state="disabled")
        self.locations_btn.config(state="disabled")
        for button in self.mode_buttons:
            button.config(state="disabled")

    def _log(self, message, color=None):
        warning = None
        try:
            append_activity(message)
        except (OSError, win32api.error) as exc:
            warning = f"Active.log write failed: {exc}"

        def _write():
            ts  = datetime.now().strftime("%H:%M:%S")
            tag = {
                GREEN:    "green",
                RED_ERR:  "red",
                AMBER:    "amber",
                BLUE:     "blue",
                TEXT_PRI: "white",
            }.get(color, "normal")
            self.log_text.config(state="normal")
            self.log_text.insert("end", f"[{ts}] ", "dim")
            self.log_text.insert("end", f"{message}\n", tag)
            if warning:
                self.log_text.insert("end", warning + "\n", "red")
            self.log_text.see("end")
            self.log_text.config(state="disabled")
        self.root.after(0, _write)

    def _clear_log(self):
        self.log_text.config(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.config(state="disabled")

    def _set_status(self, text, color=GREEN):
        hints = {
            "READY": "Scan a serial number to begin.",
            "REPAIR SUBMITTED": "Back at serial entry. Ready for the next scan.",
            "CHECK REPAIR-REV": "Finish clicked. Verify the record before scanning again.",
            "NO DEFECT FOUND": "No red row detected. No repair submitted.",
            "FAILED": "Check the log and Repair-Rev before retrying.",
            "TEST COMPLETE": "Cancelled as planned. No repair submitted or location used.",
        }
        def update():
            accent = color if text in hints else BLUE
            tint = STATUS_BG.get(accent, BG_PANEL)
            self.status_card.config(bg=tint)
            self.status_inner.config(bg=tint)
            self.status_lbl.config(text=text.capitalize().replace("repair-rev", "Repair-Rev"), fg=STATUS_TEXT[accent], bg=tint)
            self.accent.config(bg=accent)
            self.hint.config(bg=tint)
            self.hint.config(text=hints.get(text, "Working in Repair-Rev. Please wait."))
        self.root.after(0, update)

    def _set_result(self, text, color=TEXT_SEC):
        self.root.after(0, lambda: self.result_lbl.config(text=text, fg=color))

    def _on_scan(self, event):
        if self.running:
            return
        sn = self.sn_var.get().strip()
        if not sn:
            self._log("No serial number entered", RED_ERR)
            return

        test_mode = self.test_mode.get()
        self.last_sn.config(text=sn)
        self._set_busy()
        self._log("TEST - Cancel" if test_mode else "REAL - OK + Finish", AMBER)
        self._set_status("RUNNING...", AMBER)
        self._set_result("—", TEXT_SEC)

        def worker():
            code = RunRepairProcess(
                sn=sn,
                log_fn=self._log,
                status_fn=self._set_status,
                test_mode=test_mode,
            )
            self._set_result(code or "-", TEXT_PRI)
            self.root.after(0, self._after_process)

        threading.Thread(target=worker, daemon=True).start()

    def _after_process(self):
        self.sn_var.set("")
        self._set_ready()
        self.sn_entry.focus_set()


    def _reset_locations(self):
        if self.running:
            return
        title = "Reset location usage"
        self._log("Location reset requested", AMBER)
        try:
            if not reset_password.PASSWORD_FILE.is_file():
                self._log("Location reset denied - no password configured", RED_ERR)
                messagebox.showwarning(title, "Reset is locked. Ask your supervisor to set up "
                                       "the reset password.", parent=self.root)
                return
            password = simpledialog.askstring(title, "Enter the reset password:",
                                              show="*", parent=self.root)
            if password is None:
                self._log("Location reset cancelled", TEXT_SEC)
                return
            if not reset_password.verify(password):
                self._log("Location reset denied - incorrect password", RED_ERR)
                messagebox.showerror(title, "Incorrect password. No usage changed.", parent=self.root)
                return
            if not messagebox.askyesno(
                    title, "Set every location to 0 (Unused) for everyone using this workbook?",
                    default=messagebox.NO, parent=self.root):
                self._log("Location reset cancelled at confirmation", TEXT_SEC)
                return
            codes = read_codes()
            reset_locations(workbook=WORKBOOK)
        except Exception as exc:
            self._log(f"Location reset failed: {exc}", RED_ERR)
            return
        self._reset()
        self._log(f"Location reset complete - {len(codes)} codes set to 0 (Unused)", GREEN)

    def _reset(self):
        if self.running:
            return
        self.sn_var.set("")
        self._clear_log()
        self.last_sn.config(text="-")
        self._set_status("READY", BLUE)
        self._set_result("—", TEXT_SEC)
        self.sn_entry.focus_set()
        self._log("Screen reset", TEXT_SEC)


# ============================================================
#  ENTRY POINT
# ============================================================
if __name__ == "__main__":
    root = tk.Tk()
    if "--setup-reset-password" in sys.argv:
        root.withdraw()
        title = "Set location reset password"
        try:
            if reset_password.PASSWORD_FILE.exists():
                raise FileExistsError
            password = simpledialog.askstring(title, "New password (at least 8 characters):",
                                              show="*", parent=root)
            if password is not None:
                confirmation = simpledialog.askstring(title, "Confirm new password:",
                                                      show="*", parent=root)
                if confirmation is not None:
                    reset_password.configure(password, confirmation)
                    messagebox.showinfo(title, "Password saved. Location counts unchanged.", parent=root)
        except FileExistsError:
            messagebox.showwarning(title, "A reset password is already configured.", parent=root)
        except (ValueError, OSError) as exc:
            messagebox.showerror(title, str(exc), parent=root)
        finally:
            root.destroy()
    else:
        app = RepairGUI(root)
        root.mainloop()
