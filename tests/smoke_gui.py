"""Lance la vraie application, clique sur « Convertir » et vérifie le résultat.
Prend la souris pendant une seconde : prévu pour GitHub Actions.

    python tests/smoke_gui.py <dossier de sortie> <commande...>
    python tests/smoke_gui.py sortie dist/PDF-vers-Word.exe
    python tests/smoke_gui.py sortie .venv/Scripts/python.exe main.py
"""
import ctypes
import subprocess
import sys
import time
from pathlib import Path

import docx
import psutil
import win32api
import win32con
import win32gui
import win32process
import win32ui
from PIL import Image

from make_samples import make_all

TITLE = "PDF vers Word"
EXPECTED = "exemple complet été.docx"


def wait_for(check, seconds, what):
    end = time.time() + seconds
    while time.time() < end:
        value = check()
        if value:
            return value
        time.sleep(0.3)
    raise SystemExit(f"Délai dépassé : {what}")


def find_window(pid):
    pids = {pid, *(c.pid for c in psutil.Process(pid).children(recursive=True))}
    found = []

    def visit(hwnd, _):
        if (win32gui.IsWindowVisible(hwnd) and win32gui.GetWindowText(hwnd) == TITLE
                and win32process.GetWindowThreadProcessId(hwnd)[1] in pids):
            found.append(hwnd)
    win32gui.EnumWindows(visit, None)
    return found[0] if found else None


def screenshot(hwnd, path):
    left, top, right, bottom = win32gui.GetWindowRect(hwnd)
    size = (right - left, bottom - top)
    source = win32ui.CreateDCFromHandle(win32gui.GetWindowDC(hwnd))
    target = source.CreateCompatibleDC()
    bitmap = win32ui.CreateBitmap()
    bitmap.CreateCompatibleBitmap(source, *size)
    target.SelectObject(bitmap)
    ctypes.windll.user32.PrintWindow(hwnd, target.GetSafeHdc(), 2)
    Image.frombuffer("RGB", size, bitmap.GetBitmapBits(True), "raw", "BGRX", 0, 1).save(path)


def click_convert(hwnd):
    """Les boutons Tk sont des fenêtres enfants : « Convertir » est l'avant-dernier en bas."""
    children = []
    win32gui.EnumChildWindows(
        hwnd, lambda c, _: children.append((*win32gui.GetWindowRect(c), c)), None)
    buttons = [c for c in children if 40 < c[2] - c[0] < 250 and 15 < c[3] - c[1] < 60]
    lowest = max(b[1] for b in buttons)
    left, top, right, bottom, _ = sorted(b for b in buttons if abs(b[1] - lowest) < 8)[-2]
    win32gui.SetForegroundWindow(hwnd)
    win32api.SetCursorPos(((left + right) // 2, (top + bottom) // 2))
    time.sleep(0.5)
    win32api.mouse_event(win32con.MOUSEEVENTF_LEFTDOWN, 0, 0)
    time.sleep(0.1)
    win32api.mouse_event(win32con.MOUSEEVENTF_LEFTUP, 0, 0)


def main():
    out = Path(sys.argv[1]).resolve()
    make_all(out)
    for old in out.glob("*.docx"):
        old.unlink()
    ctypes.windll.shcore.SetProcessDpiAwareness(1)
    process = subprocess.Popen([*sys.argv[2:], *map(str, sorted(out.glob("*.pdf")))])
    try:
        hwnd = wait_for(lambda: find_window(process.pid), 120, "fenêtre")
        time.sleep(2)
        screenshot(hwnd, out / "avant.png")
        click_convert(hwnd)
        wait_for((out / EXPECTED).exists, 180, "conversion")
        time.sleep(4)
        screenshot(hwnd, out / "apres.png")
        assert len(docx.Document(out / EXPECTED).tables) >= 2
        assert [p.name for p in out.glob("*.docx")] == [EXPECTED]
        win32gui.PostMessage(hwnd, win32con.WM_CLOSE, 0, 0)
        assert process.wait(30) == 0
    finally:
        if process.poll() is None:
            for child in psutil.Process(process.pid).children(recursive=True):
                child.kill()
            process.kill()
    print("OK")


if __name__ == "__main__":
    main()
