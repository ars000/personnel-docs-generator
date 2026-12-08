"""Иконки чекбоксов для Treeview: снимок TCheckbutton (Windows) и обработка изображения."""

from __future__ import annotations

import ctypes
import os
import tempfile
import tkinter as tk
from collections.abc import Callable
from tkinter import ttk

_SRCCOPY = 0x00CC0020
_PRINT_FULL = 2
_BI_RGB = 0
_CAPTURE_WARMUP_ROUNDS = 2


class _BITMAPINFOHEADER(ctypes.Structure):
    _fields_ = [
        ("biSize", ctypes.c_uint32),
        ("biWidth", ctypes.c_int32),
        ("biHeight", ctypes.c_int32),
        ("biPlanes", ctypes.c_uint16),
        ("biBitCount", ctypes.c_uint16),
        ("biCompression", ctypes.c_uint32),
        ("biSizeImage", ctypes.c_uint32),
        ("biXPelsPerMeter", ctypes.c_int32),
        ("biYPelsPerMeter", ctypes.c_int32),
        ("biClrUsed", ctypes.c_uint32),
        ("biClrImportant", ctypes.c_uint32),
    ]


def _hwnd_to_ppm(hwnd: int, width: int, height: int, path: str) -> None:
    """Снимок HWND в PPM (PhotoImage на Windows читает PPM надёжнее, чем свой BMP)."""
    gdi32 = ctypes.windll.gdi32
    user32 = ctypes.windll.user32
    hwnd_dc = user32.GetWindowDC(hwnd)
    if not hwnd_dc:
        raise OSError("GetWindowDC")
    mem_dc = gdi32.CreateCompatibleDC(hwnd_dc)
    bmp = gdi32.CreateCompatibleBitmap(hwnd_dc, width, height)
    old = gdi32.SelectObject(mem_dc, bmp)
    try:
        if not user32.PrintWindow(hwnd, mem_dc, _PRINT_FULL):
            gdi32.BitBlt(mem_dc, 0, 0, width, height, hwnd_dc, 0, 0, _SRCCOPY)
        bmi = _BITMAPINFOHEADER()
        bmi.biSize = ctypes.sizeof(_BITMAPINFOHEADER)
        bmi.biWidth = width
        bmi.biHeight = -height
        bmi.biPlanes = 1
        bmi.biBitCount = 24
        bmi.biCompression = _BI_RGB
        row = ((width * 3 + 3) // 4) * 4
        buf = ctypes.create_string_buffer(row * height)
        if not gdi32.GetDIBits(mem_dc, bmp, 0, height, buf, ctypes.byref(bmi), 0):
            raise OSError("GetDIBits")
        raw = buf.raw
        with open(path, "wb") as out:
            out.write(f"P6\n{width} {height}\n255\n".encode())
            for y in range(height):
                off = y * row
                for x in range(width):
                    i = off + x * 3
                    out.write(bytes((raw[i + 2], raw[i + 1], raw[i])))
    finally:
        gdi32.SelectObject(mem_dc, old)
        gdi32.DeleteObject(bmp)
        gdi32.DeleteDC(mem_dc)
        user32.ReleaseDC(hwnd, hwnd_dc)


def image_mostly_black(img: tk.PhotoImage, ratio: float = 0.88) -> bool:
    w, h = img.width(), img.height()
    if w < 1 or h < 1:
        return True
    limit = int(w * h * ratio)
    dark = 0
    for y in range(h):
        for x in range(w):
            r, g, b = img.get(x, y)
            if r < 24 and g < 24 and b < 24:
                dark += 1
                if dark >= limit:
                    return True
    return dark >= limit


def crop_photo(master: tk.Misc, src: tk.PhotoImage, x1: int, y1: int, w: int, h: int) -> tk.PhotoImage:
    dst = tk.PhotoImage(master=master, width=w, height=h)
    dst.tk.call(str(dst), "copy", str(src), "-from", x1, y1, x1 + w - 1, y1 + h - 1)
    return dst


def snapshot_hwnd(master: tk.Misc, hwnd: int, widget: tk.Widget) -> tk.PhotoImage:
    w = max(widget.winfo_width(), 14)
    h = max(widget.winfo_height(), 14)
    if w < 2 or h < 2:
        w, h = max(widget.winfo_reqwidth(), 14), max(widget.winfo_reqheight(), 14)
    with tempfile.NamedTemporaryFile(suffix=".ppm", delete=False) as tmp:
        ppm_path = tmp.name
    try:
        _hwnd_to_ppm(hwnd, w, h, ppm_path)
        return tk.PhotoImage(master=master, file=ppm_path)
    finally:
        try:
            os.unlink(ppm_path)
        except OSError:
            pass


def trim_check_shot(master: tk.Misc, img: tk.PhotoImage) -> tk.PhotoImage:
    """Оставляет только квадрат индикатора, без серых полей ttk вокруг."""
    w, h = img.width(), img.height()
    if image_mostly_black(img):
        return img
    corners = [img.get(0, 0), img.get(w - 1, 0), img.get(0, h - 1), img.get(w - 1, h - 1)]
    bg = max(corners, key=corners.count)

    def is_bg(r: int, g: int, b: int) -> bool:
        return max(abs(r - bg[0]), abs(g - bg[1]), abs(b - bg[2])) <= 20

    xmin, ymin, xmax, ymax = w, h, -1, -1
    for y in range(h):
        for x in range(w):
            r, g, b = img.get(x, y)
            if not is_bg(r, g, b):
                xmin = min(xmin, x)
                ymin = min(ymin, y)
                xmax = max(xmax, x)
                ymax = max(ymax, y)
    if xmax < xmin:
        return img
    return crop_photo(master, img, xmin, ymin, xmax - xmin + 1, ymax - ymin + 1)


def with_transparent_bg(master: tk.Misc, img: tk.PhotoImage) -> tk.PhotoImage:
    """Светло-серый фон снимка прозрачен — в ячейке виден только чекбокс."""
    w, h = img.width(), img.height()
    out = tk.PhotoImage(master=master, width=w, height=h)
    for y in range(h):
        for x in range(w):
            r, g, b = img.get(x, y)
            neutral = max(abs(r - g), abs(g - b), abs(r - b)) < 14
            out.put(f"#{r:02x}{g:02x}{b:02x}", (x, y))
            if neutral and min(r, g, b) > 165:
                out.transparency_set(x, y, True)
    return out


def _flush_capture_ui(host: tk.Toplevel, root: tk.Misc) -> None:
    host.update()
    root.update()


def _capture_pair(host: tk.Toplevel, root: tk.Misc, cb: ttk.Checkbutton, var: tk.BooleanVar) -> tuple[tk.PhotoImage, tk.PhotoImage]:
    """PrintWindow отдаёт чёрный кадр, пока виджет не «прогрет» переключениями."""
    for _ in range(_CAPTURE_WARMUP_ROUNDS):
        var.set(True)
        _flush_capture_ui(host, root)
        var.set(False)
        _flush_capture_ui(host, root)
    var.set(True)
    _flush_capture_ui(host, root)
    on_raw = snapshot_hwnd(root, cb.winfo_id(), cb)
    var.set(False)
    _flush_capture_ui(host, root)
    off_raw = snapshot_hwnd(root, cb.winfo_id(), cb)
    return on_raw, off_raw


def build_native_images(
    root: tk.Misc,
    make_off_fallback: Callable[[int], tk.PhotoImage],
) -> dict[str, tk.PhotoImage] | None:
    """Снимки on/off с системного TCheckbutton; при сбое — None (вызывающий рисует сам)."""
    if os.name != "nt":
        return None
    host = tk.Toplevel(root)
    host.withdraw()
    host.overrideredirect(True)
    host.geometry("+80+80")
    var = tk.BooleanVar(master=host, value=False)
    cb = ttk.Checkbutton(host, variable=var, text="")
    cb.pack()
    host.update_idletasks()
    host.deiconify()
    host.lift()
    host.attributes("-topmost", True)
    try:
        on_raw, off_raw = _capture_pair(host, root, cb, var)
    except (OSError, tk.TclError):
        return None
    finally:
        try:
            host.attributes("-topmost", False)
        except tk.TclError:
            pass
        host.destroy()
    if image_mostly_black(on_raw):
        return None
    on = with_transparent_bg(root, trim_check_shot(root, on_raw))
    if image_mostly_black(off_raw):
        size = max(on.width(), on.height())
        off = make_off_fallback(size)
    else:
        off = with_transparent_bg(root, trim_check_shot(root, off_raw))
    return {"on": on, "off": off}


def restore_app_focus(app: tk.Tk) -> None:
    """После снимка чекбоксов вернуть главное окно на передний план."""
    try:
        app.attributes("-topmost", False)
        app.lift()
        app.focus_force()
        if os.name == "nt":
            ctypes.windll.user32.SetForegroundWindow(app.winfo_id())
    except (tk.TclError, OSError, AttributeError):
        pass