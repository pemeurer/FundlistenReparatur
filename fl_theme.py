# -*- coding: utf-8 -*-
# SPDX-License-Identifier: GPL-3.0-or-later
"""Farbschemata (hell/dunkel), selbst gezeichnete Kästchen und ttk-Stile.

Die Kästchen (Häkchen, Plus/Minus, Auswahlpunkte) werden pixelgenau mit
Kantenglättung in tk.PhotoImage gezeichnet – ohne Zusatzbibliotheken. Beim
Umschalten des Farbschemas werden dieselben Bildobjekte neu bemalt, dadurch
ändern sich alle Stellen, die sie verwenden, automatisch mit.
"""
from __future__ import annotations

import base64
import ctypes
import json
import math
import os
import struct
import sys
import zlib

PALETTES = {
    "light": {
        "bg": "#f3f3f3", "card": "#ffffff", "fg": "#1f1f1f", "sub": "#5f6368", "field": "#ffffff",
        "border": "#c4c7c5", "head": "#e8eaed", "btn": "#ffffff", "btn_hover": "#e8f0fe", "btn_press": "#d2e3fc",
        "accent": "#1a73e8", "accent_hover": "#1765cc", "on_accent": "#ffffff",
        "paypal_bg": "#fbbf24", "paypal_fg": "#111827",
        "sel": "#cfe2ff", "sel_fg": "#0b1f33", "trough": "#e6e6e6", "thumb": "#c2c2c2", "thumb_hover": "#a6a6a6",
        "summary": "#fff4d6", "summary_fg": "#3b2f12", "chg": "#dcf2e3", "off": "#9aa0a6", "title": "#263238",
        "disabled": "#a8a8a8", "ok": "#188038",
        "kind_fix": "#1e7e34", "kind_feature": "#1a5fb4", "kind_decide": "#b35c00",
        "kind_optional": "#5f6368", "kind_info": "#5f6368",
        "box_border": "#5f6368", "box_fill": "#ffffff", "pm_border": "#80868b", "pm_mark": "#3c4043",
    },
    "dark": {
        "bg": "#1f2023", "card": "#2a2c30", "fg": "#e8eaed", "sub": "#a5a9b0", "field": "#232529",
        "border": "#3e4147", "head": "#303236", "btn": "#36383d", "btn_hover": "#41444a", "btn_press": "#4a4e55",
        "accent": "#6aa6ff", "accent_hover": "#8ab8ff", "on_accent": "#0d1117",
        "paypal_bg": "#f59e0b", "paypal_fg": "#111827",
        "sel": "#2d4a73", "sel_fg": "#ffffff", "trough": "#26282c", "thumb": "#4a4d53", "thumb_hover": "#5f636a",
        "summary": "#3a3220", "summary_fg": "#f1e3bf", "chg": "#1f4430", "off": "#80858d", "title": "#e8eaed",
        "disabled": "#6b6f76", "ok": "#81c995",
        "kind_fix": "#81c995", "kind_feature": "#8ab4f8", "kind_decide": "#f6c26b",
        "kind_optional": "#bdc1c6", "kind_info": "#bdc1c6",
        "box_border": "#aab0b8", "box_fill": "#1b1d20", "pm_border": "#9aa0a6", "pm_mark": "#e8eaed",
    },
}

if sys.platform == "win32":
    FAMILY = "Segoe UI"
elif sys.platform == "darwin":
    FAMILY = "Helvetica Neue"
else:
    FAMILY = "DejaVu Sans"
BASE_FONT = (FAMILY, 10)
BOLD_FONT = (FAMILY, 10, "bold")


# --------------------------------------------------------------------------- Einstellungen
def _settings_path():
    root = os.environ.get("APPDATA") or os.path.expanduser("~")
    return os.path.join(root, "Fundlisten-Reparatur", "einstellungen.json")


def load_settings():
    try:
        with open(_settings_path(), encoding="utf-8") as fh:
            data = json.load(fh)
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def save_settings(data):
    try:
        p = _settings_path()
        os.makedirs(os.path.dirname(p), exist_ok=True)
        with open(p, "w", encoding="utf-8") as fh:
            json.dump(data, fh, ensure_ascii=False, indent=1)
    except Exception:
        pass


def system_prefers_dark():
    if sys.platform == "darwin":
        try:
            import subprocess
            out = subprocess.run(["defaults", "read", "-g", "AppleInterfaceStyle"], capture_output=True, text=True)
            return "dark" in out.stdout.lower()
        except Exception:
            return False
    if sys.platform != "win32":
        return False
    try:
        import winreg
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                             r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize")
        value, _ = winreg.QueryValueEx(key, "AppsUseLightTheme")
        return value == 0
    except Exception:
        return False


def set_titlebar_dark(window, dark):
    """Titelleiste unter Windows 10/11 dunkel bzw. hell schalten."""
    if sys.platform != "win32":
        return
    try:
        window.update_idletasks()
        hwnd = ctypes.windll.user32.GetParent(window.winfo_id())
        val = ctypes.c_int(1 if dark else 0)
        for attr in (20, 19):  # DWMWA_USE_IMMERSIVE_DARK_MODE (neu / alt)
            if ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, attr, ctypes.byref(val), ctypes.sizeof(val)) == 0:
                break
        # Titelleiste neu zeichnen lassen
        ctypes.windll.user32.SetWindowPos(hwnd, 0, 0, 0, 0, 0, 0x0001 | 0x0002 | 0x0004 | 0x0020)
    except Exception:
        pass


# --------------------------------------------------------------------------- Zeichnen
def _rgb(c):
    return int(c[1:3], 16), int(c[3:5], 16), int(c[5:7], 16)


def _mix(a, b, t):
    t = 0.0 if t < 0 else 1.0 if t > 1 else t
    return tuple(a[i] + (b[i] - a[i]) * t for i in range(3))


def _hex(c):
    return "#%02x%02x%02x" % tuple(int(round(max(0, min(255, x)))) for x in c)


def _clamp(x):
    return 0.0 if x < 0 else 1.0 if x > 1 else x


def _seg(px, py, ax, ay, bx, by):
    dx, dy = bx - ax, by - ay
    L = dx * dx + dy * dy
    t = 0.0 if L == 0 else max(0.0, min(1.0, ((px - ax) * dx + (py - ay) * dy) / L))
    return math.hypot(px - (ax + t * dx), py - (ay + t * dy))


def _rrect(px, py, x0, y0, x1, y1, r):
    """Vorzeichenbehafteter Abstand zu einem abgerundeten Rechteck (negativ = innen)."""
    cx, cy = (x0 + x1) / 2, (y0 + y1) / 2
    hx, hy = (x1 - x0) / 2 - r, (y1 - y0) / 2 - r
    qx, qy = abs(px - cx) - hx, abs(py - cy) - hy
    return math.hypot(max(qx, 0), max(qy, 0)) + min(max(qx, qy), 0) - r


def _png(w, h, rows):
    """Minimales PNG (RGBA, 8 Bit) aus Zeilen-Bytes – ohne Zusatzbibliotheken."""
    raw = b"".join(b"\x00" + bytes(r) for r in rows)

    def chunk(kind, data):
        return (struct.pack(">I", len(data)) + kind + data
                + struct.pack(">I", zlib.crc32(kind + data) & 0xFFFFFFFF))

    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 6, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(raw, 9)) + chunk(b"IEND", b""))


def _paint(img, w, h, pixel, bg=None):
    """pixel(x, y) -> (rgb, deckung 0..1). Die Deckung wird als echter Alphakanal
    gespeichert, damit die Kanten auf jedem Hintergrund (auch ausgewählte Zeilen)
    sauber aussehen."""
    rows = []
    for y in range(h):
        row = bytearray()
        for x in range(w):
            col, cov = pixel(x + 0.5, y + 0.5)
            a = 0 if cov <= 0.02 else int(round(_clamp(cov) * 255))
            row += bytes((int(round(col[0])), int(round(col[1])), int(round(col[2])), a))
        rows.append(row)
    img.blank()
    img.configure(data=base64.b64encode(_png(w, h, rows)).decode("ascii"), format="png")


def paint_checkbox(img, s, state, pal, bg_key="field"):
    """state: 'on' | 'off' | 'mix' | 'info'."""
    _paint(img, s, s, _checkbox_pixel(s, state, pal, bg_key), _rgb(pal[bg_key]))


def paint_combo(img, pm_kind, chk_state, pal, pm_w, pm_s, chk_s, bg_key="field"):
    """Plus/Minus-Kästchen und Häkchen-Kästchen nebeneinander in einem Bild."""
    h = chk_s
    exp = _expander_pixel(pm_w, h, pm_s, pm_kind, pal, bg_key)
    chk = _checkbox_pixel(chk_s, chk_state, pal, bg_key)

    def pixel(x, y):
        return exp(x, y) if x < pm_w else chk(x - pm_w, y)

    _paint(img, pm_w + chk_s, h, pixel, _rgb(pal[bg_key]))


def _checkbox_pixel(s, state, pal, bg_key):
    bg = _rgb(pal[bg_key])
    acc, mark = _rgb(pal["accent"]), _rgb(pal["on_accent"])
    border, fill = _rgb(pal["box_border"]), _rgb(pal["box_fill"])
    r = max(2.0, s * 0.2)
    bw = max(1.6, s * 0.11)
    lw = max(2.4, s * 0.15)
    p1, p2, p3 = (0.24 * s, 0.53 * s), (0.42 * s, 0.71 * s), (0.77 * s, 0.31 * s)
    info_c = _rgb(pal["sub"])

    def pixel(x, y):
        if state == "info":
            d = math.hypot(x - s / 2, y - s / 2) - (s / 2 - 0.6)
            cov = _clamp(0.5 - d)
            dot = math.hypot(x - s / 2, y - 0.3 * s) - 0.1 * s
            bar = _seg(x, y, s / 2, 0.47 * s, s / 2, 0.74 * s) - 0.075 * s
            inner = _clamp(0.5 - min(dot, bar))
            return _mix(info_c, _rgb(pal[bg_key]), inner), cov
        d = _rrect(x, y, 0.5, 0.5, s - 0.5, s - 0.5, r)
        cov = _clamp(0.5 - d)
        if state == "off":
            return _mix(border, fill, _clamp(-d - bw + 0.5)), cov
        col = acc
        if state == "on":
            dm = min(_seg(x, y, *p1, *p2), _seg(x, y, *p2, *p3))
        else:
            dm = _seg(x, y, 0.26 * s, s / 2, 0.74 * s, s / 2)
        return _mix(col, mark, _clamp(lw / 2 + 0.5 - dm)), cov

    return pixel


def paint_radio(img, s, on, pal, bg_key="card"):
    bg = _rgb(pal[bg_key])
    border, fill, acc = _rgb(pal["box_border"]), _rgb(pal["box_fill"]), _rgb(pal["accent"])
    bw = max(1.6, s * 0.11)

    def pixel(x, y):
        d = math.hypot(x - s / 2, y - s / 2) - (s / 2 - 0.6)
        cov = _clamp(0.5 - d)
        ring = acc if on else border
        col = _mix(ring, fill, _clamp(-d - bw + 0.5))
        if on:
            dot = math.hypot(x - s / 2, y - s / 2) - s * 0.24
            col = _mix(col, acc, _clamp(0.5 - dot))
        return col, cov

    _paint(img, s, s, pixel, bg)


def paint_expander(img, w, h, s, kind, pal, bg_key="field"):
    """Plus-/Minus-Kästchen (Breite w inkl. Abstand, Kästchen s×s links)."""
    _paint(img, w, h, _expander_pixel(w, h, s, kind, pal, bg_key), _rgb(pal[bg_key]))


def _expander_pixel(w, h, s, kind, pal, bg_key):
    bg = _rgb(pal[bg_key])
    border, fill, mark = _rgb(pal["pm_border"]), _rgb(pal["box_fill"]), _rgb(pal["pm_mark"])
    x0, y0 = 1.0, float((h - s) // 2)  # ganzzahlig: Ränder und Striche pixelscharf
    lw = max(1.5, s * 0.13)

    def pixel(x, y):
        if kind == "blank":
            return bg, 0.0
        d = _rrect(x, y, x0, y0, x0 + s, y0 + s, max(1.5, s * 0.15))
        cov = _clamp(0.5 - d)
        col = _mix(border, fill, _clamp(-d - 1.1 + 0.5))
        cx, cy = x0 + s / 2, y0 + s / 2
        m = _seg(x, y, x0 + s * 0.26, cy, x0 + s * 0.74, cy)
        if kind == "plus":
            m = min(m, _seg(x, y, cx, y0 + s * 0.26, cx, y0 + s * 0.74))
        return _mix(col, mark, _clamp(lw / 2 + 0.5 - m)), cov

    return pixel


# --------------------------------------------------------------------------- ttk-Stile
def apply_ttk(style, pal, rowheight):
    b = pal
    style.configure(".", background=b["bg"], foreground=b["fg"], fieldbackground=b["field"],
                    bordercolor=b["border"], lightcolor=b["bg"], darkcolor=b["bg"], troughcolor=b["trough"],
                    focuscolor=b["accent"], selectbackground=b["sel"], selectforeground=b["sel_fg"],
                    insertcolor=b["fg"], font=BASE_FONT)
    # clam-Zustandsfarben ebenfalls ersetzen (Markierung ohne Fokus)
    style.map(".", foreground=[("disabled", b["disabled"])],
              selectbackground=[("!focus", b["sel"])], selectforeground=[("!focus", b["sel_fg"])])
    style.configure("TFrame", background=b["bg"])
    style.configure("TLabel", background=b["bg"], foreground=b["fg"])
    style.configure("Sub.TLabel", background=b["bg"], foreground=b["sub"])
    style.configure("Card.TFrame", background=b["card"])
    style.configure("Card.TLabel", background=b["card"], foreground=b["fg"])
    style.configure("CardTitle.TLabel", background=b["card"], foreground=b["fg"], font=(FAMILY, 12, "bold"))
    style.configure("CardSub.TLabel", background=b["card"], foreground=b["sub"])

    def button(name, bg, fg, hover, press, font=BASE_FONT, padding=(10, 4), border=None):
        bc = border or b["border"]
        style.configure(name, background=bg, foreground=fg, bordercolor=bc, lightcolor=bg, darkcolor=bg,
                        focuscolor=fg, relief="flat", font=font, padding=padding, anchor="center")
        style.map(name,
                  background=[("disabled", b["bg"]), ("pressed", press), ("active", hover)],
                  lightcolor=[("disabled", b["bg"]), ("pressed", press), ("active", hover)],
                  darkcolor=[("disabled", b["bg"]), ("pressed", press), ("active", hover)],
                  foreground=[("disabled", b["disabled"])],
                  bordercolor=[("disabled", b["border"]), ("focus", b["accent"])])

    button("TButton", b["btn"], b["fg"], b["btn_hover"], b["btn_press"])
    button("Big.TButton", b["btn"], b["fg"], b["btn_hover"], b["btn_press"], font=BOLD_FONT, padding=(12, 6))
    button("Accent.TButton", b["accent"], b["on_accent"], b["accent_hover"], b["accent_hover"], font=BOLD_FONT,
           padding=(12, 6), border=b["accent"])

    style.configure("TEntry", fieldbackground=b["field"], foreground=b["fg"], bordercolor=b["border"],
                    lightcolor=b["field"], darkcolor=b["field"], insertcolor=b["fg"], padding=(4, 3))
    style.map("TEntry", bordercolor=[("focus", b["accent"])], lightcolor=[("focus", b["accent"])])

    for name in ("Treeview", "Row.Treeview"):
        style.configure(name, background=b["field"], fieldbackground=b["field"], foreground=b["fg"],
                        bordercolor=b["border"], lightcolor=b["field"], darkcolor=b["field"],
                        rowheight=rowheight, font=BASE_FONT)
        style.map(name, background=[("selected", b["sel"])], foreground=[("selected", b["sel_fg"])],
                  bordercolor=[("focus", b["accent"])])
    style.configure("Treeview.Heading", background=b["head"], foreground=b["fg"], bordercolor=b["border"],
                    lightcolor=b["head"], darkcolor=b["head"], relief="flat", font=BOLD_FONT, padding=(6, 4))
    style.map("Treeview.Heading", background=[("active", b["btn_hover"])],
              lightcolor=[("active", b["btn_hover"])], darkcolor=[("active", b["btn_hover"])])

    for name in ("Vertical.TScrollbar", "Horizontal.TScrollbar"):
        style.configure(name, background=b["thumb"], troughcolor=b["trough"], bordercolor=b["trough"],
                        lightcolor=b["thumb"], darkcolor=b["thumb"], arrowcolor=b["sub"], gripcount=0,
                        arrowsize=14)
        style.map(name, background=[("pressed", b["thumb_hover"]), ("active", b["thumb_hover"])],
                  lightcolor=[("active", b["thumb_hover"])], darkcolor=[("active", b["thumb_hover"])])
    style.configure("TPanedwindow", background=b["bg"])
    style.configure("Sash", sashthickness=8, gripcount=0, background=b["bg"], lightcolor=b["bg"],
                    darkcolor=b["bg"], bordercolor=b["bg"])
    style.configure("Horizontal.TProgressbar", background=b["accent"], troughcolor=b["trough"],
                    bordercolor=b["trough"], lightcolor=b["accent"], darkcolor=b["accent"])
