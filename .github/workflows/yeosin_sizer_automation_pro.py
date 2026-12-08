"""
YEOSIN Sizer Automation Pro v1.1 (2026) - batch jersey/garment personalisation for Photoshop.
Runs on Windows 7 SP1 / 8 / 8.1 / 10 / 11 (build with Python 3.8 for Windows 7, 3.9+ for newer systems).
Requires: Adobe Photoshop and:  pip install pywin32 pillow tkinterdnd2
          (tkinterdnd2 is optional - it only enables drag & drop)
Run:      python yeosin_sizer_automation_pro.py

What is new in v1.1
  * New dashboard look: sidebar with Dashboard / Setup / Sizes / Roster / Run, a header with the Photoshop
    status, user badge, date and "Quick actions" (Ctrl+K command palette).
  * Dashboard page: batch overview ring, size-wise table, readiness checks, setup at a glance,
    batch details tiles, players-per-size and size-chart bar graphs - all live while a batch runs.
  * Every icon is drawn by the app itself (no emoji / font glyphs), so it looks the same on
    Windows 7, 8, 10 and 11 - no more empty boxes on older systems.
  * Faster rendering - "Turbo": the roster is processed size by size and each size is resized and
    colour-converted ONCE; every player then only gets a copy of that ready document, the text filled in
    and a save. Photoshop no longer resizes / converts the whole PSD for every single player.
    Save options are created once per batch, and every Photoshop call retries while Photoshop is busy
    (slow PCs no longer fail with "call was rejected by callee").
  * Low-spec mode (auto-detected on 2-core / <4 GB PCs, toggle under Appearance): flat graphics,
    fewer redraws. Pages are built on demand, so the window opens faster on every PC.
  * Fixes: "Total players" tile showed 0 while players were loaded, help/date icons showed as empty
    boxes, mouse wheel changed combobox values while scrolling the page.
"""
import os, sys, re, csv, json, math, time, queue, threading, subprocess, traceback, tkinter as tk
from collections import Counter
from tkinter import ttk, filedialog, messagebox, font as tkfont

if os.name == "nt":  # crisp text on scaled displays - must run before the first Tk() is created
    try:
        import ctypes
        try: ctypes.windll.shcore.SetProcessDpiAwareness(1)        # Windows 8.1 / 10 / 11
        except Exception: ctypes.windll.user32.SetProcessDPIAware()  # Windows Vista / 7 / 8
    except Exception:
        pass
try:
    import winsound
except ImportError:
    winsound = None
try:
    from tkinterdnd2 import TkinterDnD, DND_FILES
except Exception:
    TkinterDnD = DND_FILES = None

# pywin32 and Pillow are imported lazily (in the background) so the window opens immediately
pythoncom = wc = Image = ImageTk = None
_lazy_lock = threading.Lock()


def load_com():
    global pythoncom, wc
    with _lazy_lock:
        if wc is None:
            try:
                import pythoncom as _pc
                import win32com.client as _wc
                pythoncom, wc = _pc, _wc
            except Exception:
                return False
    return True


def load_pil():
    global Image, ImageTk
    with _lazy_lock:
        if Image is None:
            try:
                from PIL import Image as _im, ImageTk as _it
                _im.MAX_IMAGE_PIXELS = None  # big print-size exports are fine
                Image, ImageTk = _im, _it
            except Exception:
                return False
    return True


def detect_low_spec():
    """True on PCs with 2 or fewer CPU cores or less than ~4 GB of RAM."""
    try:
        if (os.cpu_count() or 1) <= 2: return True
    except Exception:
        pass
    if os.name == "nt":
        try:
            import ctypes

            class _MS(ctypes.Structure):
                _fields_ = [("dwLength", ctypes.c_ulong), ("dwMemoryLoad", ctypes.c_ulong),
                            ("ullTotalPhys", ctypes.c_ulonglong), ("ullAvailPhys", ctypes.c_ulonglong),
                            ("ullTotalPageFile", ctypes.c_ulonglong), ("ullAvailPageFile", ctypes.c_ulonglong),
                            ("ullTotalVirtual", ctypes.c_ulonglong), ("ullAvailVirtual", ctypes.c_ulonglong),
                            ("ullAvailExtendedVirtual", ctypes.c_ulonglong)]
            m = _MS(); m.dwLength = ctypes.sizeof(_MS)
            if ctypes.windll.kernel32.GlobalMemoryStatusEx(ctypes.byref(m)) and m.ullTotalPhys < 4.5 * 1024 ** 3:
                return True
        except Exception:
            pass
    return False

# ------------------------------------------------------------------ data
APP_NAME = "YEOSIN Sizer Automation Pro"
APP_SHORT_VER = "v1.1"
APP_VERSION = "v1.1 • 2026"
APP_TITLE = f"{APP_NAME} {APP_VERSION}"
UI_REV = 2  # bump to apply a new default look once to existing settings
# accent -> (gradient start, gradient end)
ACCENTS = {"Electric Blue": ("#3b82f6", "#8b5cf6"), "Neon Pink": ("#ff2fd1", "#7c4dff"),
           "Emerald Green": ("#10b981", "#06b6d4"), "Ocean Blue": ("#0ea5e9", "#3b82f6"),
           "Royal Purple": ("#a855f7", "#ec4899"), "Sunset Orange": ("#f97316", "#ef4444"),
           "Crimson Red": ("#ef4444", "#f97316"), "Cyber Pink": ("#ff4081", "#7c4dff"),
           "Teal Slate": ("#14b8a6", "#6366f1")}
DEFAULT_THEME = "Electric Blue"
CONFIG = os.path.join(os.path.expanduser("~"), ".yeosin_sizer_theme.json")
OLD_CONFIG = os.path.join(os.path.expanduser("~"), ".qow_sizing_theme.json")  # settings saved under the old name
SIZES = ["XSMALL", "SMALL", "MEDIUM", "LARGE", "XLARGE", "XXLARGE", "3XLARGE", "4XLARGE", "5XLARGE", "6XLARGE", "Custom"]
BASE = [(38, 27), (40, 28), (42, 29), (44, 30), (46, 31), (48, 32), (50, 33), (52, 33), (54, 33), (56, 33), (52, 23)]
SHORT = {"XSMALL": "XS", "SMALL": "S", "MEDIUM": "M", "LARGE": "L", "XLARGE": "XL", "XXLARGE": "2XL",
         "3XLARGE": "3XL", "4XLARGE": "4XL", "5XLARGE": "5XL", "6XLARGE": "6XL", "Custom": "Custom"}
GARMENT_SCALE = {"T-Shirt": 1.0, "Jersey": 1.03, "Hoodie": 1.12, "Shorts": 0.55,
                 "Short Sleeve": 0.45, "Longsleeves": 1.25}  # sample presets only
NAME_KEYS = {"player name", "name", "pname"}
NUM_KEYS = {"player number", "number", "no", "#"}
# old abbreviations still match a PSD / CSV / roster that was set up before the size chart was renamed
SIZE_ALIASES = {"XSMALL": ("xs", "x-small", "extra small"), "SMALL": ("s",), "MEDIUM": ("m",), "LARGE": ("l",),
                "XLARGE": ("xl", "x-large", "extra large"), "XXLARGE": ("xxl", "2xl", "2x", "xx-large"),
                "3XLARGE": ("3xl", "3x", "xxxlarge", "xxx-large"), "4XLARGE": ("4xl", "4x"),
                "5XLARGE": ("5xl", "5x"), "6XLARGE": ("6xl", "6x")}
SIZE_ALIAS_MAP = {alias: canon for canon, aliases in SIZE_ALIASES.items() for alias in aliases}
SIZE_KEYS = {"size label", "size"} | {s.lower() for s in SIZES} | set(SIZE_ALIAS_MAP)
CASE_FIX = {"UPPERCASE": str.upper, "lowercase": str.lower, "Title Case": str.title}
FONT = "Segoe UI"  # falls back to Tahoma / Arial on systems without it
Z = 1.0  # UI scale factor, set from the screen DPI once the window exists
LOW = False  # low-spec mode: flat graphics, fewer redraws
CRASH_LOG = os.path.join(os.path.expanduser("~"), ".yeosin_sizer_error.log")
SAVED = ("tpl", "out", "garment", "fmt", "mode", "dpi", "naming", "case", "size")  # remembered between runs
PAGES = (("dashboard", "home", "Dashboard"), ("setup", "gear", "Setup"), ("sizes", "grid", "Sizes"),
         ("roster", "list", "Roster"), ("run", "play", "Run"))
PAGE_KEYS = [p[0] for p in PAGES]
PAGE_HEAD = {"dashboard": ("Sizing", "Dashboard", "Overview of your batch, setup and sizes"),
             "setup": ("Project", "Setup", "Template, export settings and file naming"),
             "sizes": ("Size", "Chart", "Garment presets and size dimensions"),
             "roster": ("Team", "Roster", "Players, numbers and sizes"),
             "run": ("Batch", "Run", "Start, monitor and review the batch")}


def px(n):
    return max(1, int(round(n * Z)))


def short(s):
    return SHORT.get(s, s if len(s) <= 7 else s[:6] + "…")


def fmt_dur(sec):
    sec = max(0, int(round(sec)))
    if sec < 60: return f"{sec}s"
    m, s = divmod(sec, 60)
    if m < 60: return f"{m}m {s:02d}s"
    h, m = divmod(m, 60)
    return f"{h}h {m:02d}m"


def today():
    t = time.localtime()
    return f"{t.tm_mday} {time.strftime('%B %Y', t)}"


def clip(text, n):
    text = str(text)
    return text if len(text) <= n else "…" + text[-(n - 1):]

# ------------------------------------------------------------------ palette
P = {}


def _rgb(h):
    h = h.lstrip("#")
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def blend(a, b, t):
    return "#%02x%02x%02x" % tuple(round(x + (y - x) * t) for x, y in zip(_rgb(a), _rgb(b)))


def lum(h):
    r, g, b = _rgb(h)
    return (0.299 * r + 0.587 * g + 0.114 * b) / 255


def on(color):
    return "#000000" if lum(color) > 0.6 else "#ffffff"


def set_palette(mode, accent_name):
    acc, acc2 = ACCENTS[accent_name]
    if mode == "light":
        p = dict(bg="#f3f5fa", side="#ffffff", card="#ffffff", field="#edf1f8", border="#dbe1ec", fg="#121829",
                 muted="#5f6b85", ok="#059669", warn="#b45309", err="#dc2626", info="#2563eb", hov="#000000", hovt=0.07,
                 acc_text=blend(acc, "#000000", 0.25))
        p["edge"] = blend(acc, p["card"], 0.7)
    else:  # deep navy, like the reference
        p = dict(bg="#0a0f1e", side="#0c1227", card="#0e1630", field="#16203d", border="#1d2949", fg="#e9edf8",
                 muted="#8b97b9", ok="#34d399", warn="#fbbf24", err="#f87171", info="#60a5fa", hov="#ffffff", hovt=0.10,
                 acc_text=blend(acc, "#ffffff", 0.18))
        p["edge"] = blend(acc, p["card"], 0.55)
    p["acc"], p["acc2"], p["acc_fg"], p["mode"] = acc, acc2, on(acc), mode
    p["grad_fg"] = "#ffffff" if lum(blend(acc, acc2, 0.5)) < 0.66 else "#0b1020"
    p["acc_dim"] = blend(acc, p["card"], 0.82)
    p["grid"] = blend(p["border"], p["card"], 0.3)
    P.clear(); P.update(p)


def series_colors(n):
    stops = (P["acc"], P["acc2"], "#22d3ee")
    out = []
    for i in range(n):
        t = i / max(1, n - 1)
        out.append(blend(stops[0], stops[1], t * 2) if t < 0.5 else blend(stops[1], stops[2], (t - 0.5) * 2))
    return out


def kind_colors(kind, parent_bg):  # -> fill, text, outline
    if kind == "primary": return P["acc"], P["acc_fg"], P["acc"]
    if kind == "danger": return P["err"], on(P["err"]), P["err"]
    if kind == "info": return P["info"], on(P["info"]), P["info"]
    if kind == "success": return P["ok"], on(P["ok"]), P["ok"]
    if kind == "ghost": return parent_bg, P["fg"], parent_bg
    if kind == "outline": return P["card"], P["fg"], P["border"]
    return P["field"], P["fg"], P["border"]


def rr(c, x1, y1, x2, y2, r, **kw):
    r = max(0, min(r, (x2 - x1) / 2, (y2 - y1) / 2))
    pts = [x1 + r, y1, x2 - r, y1, x2, y1, x2, y1 + r, x2, y2 - r, x2, y2, x2 - r, y2, x1 + r, y2, x1, y2, x1, y2 - r, x1, y1 + r, x1, y1]
    return c.create_polygon(pts, smooth=True, **kw)


def grad_round(c, x1, y1, x2, y2, r, c1, c2):
    """Rounded rectangle with a left-to-right gradient. Low-spec mode draws it flat (one item)."""
    if LOW:
        return rr(c, x1, y1, x2, y2, r, fill=blend(c1, c2, 0.35), outline="")
    r = max(0.0, min(r, (x2 - x1) / 2, (y2 - y1) / 2))
    w = max(1, int(x2 - x1))
    step = 2 if w > 360 else 1
    for i in range(0, w, step):
        x = x1 + i + 0.5
        d = (x1 + r) - x if x < x1 + r else (x - (x2 - r) if x > x2 - r else 0)
        dy = r - math.sqrt(max(0.0, r * r - d * d)) if d > 0 else 0
        c.create_line(x1 + i, y1 + dy, x1 + i, y2 - dy, fill=blend(c1, c2, i / w), width=step)


def icon(c, kind, cx, cy, s, col):
    """Tiny vector icons drawn on a canvas - identical on every Windows version (no font glyphs needed)."""
    lw = max(1.0, 1.7 * Z)
    L = dict(fill=col, width=lw, capstyle="round", joinstyle="round")
    if kind == "home":
        c.create_line(cx - s, cy - 0.05 * s, cx, cy - s, cx + s, cy - 0.05 * s, **L)
        c.create_line(cx - 0.7 * s, cy - 0.3 * s, cx - 0.7 * s, cy + 0.85 * s, cx + 0.7 * s, cy + 0.85 * s, cx + 0.7 * s, cy - 0.3 * s, **L)
    elif kind == "gear":
        r = 0.42 * s
        c.create_oval(cx - r, cy - r, cx + r, cy + r, outline=col, width=lw)
        for a in range(0, 360, 45):
            co, si = math.cos(math.radians(a)), math.sin(math.radians(a))
            c.create_line(cx + 0.64 * s * co, cy + 0.64 * s * si, cx + 0.95 * s * co, cy + 0.95 * s * si, fill=col, width=lw * 1.3, capstyle="round")
    elif kind == "grid":
        q = 0.36 * s
        for dx in (-0.5, 0.5):
            for dy in (-0.5, 0.5):
                x, y = cx + dx * 1.05 * s, cy + dy * 1.05 * s
                c.create_rectangle(x - q, y - q, x + q, y + q, outline=col, width=lw)
    elif kind in ("list", "menu"):
        for y in (-0.6, 0, 0.6):
            c.create_line(cx - 0.85 * s, cy + y * s, cx + 0.85 * s, cy + y * s, **L)
    elif kind == "play":
        c.create_polygon(cx - 0.55 * s, cy - 0.8 * s, cx + 0.8 * s, cy, cx - 0.55 * s, cy + 0.8 * s, fill=col, outline=col, width=lw, joinstyle="round")
    elif kind == "half":
        r = 0.85 * s
        c.create_oval(cx - r, cy - r, cx + r, cy + r, outline=col, width=lw)
        c.create_arc(cx - r, cy - r, cx + r, cy + r, start=90, extent=180, style="pieslice", fill=col, outline=col)
    elif kind == "help":
        c.create_text(cx, cy, text="?", fill=col, font=(FONT, -max(8, int(s * 1.7)), "bold"))
    elif kind == "cal":
        c.create_rectangle(cx - 0.85 * s, cy - 0.65 * s, cx + 0.85 * s, cy + 0.85 * s, outline=col, width=lw)
        c.create_line(cx - 0.85 * s, cy - 0.2 * s, cx + 0.85 * s, cy - 0.2 * s, fill=col, width=lw)
        for x in (-0.4, 0.4): c.create_line(cx + x * s, cy - 0.95 * s, cx + x * s, cy - 0.45 * s, **L)
    elif kind == "table":
        c.create_rectangle(cx - 0.85 * s, cy - 0.75 * s, cx + 0.85 * s, cy + 0.75 * s, outline=col, width=lw)
        for y in (-0.25, 0.25): c.create_line(cx - 0.85 * s, cy + y * s, cx + 0.85 * s, cy + y * s, fill=col, width=lw)
        c.create_line(cx - 0.2 * s, cy - 0.25 * s, cx - 0.2 * s, cy + 0.75 * s, fill=col, width=lw)
    elif kind == "pie":
        r = 0.85 * s
        c.create_oval(cx - r, cy - r, cx + r, cy + r, outline=col, width=lw)
        c.create_arc(cx - r, cy - r, cx + r, cy + r, start=90, extent=-100, style="pieslice", fill=col, outline=col)
    elif kind == "check":
        c.create_line(cx - 0.7 * s, cy, cx - 0.2 * s, cy + 0.55 * s, cx + 0.8 * s, cy - 0.6 * s, fill=col, width=lw * 1.2, capstyle="round", joinstyle="round")
    elif kind == "down":
        c.create_line(cx - 0.6 * s, cy - 0.3 * s, cx, cy + 0.35 * s, cx + 0.6 * s, cy - 0.3 * s, **L)
    elif kind == "bolt":
        c.create_polygon(cx + 0.2 * s, cy - s, cx - 0.6 * s, cy + 0.15 * s, cx, cy + 0.15 * s, cx - 0.2 * s, cy + s,
                         cx + 0.6 * s, cy - 0.15 * s, cx, cy - 0.15 * s, fill=col, outline=col)
    elif kind == "folder":
        c.create_line(cx - 0.9 * s, cy + 0.7 * s, cx - 0.9 * s, cy - 0.7 * s, cx - 0.2 * s, cy - 0.7 * s, cx, cy - 0.45 * s,
                      cx + 0.9 * s, cy - 0.45 * s, cx + 0.9 * s, cy + 0.7 * s, cx - 0.9 * s, cy + 0.7 * s, **L)
    elif kind == "chart":
        for i, hgt in enumerate((0.6, 1.2, 0.9)):
            x = cx + (i - 1) * 0.6 * s
            c.create_rectangle(x - 0.2 * s, cy + 0.8 * s - hgt * s, x + 0.2 * s, cy + 0.8 * s, fill=col, outline=col)


class RBtn(tk.Canvas):
    """Flat rounded button with optional vector icon, gradient style, hover, pressed, focus and disabled states."""

    def __init__(self, parent, text="", command=None, kind="secondary", w=None, h=32, size=9, icon=None, align="center"):
        self.fnt = tkfont.Font(family=FONT, size=size, weight="bold")
        self.text, self.command, self.kind, self.icon, self.align = text, command, kind, icon, align
        self.enabled, self.hover, self.down = True, False, False
        self._last = None
        self._ih = px(h * 0.22) if icon else 0  # icon half-size
        if w: width = px(w)
        elif not text: width = px(h)
        else: width = self.fnt.measure(text) + px(30) + (self._ih * 2 + px(8) if icon else 0)
        super().__init__(parent, width=width, height=px(h), bg=parent.cget("bg"), highlightthickness=0, bd=0,
                         cursor="hand2" if command else "arrow", takefocus=1 if command else 0)
        for ev, fn in (("<Enter>", self._enter), ("<Leave>", self._leave), ("<ButtonPress-1>", self._press),
                       ("<ButtonRelease-1>", self._release), ("<Configure>", lambda e: self._draw()),
                       ("<FocusIn>", lambda e: self._draw()), ("<FocusOut>", lambda e: self._draw()),
                       ("<Return>", self._key), ("<space>", self._key)):
            self.bind(ev, fn)
        self._draw()

    def _draw(self):
        w, h = self.winfo_width(), self.winfo_height()
        if w < 4: w, h = int(self["width"]), int(self["height"])
        try: focused = self.enabled and self.command is not None and self.focus_get() is self
        except Exception: focused = False
        key = (w, h, self.enabled, self.down, self.hover, focused, self.kind, self.text, P.get("acc"), P.get("mode"), LOW)
        if key == self._last: return  # nothing changed -> skip the redraw
        self._last = key
        self.delete("all")
        pbg = self.cget("bg")
        active = self.enabled and self.command is not None
        if self.kind == "gradient" and self.enabled:
            c1, c2 = P["acc"], P["acc2"]
            if self.down: c1, c2 = blend(c1, "#000000", 0.15), blend(c2, "#000000", 0.15)
            elif self.hover and active: c1, c2 = blend(c1, "#ffffff", 0.12), blend(c2, "#ffffff", 0.12)
            grad_round(self, 0, 0, w, h, px(9), c1, c2)
            fg = P["grad_fg"]
            if focused: rr(self, 1, 1, w - 1, h - 1, px(9), fill="", outline=P["fg"], width=1)
        else:
            bg, fg, bd = kind_colors("secondary" if self.kind == "gradient" else self.kind, pbg)
            if not self.enabled: bg, fg, bd = P["field"], P["muted"], P["border"]
            elif self.down: bg = blend(bg, "#000000", 0.18)
            elif self.hover and active: bg = blend(bg if self.kind != "ghost" else P["field"], P["hov"], P["hovt"])
            rr(self, 1, 1, w - 1, h - 1, px(9), fill=bg, outline=P["acc_text"] if focused else bd, width=2 if focused else 1)
        tw = self.fnt.measure(self.text) if self.text else 0
        iw = self._ih * 2
        gap = px(8) if (self.icon and self.text) else 0
        x0 = px(16) if self.align == "left" else (w - (iw + gap + tw)) / 2
        if self.icon:
            icon(self, self.icon, x0 + self._ih, h / 2, self._ih, fg if self.kind in ("gradient", "primary", "danger", "info", "success") else (P["muted"] if not self.enabled else P["acc_text"] if self.kind == "outline" and self.text else fg))
        if self.text:
            self.create_text(x0 + iw + gap, h / 2, text=self.text, fill=fg, font=self.fnt, anchor="w")

    def _enter(self, e): self.hover = True; self._draw()
    def _leave(self, e): self.hover = self.down = False; self._draw()

    def _press(self, e):
        if self.enabled and self.command: self.down = True; self.focus_set(); self._draw()

    def _release(self, e):
        was, self.down = self.down, False
        self._draw()
        if was and self.enabled and 0 <= e.x <= self.winfo_width() and 0 <= e.y <= self.winfo_height() and self.command:
            self.command()

    def _key(self, e):
        if self.enabled and self.command: self.command()

    def set_enabled(self, flag):
        self.enabled = flag; self.configure(cursor="hand2" if flag and self.command else "arrow"); self._draw()

    def set_kind(self, kind):
        self.kind = kind; self._draw()

    def set_text(self, text):
        self.text = text; self._draw()


class NavItem(tk.Canvas):
    """Sidebar menu entry: gradient pill when active, soft highlight on hover."""

    def __init__(self, parent, app, key, ic, title):
        super().__init__(parent, height=px(48), bg=P["side"], highlightthickness=0, bd=0, cursor="hand2")
        self.app, self.key, self.ic, self.title, self.hover, self._k = app, key, ic, title, False, None
        self.bind("<Configure>", lambda e: self.draw())
        self.bind("<Enter>", lambda e: self._hov(True)); self.bind("<Leave>", lambda e: self._hov(False))
        self.bind("<Button-1>", lambda e: app.show_page(key))

    def _hov(self, flag):
        self.hover = flag; self.draw()

    def draw(self):
        w, h = self.winfo_width(), self.winfo_height()
        if w < 10: return
        active, col = self.app.page == self.key, self.app.collapsed
        k = (w, h, active, self.hover, col, P["acc"], P["mode"], LOW)
        if k == self._k: return
        self._k = k
        self.delete("all")
        x1, x2, y1, y2 = px(10), w - px(10), px(3), h - px(3)
        if active:
            grad_round(self, x1, y1, x2, y2, px(10), P["acc"], P["acc2"]); ic_col = tx_col = P["grad_fg"]
        else:
            if self.hover: rr(self, x1, y1, x2, y2, px(10), fill=P["field"], outline="")
            ic_col, tx_col = (P["acc_text"] if self.hover else P["muted"]), P["fg"]
        ix = w / 2 if col else x1 + px(22)
        icon(self, self.ic, ix, h / 2, px(8), ic_col)
        if not col:
            self.create_text(x1 + px(46), h / 2, text=self.title, anchor="w", fill=tx_col,
                             font=(FONT, 11, "bold" if active else "normal"))


class Ring(tk.Canvas):
    """Donut chart: coloured segments over a track, big label in the middle."""

    def __init__(self, parent, size=120, thick=14, font_size=16):
        super().__init__(parent, width=px(size), height=px(size), bg=parent.cget("bg"), highlightthickness=0, bd=0)
        self.s, self.t, self.fs, self._k = px(size), px(thick), font_size, None

    def set(self, segs, total, text):
        k = (tuple(segs), total, text, P["acc"], P["mode"])
        if k == self._k: return
        self._k = k
        self.delete("all")
        s, t = self.s, self.t
        p = t / 2 + px(2)
        self.create_oval(p, p, s - p, s - p, outline=P["field"], width=t)
        start = 90.0
        for val, color in segs:
            if val <= 0 or total <= 0: continue
            ext = 360.0 * val / total
            self.create_arc(p, p, s - p, s - p, start=start, extent=-min(359.9, ext), style="arc", outline=color, width=t)
            start -= ext
        self.create_text(s / 2, s / 2, text=text, fill=P["fg"], font=(FONT, self.fs, "bold"))


class BarChart(tk.Canvas):
    """Simple vertical bar chart with a light grid, value labels and two-line x labels."""

    def __init__(self, parent, height=220):
        super().__init__(parent, height=px(height), bg=parent.cget("bg"), highlightthickness=0, bd=0)
        self.items, self.integer, self._k, self._job = [], True, None, None
        self.bind("<Configure>", lambda e: self._soon())

    def set(self, items, integer=True):
        self.items, self.integer = list(items), integer; self._soon()

    def _soon(self):
        if self._job is None: self._job = self.after_idle(self._draw)

    @staticmethod
    def _nice(vmax, integer):
        if vmax <= 0: return 1.0, 1
        if integer and vmax <= 4: return float(int(math.ceil(vmax))), int(math.ceil(vmax))
        raw = vmax / 4.0
        mag = 10 ** math.floor(math.log10(raw))
        step = next(m * mag for m in (1, 2, 2.5, 5, 10) if m * mag >= raw)
        if integer: step = max(1, math.ceil(step))
        return step * 4.0, 4

    def _draw(self):
        self._job = None
        try: w, h = self.winfo_width(), self.winfo_height()
        except tk.TclError: return
        if w < 40 or h < 40: return
        k = (w, h, tuple(self.items), self.integer, P["acc"], P["mode"])
        if k == self._k: return
        self._k = k
        self.delete("all")
        if not self.items:
            self.create_text(w / 2, h / 2, text="No data yet", fill=P["muted"], font=(FONT, 9)); return
        vmax, ticks = self._nice(max(v for _, v, _, _ in self.items), self.integer)
        left, right, top, bottom = px(30), px(6), px(16), px(40)
        ch, cw = h - top - bottom, w - left - right
        for i in range(ticks + 1):
            v = vmax * i / ticks
            y = top + ch - ch * v / vmax
            self.create_line(left, y, w - right, y, fill=P["grid"])
            self.create_text(left - px(6), y, text=f"{v:g}" if not self.integer else str(int(round(v))), anchor="e", fill=P["muted"], font=(FONT, 8))
        n = len(self.items)
        slot = cw / n
        bw = max(px(4), min(px(26), slot * 0.55))
        lab_font = (FONT, 8 if slot > px(34) else 7, "bold")
        for i, (lab, val, sub, color) in enumerate(self.items):
            x = left + slot * (i + 0.5)
            base = top + ch
            if val > 0:
                y = base - max(px(2), ch * val / vmax)
                rr(self, x - bw / 2, y, x + bw / 2, base, min(px(5), bw / 2), fill=color, outline="")
                self.create_text(x, y - px(8), text=(str(int(val)) if self.integer else f"{val:g}"), fill=P["fg"], font=(FONT, 8, "bold"))
            self.create_text(x, base + px(12), text=lab, fill=P["fg"], font=lab_font)
            if sub: self.create_text(x, base + px(27), text=sub, fill=P["muted"], font=(FONT, 7 if slot < px(34) else 8))


class GradTile(tk.Canvas):
    """Highlighted metric tile (the gradient 'Total players' card)."""

    def __init__(self, parent, h=84):
        super().__init__(parent, height=px(h), bg=parent.cget("bg"), highlightthickness=0, bd=0)
        self.val, self.cap, self._k = "0", "", None
        self.bind("<Configure>", lambda e: self._draw())

    def set(self, val, cap):
        self.val, self.cap = val, cap; self._draw()

    def _draw(self):
        w, h = self.winfo_width(), self.winfo_height()
        if w < 10: return
        k = (w, h, self.val, self.cap, P["acc"], P["mode"], LOW)
        if k == self._k: return
        self._k = k
        self.delete("all")
        grad_round(self, 0, 0, w, h, px(12), P["acc"], P["acc2"])
        self.create_text(px(20), h * 0.40, text=self.val, anchor="w", fill=P["grad_fg"], font=(FONT, 18, "bold"))
        self.create_text(px(20), h * 0.72, text=self.cap, anchor="w", fill=P["grad_fg"], font=(FONT, 9))


class ScrollFrame(tk.Frame):
    """Vertically scrolling page: put widgets into .body."""

    def __init__(self, parent, bg):
        super().__init__(parent, bg=bg)
        self.canvas = tk.Canvas(self, bg=bg, highlightthickness=0, bd=0)
        self.vsb = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.body = tk.Frame(self.canvas, bg=bg)
        self._win = self.canvas.create_window(0, 0, window=self.body, anchor="nw")
        self.canvas.configure(yscrollcommand=self.vsb.set)
        self.rowconfigure(0, weight=1); self.columnconfigure(0, weight=1)
        self.canvas.grid(row=0, column=0, sticky="nsew"); self.vsb.grid(row=0, column=1, sticky="ns")
        self.body.bind("<Configure>", lambda e: self.canvas.configure(scrollregion=(0, 0, e.width, e.height)))
        self.canvas.bind("<Configure>", lambda e: self.canvas.itemconfigure(self._win, width=e.width))

    def scroll(self, units):
        if self.canvas.yview() != (0.0, 1.0): self.canvas.yview_scroll(units, "units")


def walk(container):
    for l in container.ArtLayers:
        yield l
    for s in container.LayerSets:
        yield from walk(s)


def com_retry(fn, *a, tries=80, delay=0.4):
    """Photoshop answers "busy" (0x8001010A / 0x80010001) while it is loading or showing a dialog - more often on
    slow PCs. Wait and retry (up to ~30 s) instead of failing."""
    for i in range(tries):
        try: return fn(*a)
        except Exception as e:
            code = e.args[0] if getattr(e, "args", None) else None
            if code in (-2147417846, -2147418111) and i < tries - 1: time.sleep(delay); continue
            raise


def scan_layers(container, path=()):
    """[(path, index, lower-case name)] for every art layer. `path` = LayerSet indexes from the document,
    so the same layer can be found again in a duplicate of the document without walking it again."""
    out = []
    arts = container.ArtLayers
    for i in range(1, arts.Count + 1):
        out.append((path, i, arts.Item(i).Name.lower().strip()))
    sets = container.LayerSets
    for j in range(1, sets.Count + 1):
        out += scan_layers(sets.Item(j), path + (j,))
    return out


def classify(scan):
    t = {"name": [], "no": [], "size": [], "logo": []}
    for path, i, n in scan:
        if "logo" in n: t["logo"].append((path, i))
        elif n in NAME_KEYS: t["name"].append((path, i))
        elif n in NUM_KEYS: t["no"].append((path, i))
        elif n in SIZE_KEYS: t["size"].append((path, i))
    return t


def layer_at(doc, path, i):
    c = doc
    for j in path: c = c.LayerSets.Item(j)
    return c.ArtLayers.Item(i)


def make_filename(naming, garment, name, no, size):
    f = naming.replace("[Garment]", garment).replace("[Name]", name).replace("[No]", no).replace("[Size]", size)
    return re.sub(r'[\\/:*?"<>|]+', "", f).strip() or "export"


# ------------------------------------------------------------------ app
class App(tk.Tk):

    def __init__(self):
        super().__init__()
        self.withdraw()  # hidden until the UI is fully built -> no flicker
        global Z, FONT, LOW
        try: Z = min(3.0, max(1.0, self.winfo_fpixels("1i") / 96.0))
        except Exception: Z = 1.0
        try:
            fams = set(tkfont.families(self))
            if FONT not in fams: FONT = next((f for f in ("Tahoma", "Arial", "Helvetica") if f in fams), "TkDefaultFont")
        except Exception:
            pass
        self.q = queue.Queue()  # worker threads -> UI thread
        threading.Thread(target=load_com, daemon=True).start()  # pywin32 loads while the UI is being built
        self.dnd_ok = False
        if TkinterDnD:
            try: TkinterDnD._require(self); self.dnd_ok = True
            except Exception: pass
        cfg = self._load_cfg()
        LOW = cfg["low_spec"] if isinstance(cfg.get("low_spec"), bool) else detect_low_spec()
        self.theme = cfg.get("theme") if cfg.get("theme") in ACCENTS else DEFAULT_THEME
        self.mode = cfg.get("mode") if cfg.get("mode") in ("dark", "light") else "dark"
        self.page = cfg.get("page") if cfg.get("page") in PAGE_KEYS else "dashboard"
        if cfg.get("ui_rev", 0) < UI_REV:  # first start of the new look: show it as designed
            self.theme, self.mode, self.page = DEFAULT_THEME, "dark", "dashboard"
        self.collapsed = bool(cfg.get("collapsed", False))
        set_palette(self.mode, self.theme)
        self.custom_sizes = [n.strip() for n in cfg.get("custom_sizes", [])
                             if isinstance(n, str) and n.strip()] if isinstance(cfg.get("custom_sizes"), list) else []
        self.psd_check = cfg.get("psd_check") if isinstance(cfg.get("psd_check"), dict) else None
        try:
            import getpass
            user = (os.environ.get("USERNAME") or getpass.getuser() or "").strip()
        except Exception:
            user = ""
        self.user = (user[:1].upper() + user[1:]) if user else "there"
        self.title(APP_TITLE)
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w, h = min(px(1360), sw - 40), min(px(860), sh - 60)  # never larger than the screen (1366x768 laptops too)
        self.geometry("%dx%d+%d+%d" % (w, h, max(0, (sw - w) // 2), max(0, (sh - h) // 3)))
        self.minsize(min(px(1000), w), min(px(620), h)); self.configure(bg=P["bg"])
        self.protocol("WM_DELETE_WINDOW", self.on_close)
        self.pause_ev, self.cancel_ev = threading.Event(), threading.Event()
        self.pause_ev.set()
        self.last_export = self.worker_thread = self._img = self._img_path = None
        self._pv_busy = self._ps_busy = False
        self._rj = self._sj = self._dash_job = self._appm = self._qa = None
        self.pages, self.nav, self.chips, self._gen = {}, {}, {}, 0
        self.ps_ver = ""
        d = dict(tpl="", out="", garment="T-Shirt", fmt="JPG", mode="CMYK", dpi="150",
                 naming="[Garment]_[Name]_[No]", case="UPPERCASE", name="", no="", size="SMALL", search="")
        saved = cfg.get("settings") if isinstance(cfg.get("settings"), dict) else {}
        self.v = {k: tk.StringVar(value=str(saved.get(k, x)) if k in SAVED else x) for k, x in d.items()}
        for k, ok in (("fmt", ("JPG", "PNG", "PDF")), ("mode", ("RGB", "CMYK")), ("dpi", ("72", "150", "300")),
                      ("case", ("UPPERCASE", "lowercase", "Title Case", "As Typed"))):
            if self.v[k].get() not in ok: self.v[k].set(d[k])
        if not os.path.isfile(self.v["tpl"].get()): self.v["tpl"].set("")
        if not os.path.isdir(self.v["out"].get()): self.v["out"].set("")
        if self.v["garment"].get() not in GARMENT_SCALE: self.v["garment"].set("T-Shirt")
        if not self.v["naming"].get().strip(): self.v["naming"].set(d["naming"])
        if self.v["size"].get() not in self.all_sizes(): self.v["size"].set("SMALL")
        self.dims = {s: (tk.StringVar(), tk.StringVar()) for s in self.all_sizes()}
        self.shutdown = tk.BooleanVar()
        self.fast = tk.BooleanVar(value=bool(cfg.get("fast", True)))
        self.turbo = tk.BooleanVar(value=bool(cfg.get("turbo", True)))
        self.sort_size = tk.BooleanVar(value=bool(cfg.get("sort_size", False)))
        self.notify = tk.BooleanVar(value=bool(cfg.get("notify", True)))
        self.sound = tk.BooleanVar(value=bool(cfg.get("sound", True)))
        self.report = tk.BooleanVar(value=bool(cfg.get("report", False)))
        self._mode_var, self._theme_var = tk.StringVar(value=self.mode), tk.StringVar(value=self.theme)
        self._low_var, self._col_var = tk.BooleanVar(value=LOW), tk.BooleanVar(value=self.collapsed)
        # state that survives theme rebuilds
        self.rows, self._next_id, self.by_id = [], 1, {}
        self.log_lines, self.running, self.paused = [], False, False
        self.status_text, self.prog_val, self.prog_max = "Ready.", 0, 1
        self.met_vals = {k: "0" for k in ("Total", "Success", "Failed", "Time", "ETA", "Speed")}
        self.ps_ok, self.sort_col, self.sort_rev, self._ed = None, None, False, None
        self.add_rows([("SANTOS", "10", "SMALL"), ("REYES", "7", "MEDIUM")])
        self.apply_preset(self.v["garment"].get())
        sd = cfg.get("dims") if isinstance(cfg.get("dims"), dict) else {}
        for s in self.all_sizes():  # restore the user's own size chart (built-in sizes + any custom ones)
            try:
                wv, hv = sd[s]; float(wv); float(hv)
                self.dims[s][0].set(str(wv)); self.dims[s][1].set(str(hv))
            except Exception:
                pass
        self._style(); self._build(); self._apply_state()
        # traces are attached after the initial fill so start-up does not trigger saves / refreshes
        self.v["search"].trace_add("write", lambda *_: self._refresh_soon())
        for k in SAVED: self.v[k].trace_add("write", lambda *_: (self._save_soon(), self._dash_soon()))
        self.v["garment"].trace_add("write", lambda *_: self._sync_chips())
        for a, b in self.dims.values():
            for var in (a, b): var.trace_add("write", lambda *_: (self._save_soon(), self._dash_soon()))
        for var in (self.fast, self.turbo, self.sort_size, self.notify, self.sound, self.report):
            var.trace_add("write", lambda *_: self._save_soon())
        for i, key in enumerate(PAGE_KEYS, 1):
            self.bind_all(f"<Control-Key-{i}>", lambda e, k=key: self.show_page(k))
        self.bind_all("<Control-k>", self.quick_actions); self.bind_all("<Control-K>", self.quick_actions)
        self.bind_all("<Control-Return>", lambda e: self.start())
        self.bind_all("<F1>", lambda e: self.show_help())
        self.bind_all("<MouseWheel>", self._wheel)
        self.bind_all("<Button-4>", self._wheel); self.bind_all("<Button-5>", self._wheel)
        # a combobox must not change its value while the page is being scrolled
        self.bind_class("TCombobox", "<MouseWheel>", lambda e: (self._wheel(e), "break")[1])
        self.update_idletasks(); self.deiconify()
        self.after(10, self._pump); self.after(1200, self.check_ps)
        self.after(120, self._build_rest, self._gen)
        self.after(60000, self._tick_date)

    # ---------- styling ----------
    def _style(self):
        s = ttk.Style(self); s.theme_use("clam")
        s.configure("TCombobox", fieldbackground=P["field"], background=P["field"], foreground=P["fg"], arrowcolor=P["muted"],
                    bordercolor=P["border"], lightcolor=P["field"], darkcolor=P["field"], selectbackground=P["field"],
                    selectforeground=P["fg"], padding=4, arrowsize=px(13))
        s.map("TCombobox", fieldbackground=[("readonly", P["field"])], foreground=[("readonly", P["fg"])],
              bordercolor=[("focus", P["acc"]), ("hover", P["acc"])], background=[("active", P["field"])],
              arrowcolor=[("hover", P["acc_text"])])
        for opt, val in (("background", P["card"]), ("foreground", P["fg"]), ("selectBackground", P["acc"]),
                         ("selectForeground", P["acc_fg"]), ("font", (FONT, 10))):
            self.option_add(f"*TCombobox*Listbox.{opt}", val)
        s.configure("Q.Horizontal.TProgressbar", background=P["acc"], troughcolor=P["field"], bordercolor=P["field"],
                    lightcolor=P["acc"], darkcolor=P["acc"], thickness=px(10))
        s.configure("Q.Treeview", background=P["card"], fieldbackground=P["card"], foreground=P["fg"], bordercolor=P["card"],
                    lightcolor=P["card"], darkcolor=P["card"], rowheight=px(30), font=(FONT, 10), borderwidth=0)
        s.map("Q.Treeview", background=[("selected", P["acc"])], foreground=[("selected", P["acc_fg"])])
        s.configure("Q.Treeview.Heading", background=P["field"], foreground=P["muted"], relief="flat",
                    font=(FONT, 9, "bold"), padding=(8, 6), borderwidth=0)
        s.map("Q.Treeview.Heading", background=[("active", P["border"])], foreground=[("active", P["fg"])])
        s.configure("Vertical.TScrollbar", background=P["field"], troughcolor=P["bg"], bordercolor=P["bg"],
                    arrowcolor=P["muted"], lightcolor=P["field"], darkcolor=P["field"], arrowsize=px(12), gripcount=0)
        s.map("Vertical.TScrollbar", background=[("active", P["border"])])

    # ---------- widget helpers ----------
    def lbl(self, parent, text, muted=False, size=9, bold=True, fg=None, **kw):
        return tk.Label(parent, text=text, bg=kw.pop("bg", parent.cget("bg")), fg=fg or (P["muted"] if muted else P["fg"]),
                        font=(FONT, size, "bold" if bold else "normal"), **kw)

    def iconbox(self, parent, kind, size=36):
        s = px(size)
        c = tk.Canvas(parent, width=s, height=s, bg=parent.cget("bg"), highlightthickness=0, bd=0)
        rr(c, 1, 1, s - 1, s - 1, px(8), fill=blend(P["acc"], P["card"], 0.88), outline=blend(P["acc"], P["card"], 0.5))
        icon(c, kind, s / 2, s / 2, s * 0.24, P["acc_text"])
        return c

    def card(self, parent, title=None, icon_kind=None, pad=16):
        o = tk.Frame(parent, bg=P["card"], highlightthickness=1, highlightbackground=P["border"])
        tk.Frame(o, bg=P["edge"], height=1).pack(fill="x")  # thin accent line on top, like the reference
        if title and icon_kind:
            hd = tk.Frame(o, bg=P["card"]); hd.pack(fill="x", padx=px(pad), pady=(px(14), px(2)))
            self.iconbox(hd, icon_kind).pack(side="left")
            tk.Label(hd, text=title, bg=P["card"], fg=P["fg"], font=(FONT, 12, "bold")).pack(side="left", padx=px(12))
        elif title:
            tk.Label(o, text=title.upper(), bg=P["card"], fg=P["muted"], font=(FONT, 8, "bold")).pack(anchor="w", padx=px(pad), pady=(px(12), 0))
        b = tk.Frame(o, bg=P["card"]); b.pack(fill="both", expand=True, padx=px(pad), pady=(px(8), px(14)))
        return o, b

    def section(self, parent, kicker, title):
        f = tk.Frame(parent, bg=P["bg"])
        k = tk.Frame(f, bg=P["bg"]); k.pack(anchor="w")
        tk.Frame(k, bg=P["acc"], width=px(3), height=px(14)).pack(side="left", padx=(0, px(8)))
        tk.Label(k, text=kicker, bg=P["bg"], fg=P["acc_text"], font=(FONT, 9, "bold")).pack(side="left")
        tk.Label(f, text=title, bg=P["bg"], fg=P["fg"], font=(FONT, 15, "bold")).pack(anchor="w", pady=(px(4), 0))
        return f

    def btn(self, parent, text, cmd, kind="secondary", **kw):
        return RBtn(parent, text, cmd, kind, **kw)

    def entry(self, parent, var, w=18, **kw):
        return tk.Entry(parent, textvariable=var, width=w, bg=P["field"], fg=P["fg"], insertbackground=P["fg"], relief="flat",
                        highlightthickness=1, highlightbackground=P["border"], highlightcolor=P["acc"], font=(FONT, 10), **kw)

    def combo(self, parent, var, vals, w=18):
        return ttk.Combobox(parent, textvariable=var, values=vals, width=w, state="readonly", font=(FONT, 10))

    def check(self, parent, text, var):
        bg = parent.cget("bg")
        return tk.Checkbutton(parent, text=text, variable=var, bg=bg, fg=P["fg"], selectcolor=P["field"], activebackground=bg,
                              activeforeground=P["fg"], highlightthickness=0, bd=0, font=(FONT, 9), cursor="hand2")

    def badge(self, parent, text, color):
        return tk.Label(parent, text=text, fg=color, bg=blend(color, parent.cget("bg"), 0.82), font=(FONT, 9, "bold"), padx=10, pady=3)

    def legend(self, parent, text, color):
        f = tk.Frame(parent, bg=parent.cget("bg"))
        dot = tk.Canvas(f, width=px(10), height=px(10), bg=parent.cget("bg"), highlightthickness=0)
        dot.create_oval(px(2), px(2), px(8), px(8), fill=color, outline=color); dot.pack(side="left", padx=(0, px(10)))
        lb = tk.Label(f, text=text, bg=parent.cget("bg"), fg=P["fg"], font=(FONT, 9)); lb.pack(side="left")
        return f, lb

    def _lvl_bg(self, lvl):
        return {"err": blend(P["err"], P["card"], 0.80), "warn": blend(P["warn"], P["card"], 0.82),
                "ok": blend(P["ok"], P["card"], 0.82), "info": blend(P["acc"], P["card"], 0.84)}.get(lvl, blend(P["acc"], P["field"], 0.86))

    def _rows_table(self, host, headers, weights, anchors, rows):
        """Rebuilds a small striped table only when its contents changed."""
        key = (tuple(headers), tuple(rows), P["acc"], P["mode"])
        if getattr(host, "_key", None) == key: return
        host._key = key
        for w in host.winfo_children(): w.destroy()

        def line(vals, bg, fg, font, ipady, pady):
            f = tk.Frame(host, bg=bg); f.pack(fill="x", pady=pady)
            for i, (val, wt) in enumerate(zip(vals, weights)):
                f.columnconfigure(i, weight=wt, uniform="c")
                tk.Label(f, text=val, bg=bg, fg=fg, font=font, anchor=anchors[i]).grid(row=0, column=i, sticky="ew", padx=px(14), pady=ipady)
        line(headers, P["card"], P["muted"], (FONT, 8), 0, (0, px(2)))
        for vals, lvl in rows:
            line(vals, self._lvl_bg(lvl), P["fg"], (FONT, 10), px(7), (px(6), 0))

    # ---------- layout ----------
    def _build(self):
        self._gen += 1
        self.pages, self.chips = {}, {}
        self.columnconfigure(0, weight=0); self.columnconfigure(1, weight=1); self.rowconfigure(0, weight=1)
        self._build_app_menu()
        self._sidebar()
        main = tk.Frame(self, bg=P["bg"]); main.grid(row=0, column=1, sticky="nsew")
        main.columnconfigure(0, weight=1); main.rowconfigure(1, weight=1)
        self._header(main)
        self.stage = tk.Frame(main, bg=P["bg"]); self.stage.grid(row=1, column=0, sticky="nsew", padx=(px(28), px(10)), pady=(px(4), px(12)))
        self.stage.columnconfigure(0, weight=1); self.stage.rowconfigure(0, weight=1)
        self.show_page(self.page, save=False)
        if self.dnd_ok: self._dnd(self)

    def _build_rest(self, gen):
        """Build the pages that are not on screen yet, one per idle moment - the window is usable right away."""
        if gen != self._gen: return
        for key in PAGE_KEYS:
            if not self._built(key):
                self.ensure_page(key)
                self.after(40 if not LOW else 90, self._build_rest, gen)
                return

    def _built(self, key):
        pg = self.pages.get(key)
        try: return pg is not None and bool(pg.winfo_exists())
        except tk.TclError: return False

    def ensure_page(self, key):
        if self._built(key): return self.pages[key]
        pg = getattr(self, "_pg_" + key)(self.stage)
        pg.grid(row=0, column=0, sticky="nsew")
        self.pages[key] = pg
        if key != self.page: pg.lower()  # keep the visible page on top
        if self.dnd_ok: self._dnd(pg)
        st = {"roster": self._st_roster, "run": self._st_run, "dashboard": self.refresh_dash,
              "sizes": self._st_sizes, "setup": self._st_setup}.get(key)
        if st: st()
        return pg

    def _sidebar(self):
        old = getattr(self, "sb", None)
        if old is not None:
            try: old.destroy()
            except tk.TclError: pass
        col = self.collapsed
        sb = tk.Frame(self, bg=P["side"], width=px(84) if col else px(236)); sb.grid(row=0, column=0, sticky="nsew")
        sb.pack_propagate(False); self.sb = sb
        tk.Frame(sb, bg=P["border"], width=1).pack(side="right", fill="y")
        inner = tk.Frame(sb, bg=P["side"]); inner.pack(side="left", fill="both", expand=True)
        top = tk.Frame(inner, bg=P["side"]); top.pack(fill="x", padx=px(14), pady=(px(20), px(14)))
        s = px(46)
        logo = tk.Canvas(top, width=s, height=s, bg=P["side"], highlightthickness=0, cursor="hand2")
        grad_round(logo, 0, 0, s, s, px(12), P["acc"], P["acc2"])
        logo.create_text(s / 2, s / 2, text="Y", fill=P["grad_fg"], font=(FONT, 17, "bold"))
        hits = [logo]
        if col:
            logo.pack()
            self.btn(top, "", self.toggle_sidebar, "ghost", icon="menu", h=34).pack(pady=(px(10), 0))
        else:
            logo.pack(side="left")
            tc = tk.Frame(top, bg=P["side"]); tc.pack(side="left", padx=px(10))
            t1 = tk.Label(tc, text="YEOSIN", bg=P["side"], fg=P["fg"], font=(FONT, 15, "bold")); t1.pack(anchor="w")
            t2 = tk.Label(tc, text="Sizer Automation Pro", bg=P["side"], fg=P["muted"], font=(FONT, 8)); t2.pack(anchor="w")
            self.btn(top, "", self.toggle_sidebar, "ghost", icon="menu", h=34).pack(side="right")
            hits += [tc, t1, t2]
        for w in hits:  # right-click the logo for the app menu, click it for the dashboard
            w.bind("<Button-3>", lambda e: self.app_menu.tk_popup(e.x_root, e.y_root))
            w.bind("<Button-1>", lambda e: self.show_page("dashboard"))
        self.pill_lbl = None
        if not col:
            pill = tk.Frame(inner, bg=P["side"], highlightthickness=1, highlightbackground=P["border"])
            pill.pack(fill="x", padx=px(14), pady=(0, px(20)))
            d = px(12)
            dot = tk.Canvas(pill, width=d, height=d, bg=P["side"], highlightthickness=0)
            grad_round(dot, 0, 0, d, d, px(3), P["acc"], P["acc2"]); dot.pack(side="left", padx=(px(10), px(8)), pady=px(8))
            self.pill_lbl = tk.Label(pill, text=self._pill_text(), bg=P["side"], fg=P["fg"], font=(FONT, 9, "bold"))
            self.pill_lbl.pack(side="left")
            tk.Label(inner, text="MENU", bg=P["side"], fg=P["muted"], font=(FONT, 8, "bold")).pack(anchor="w", padx=px(18), pady=(0, px(6)))
        self.nav = {}
        for key, ic, title in PAGES:
            it = NavItem(inner, self, key, ic, title); it.pack(fill="x", pady=px(2)); self.nav[key] = it
        bot = tk.Frame(inner, bg=P["side"]); bot.pack(side="bottom", fill="x", padx=px(12), pady=(0, px(14)))
        if not col:
            tk.Label(bot, text="© YEOSIN Sizer Automation Pro", bg=P["side"], fg=P["muted"], font=(FONT, 8)).pack(side="bottom", anchor="w", padx=px(6), pady=(px(12), 0))
        self.btn(bot, "" if col else "Appearance", self.appearance_menu, "outline", icon="half", h=44,
                 align="center" if col else "left", size=10).pack(side="bottom", fill="x")

    def _pill_text(self):
        if self.ps_ok is True and self.ps_ver:
            return "Photoshop · v" + ".".join(self.ps_ver.split(".")[:2])
        return "Photoshop Studio · " + APP_SHORT_VER

    def _header(self, main):
        hd = tk.Frame(main, bg=P["bg"]); hd.grid(row=0, column=0, sticky="ew", padx=(px(28), px(24)), pady=(px(14), px(6)))
        hd.columnconfigure(0, weight=1)
        L = tk.Frame(hd, bg=P["bg"]); L.grid(row=0, column=0, sticky="nw")
        k = tk.Frame(L, bg=P["bg"]); k.pack(anchor="w")
        tk.Frame(k, bg=P["acc"], width=px(3), height=px(14)).pack(side="left", padx=(0, px(8)))
        tk.Label(k, text="YEOSIN Sizer Automation", bg=P["bg"], fg=P["acc_text"], font=(FONT, 9, "bold")).pack(side="left")
        tr = tk.Frame(L, bg=P["bg"]); tr.pack(anchor="w", pady=(px(4), 0))
        self.h_t1 = tk.Label(tr, bg=P["bg"], fg=P["fg"], font=(FONT, 21, "bold")); self.h_t1.pack(side="left")
        self.h_t2 = tk.Label(tr, bg=P["bg"], fg=P["acc_text"], font=(FONT, 21, "bold")); self.h_t2.pack(side="left", padx=(px(10), 0))
        self.h_sub = tk.Label(L, bg=P["bg"], fg=P["muted"], font=(FONT, 10)); self.h_sub.pack(anchor="w")
        self.h_info = tk.Label(L, bg=P["bg"], fg=P["muted"], font=(FONT, 9)); self.h_info.pack(anchor="w", pady=(px(10), 0))
        R = tk.Frame(hd, bg=P["bg"]); R.grid(row=0, column=1, sticky="ne")
        r1 = tk.Frame(R, bg=P["bg"]); r1.pack(anchor="e")
        psc = tk.Frame(r1, bg=P["bg"]); psc.pack(side="left", padx=(0, px(14)))
        self.ps_badge = tk.Label(psc, font=(FONT, 9, "bold"), padx=12, pady=5); self.ps_badge.pack(anchor="e")
        tk.Label(psc, text=APP_SHORT_VER, bg=P["bg"], fg=P["muted"], font=(FONT, 8)).pack(anchor="e", pady=(px(3), 0))
        self.btn(r1, "", self.show_help, "outline", icon="help", h=40).pack(side="left", padx=(0, px(12)))
        a = px(44)
        self.avatar = tk.Canvas(r1, width=a, height=a, bg=P["bg"], highlightthickness=0, cursor="hand2"); self.avatar.pack(side="left")
        self.avatar.bind("<Button-1>", lambda e: self.app_menu.tk_popup(e.x_root, e.y_root))
        uc = tk.Frame(r1, bg=P["bg"]); uc.pack(side="left", padx=(px(10), px(4)))
        tk.Label(uc, text="Welcome back,", bg=P["bg"], fg=P["muted"], font=(FONT, 9)).pack(anchor="w")
        tk.Label(uc, text=clip(self.user, 16), bg=P["bg"], fg=P["fg"], font=(FONT, 13, "bold")).pack(anchor="w")
        self.btn(r1, "", self._popup_app_menu, "ghost", icon="down", h=32).pack(side="left")
        r2 = tk.Frame(R, bg=P["bg"]); r2.pack(anchor="e", pady=(px(12), 0))
        self.date_btn = self.btn(r2, today(), None, "outline", icon="cal", h=36); self.date_btn.pack(side="left", padx=(0, px(10)))
        self.btn(r2, "Quick actions    Ctrl+K", self.quick_actions, "gradient", h=36).pack(side="left", padx=(0, px(10)))
        self.btn(r2, "", self._popup_app_menu, "outline", icon="menu", h=36).pack(side="left")

    def _popup_app_menu(self):
        x, y = self.winfo_pointerxy(); self.app_menu.tk_popup(x, y)

    def _tick_date(self):
        try: self.date_btn.set_text(today())
        except (AttributeError, tk.TclError): pass
        self.after(60000, self._tick_date)

    def _head_info(self):
        n = len(self.rows)
        self.h_info.config(text=f"{n} player{'s' * (n != 1)} · {len(self.all_sizes())} sizes · {self.v['garment'].get()}"
                                f" · {self.v['fmt'].get()} {self.v['dpi'].get()} dpi · {self.v['mode'].get()}")

    def show_page(self, key, save=True):
        if key not in PAGE_KEYS: key = "dashboard"
        self.end_edit(True)
        self.page = key
        self.ensure_page(key).tkraise()
        for it in self.nav.values(): it.draw()
        t1, t2, sub = PAGE_HEAD[key]
        self.h_t1.config(text=t1); self.h_t2.config(text=t2); self.h_sub.config(text=sub)
        self._head_info()
        if key in ("dashboard", "sizes", "setup"): self._dash_soon(1)
        if save: self._save_soon()

    def _wheel(self, e):
        """Mouse wheel scrolls the page under the pointer (tables and the log keep their own scrolling)."""
        try:
            w = self.winfo_containing(e.x_root, e.y_root)
        except (KeyError, tk.TclError):
            return
        if w is None or w.winfo_class() in ("Treeview", "Text", "Listbox"): return
        while w is not None:
            if isinstance(w, ScrollFrame):
                if getattr(e, "num", None) in (4, 5): units = -3 if e.num == 4 else 3
                else: units = -int(e.delta / 120 * 3) if abs(e.delta) >= 120 else (-1 if e.delta > 0 else 1)
                w.scroll(units); return
            w = w.master

    # ---------- pages ----------
    def _pg_dashboard(self, parent):
        sf = ScrollFrame(parent, P["bg"]); body = sf.body; body.columnconfigure(0, weight=1)
        R = dict(sticky="ew", padx=(0, px(14)))
        # --- live progress
        self.section(body, "Live progress", "Batch overview").grid(row=0, column=0, sticky="w", pady=(px(4), px(12)))
        a = tk.Frame(body, bg=P["bg"]); a.grid(row=1, column=0, **R)
        a.columnconfigure(0, weight=2, uniform="a"); a.columnconfigure(1, weight=6, uniform="a")
        o, b = self.card(a); o.grid(row=0, column=0, sticky="nsew", padx=(0, px(14)))
        mid = tk.Frame(b, bg=P["card"]); mid.pack(expand=True)
        self.d_ring = Ring(mid, size=176, thick=24, font_size=24); self.d_ring.pack(pady=(px(16), px(18)))
        self.d_leg = {}
        for k, colr in (("Exported", P["ok"]), ("Pending", P["acc"]), ("Failed", P["err"])):
            f, lb = self.legend(mid, f"{k} (0)", colr); f.pack(anchor="w", pady=px(3)); self.d_leg[k] = lb
        rc = tk.Frame(a, bg=P["bg"]); rc.grid(row=0, column=1, sticky="nsew"); rc.columnconfigure(0, weight=1)
        o, b = self.card(rc, "Size wise", "table"); o.grid(row=0, column=0, sticky="ew", pady=(0, px(14)))
        self.d_sizewise = tk.Frame(b, bg=P["card"]); self.d_sizewise.pack(fill="x")
        o, b = self.card(rc, "Readiness", "check"); o.grid(row=1, column=0, sticky="ew")
        self.d_ready = tk.Frame(b, bg=P["card"]); self.d_ready.pack(fill="x")
        # --- configuration
        self.section(body, "Configuration", "Setup at a glance").grid(row=2, column=0, sticky="w", pady=(px(26), px(12)))
        g = tk.Frame(body, bg=P["bg"]); g.grid(row=3, column=0, **R)
        for i, wt in enumerate((4, 4, 6)): g.columnconfigure(i, weight=wt, uniform="g")
        self.d_glance = {}
        for i, (key, title_col) in enumerate((("roster", P["acc_text"]), ("export", P["ok"]))):
            o, b = self.card(g); o.grid(row=0, column=i, sticky="nsew", padx=(0, px(14)))
            row = tk.Frame(b, bg=P["card"]); row.pack(fill="x", pady=(px(4), 0))
            ring = Ring(row, size=92, thick=11, font_size=12); ring.pack(side="left")
            col = tk.Frame(row, bg=P["card"]); col.pack(side="left", padx=(px(16), 0))
            t = tk.Label(col, bg=P["card"], fg=title_col, font=(FONT, 12, "bold")); t.pack(anchor="w", pady=(0, px(6)))
            l1 = self.legend(col, "", P["acc"] if key == "roster" else P["ok"]); l1[0].pack(anchor="w", pady=px(1))
            l2 = self.legend(col, "", P["warn"] if key == "roster" else P["acc"]); l2[0].pack(anchor="w", pady=px(1))
            self.d_glance[key] = (ring, t, l1[1], l2[1])
        o, b = self.card(g); o.grid(row=0, column=2, sticky="nsew")
        st = tk.Frame(b, bg=P["card"]); st.pack(fill="both", expand=True, pady=(px(14), 0))
        self.d_stats = []
        for i, cap in enumerate(("Sizes in chart", "Garment", "Format", "Colour mode")):
            st.columnconfigure(i, weight=1, uniform="st")
            v = tk.Label(st, text="", bg=P["card"], fg=P["acc_text"], font=(FONT, 15, "bold"), anchor="w")
            v.grid(row=0, column=i, sticky="w"); self.lbl(st, cap, muted=True, bold=False).grid(row=1, column=i, sticky="w")
            self.d_stats.append(v)
        # --- metrics
        self.section(body, "Metrics", "Batch details").grid(row=4, column=0, sticky="w", pady=(px(26), px(12)))
        m = tk.Frame(body, bg=P["bg"]); m.grid(row=5, column=0, **R)
        self.d_tiles = {}
        for i, (k, cap) in enumerate((("Total", "Total players"), ("Success", "Exported"), ("Failed", "Failed"),
                                      ("Time", "Elapsed"), ("ETA", "ETA"), ("Speed", "Speed"))):
            m.columnconfigure(i, weight=1, uniform="m")
            if i == 0:
                t = GradTile(m); t.grid(row=0, column=0, sticky="nsew"); self.d_tiles[k] = t; continue
            f = tk.Frame(m, bg=P["card"], highlightthickness=1, highlightbackground=P["border"])
            f.grid(row=0, column=i, sticky="nsew", padx=(px(10), 0))
            tk.Frame(f, bg=P["acc"], width=px(3)).pack(side="left", fill="y", padx=(px(12), 0), pady=px(16))
            cc = tk.Frame(f, bg=P["card"]); cc.pack(side="left", fill="both", padx=px(10), pady=px(10))
            v = tk.Label(cc, text="0", bg=P["card"], fg=P["err"] if k == "Failed" else P["fg"], font=(FONT, 17, "bold")); v.pack(anchor="w")
            self.lbl(cc, cap, muted=True, bold=False).pack(anchor="w")
            self.d_tiles[k] = v
        # --- size analytics
        self.section(body, "Size analytics", "Sizes").grid(row=6, column=0, sticky="w", pady=(px(26), px(12)))
        s = tk.Frame(body, bg=P["bg"]); s.grid(row=7, column=0, pady=(0, px(20)), **R)
        s.columnconfigure((0, 1), weight=1, uniform="s")
        self.d_charts = {}
        for i, (key, title, ic) in enumerate((("pps", "Players per size", "pie"), ("chart", "Size chart (inches)", "grid"))):
            o, b = self.card(s, title, ic); o.grid(row=0, column=i, sticky="nsew", padx=(0, px(14)) if i == 0 else 0)
            b.columnconfigure(1, weight=1)
            info = tk.Frame(b, bg=P["card"]); info.grid(row=0, column=0, sticky="sw", padx=(0, px(10)), pady=(0, px(40)))
            big = tk.Label(info, bg=P["card"], fg=P["fg"], font=(FONT, 24, "bold")); big.pack(anchor="w")
            cap = tk.Label(info, bg=P["card"], fg=P["fg"], font=(FONT, 11)); cap.pack(anchor="w")
            note = tk.Label(info, bg=P["card"], fg=P["ok"], font=(FONT, 9)); note.pack(anchor="w", pady=(px(8), 0))
            ch = BarChart(b, height=230); ch.grid(row=0, column=1, sticky="nsew")
            self.d_charts[key] = (big, cap, note, ch)
        return sf

    def _pg_setup(self, parent):
        sf = ScrollFrame(parent, P["bg"]); pg = sf.body
        pg.columnconfigure(0, weight=3, uniform="s"); pg.columnconfigure(1, weight=2, uniform="s")
        L = tk.Frame(pg, bg=P["bg"]); L.grid(row=0, column=0, sticky="nsew", padx=(0, px(8))); L.columnconfigure(0, weight=1)
        R = tk.Frame(pg, bg=P["bg"]); R.grid(row=0, column=1, sticky="nsew", padx=(px(8), px(14))); R.columnconfigure(0, weight=1)

        o, b = self.card(L, "Files", "folder"); o.grid(row=0, column=0, sticky="ew", pady=(0, px(14))); b.columnconfigure(1, weight=1)
        drop = tk.Label(b, text="Drop a PSD / PSB here, or a folder to set the output" if self.dnd_ok
                        else "Click Browse to choose your PSD template and output folder",
                        bg=P["field"], fg=P["muted"], font=(FONT, 10), pady=px(14), highlightthickness=1, highlightbackground=P["border"])
        drop.grid(row=0, column=0, columnspan=3, sticky="ew", pady=(0, px(10)))
        for r, (t, k, cmd) in enumerate([("PSD Template", "tpl", self.pick_psd), ("Output Folder", "out", self.pick_out)], 1):
            self.lbl(b, t).grid(row=r, column=0, sticky="w", padx=(0, px(12)))
            self.entry(b, self.v[k], 24).grid(row=r, column=1, sticky="ew", ipady=4, pady=4)
            self.btn(b, "Browse", cmd).grid(row=r, column=2, padx=(px(8), 0))
        if self.dnd_ok:
            for w in (drop, o): self._dnd(w)

        o, b = self.card(L, "Export settings", "gear"); o.grid(row=1, column=0, sticky="ew", pady=(0, px(14)))
        b.columnconfigure((0, 1), weight=1, uniform="e")
        for i, (t, k, vals) in enumerate([("Garment type", "garment", list(GARMENT_SCALE)), ("File format", "fmt", ["JPG", "PNG", "PDF"]),
                                          ("Colour mode", "mode", ["RGB", "CMYK"]), ("Export DPI", "dpi", ["72", "150", "300"])]):
            r, c = (i // 2) * 2, i % 2
            self.lbl(b, t).grid(row=r, column=c, sticky="w", padx=(0 if c == 0 else px(8), 0))
            self.combo(b, self.v[k], vals, 16).grid(row=r + 1, column=c, sticky="ew", padx=(0 if c == 0 else px(8), 0 if c else px(8)), pady=(2, px(8)))

        o, b = self.card(L, "File naming", "list"); o.grid(row=2, column=0, sticky="ew"); b.columnconfigure(1, weight=1)
        self.lbl(b, "Naming format").grid(row=0, column=0, sticky="w", padx=(0, px(12)))
        self.combo(b, self.v["naming"], ["[Garment]_[Name]_[No]", "[Name]_[No]", "[No]_[Name]_[Size]", "[Size]_[Name]_[No]", "[Garment]_[Name]_[No]_[Size]"], 30).grid(row=0, column=1, sticky="ew", pady=3)
        self.lbl(b, "Auto text case").grid(row=1, column=0, sticky="w", padx=(0, px(12)))
        self.combo(b, self.v["case"], ["UPPERCASE", "lowercase", "Title Case", "As Typed"], 30).grid(row=1, column=1, sticky="ew", pady=3)
        self.lbl(b, "Example", muted=True).grid(row=2, column=0, sticky="w", pady=(px(10), 0))
        self.ex_lbl = tk.Label(b, bg=P["card"], fg=P["acc_text"], font=("Consolas", 10), anchor="w")
        self.ex_lbl.grid(row=2, column=1, sticky="ew", pady=(px(10), 0))

        o, b = self.card(R, "PSD check", "check"); o.grid(row=0, column=0, sticky="ew", pady=(0, px(14)))
        self.psd_rows = tk.Frame(b, bg=P["card"]); self.psd_rows.pack(fill="x")
        self.btn(b, "Validate PSD", self.validate, "gradient", icon="check", h=36).pack(fill="x", pady=(px(12), 0))
        o, b = self.card(R, "Layer names", "table"); o.grid(row=1, column=0, sticky="ew")
        tips = ("Name layer:  Name / Player Name / PName\nNumber layer:  Number / No / #\n"
                "Size layer:  Size / Size Label / Small / XL ...\n\nPut “Logo” in a layer name to protect it\nfrom being stretched when resizing.")
        self.lbl(b, tips, muted=True, bold=False, justify="left").pack(anchor="w")
        return sf

    def _pg_sizes(self, parent):
        sf = ScrollFrame(parent, P["bg"]); pg = sf.body
        pg.columnconfigure(0, weight=2, uniform="z"); pg.columnconfigure(1, weight=3, uniform="z")
        L = tk.Frame(pg, bg=P["bg"]); L.grid(row=0, column=0, sticky="nsew", padx=(0, px(8))); L.columnconfigure(0, weight=1)
        R = tk.Frame(pg, bg=P["bg"]); R.grid(row=0, column=1, sticky="nsew", padx=(px(8), px(14))); R.columnconfigure(0, weight=1)
        o, b = self.card(L, "Quick presets", "bolt"); o.grid(row=0, column=0, sticky="ew", pady=(0, px(14)))
        fl = tk.Frame(b, bg=P["card"]); fl.pack(fill="x")
        self.chips = {}
        for i, g in enumerate(GARMENT_SCALE):
            self.chips[g] = self.btn(fl, g, lambda g=g: self.apply_preset(g), h=32)
            self.chips[g].grid(row=i // 3, column=i % 3, padx=3, pady=3, sticky="ew"); fl.columnconfigure(i % 3, weight=1)

        o, b = self.card(L, "Size dimensions (inches)", "grid"); o.grid(row=1, column=0, sticky="ew")
        for c, t in enumerate(("Size", "Width", "", "Height")):
            self.lbl(b, t, muted=True, size=8).grid(row=0, column=c, sticky="w", padx=3)
        sizes_here = self.all_sizes()
        for r, s_ in enumerate(sizes_here, 1):
            self.lbl(b, s_).grid(row=r, column=0, sticky="w", padx=(0, px(14)))
            self.entry(b, self.dims[s_][0], 7, justify="center").grid(row=r, column=1, padx=3, pady=2, ipady=2)
            self.lbl(b, "×", muted=True).grid(row=r, column=2)
            self.entry(b, self.dims[s_][1], 7, justify="center").grid(row=r, column=3, padx=3, ipady=2)
        nr = len(sizes_here) + 1
        self.custom_name_var = tk.StringVar()
        self.lbl(b, "Name your Custom size:", muted=True, size=8).grid(row=nr, column=0, columnspan=4, sticky="w", pady=(px(12), 2))
        self.entry(b, self.custom_name_var, 14).grid(row=nr + 1, column=0, columnspan=4, sticky="ew", pady=(0, px(6)), ipady=3)
        self.btn(b, "Make it Default", self.make_default_size, "gradient", h=34).grid(row=nr + 2, column=0, columnspan=4, sticky="ew")
        self.lbl(b, "Sample sizing presets only. Follow your official size chart.", size=8, fg=P["warn"]).grid(row=nr + 3, column=0, columnspan=4, sticky="w", pady=(px(10), 0))

        o, b = self.card(R, "Size chart preview (width, height below)", "chart"); o.grid(row=0, column=0, sticky="ew", pady=(0, px(14)))
        self.sz_chart = BarChart(b, height=300); self.sz_chart.pack(fill="x")
        o, b = self.card(R, "Players per size", "pie"); o.grid(row=1, column=0, sticky="ew")
        self.sz_pps = BarChart(b, height=200); self.sz_pps.pack(fill="x")
        return sf

    def _pg_roster(self, parent):
        pg = tk.Frame(parent, bg=P["bg"]); pg.columnconfigure(0, weight=1); pg.rowconfigure(1, weight=1)
        o, b = self.card(pg, "Add player", "list"); o.grid(row=0, column=0, sticky="ew", pady=(0, px(12)), padx=(0, px(14)))
        row = tk.Frame(b, bg=P["card"]); row.pack(fill="x")
        self.lbl(row, "Name").pack(side="left")
        e1 = self.entry(row, self.v["name"], 16); e1.pack(side="left", padx=(6, 12), ipady=4)
        self.lbl(row, "Size").pack(side="left")
        self.combo(row, self.v["size"], self.all_sizes(), 9).pack(side="left", padx=(6, 12))
        self.lbl(row, "No").pack(side="left")
        e2 = self.entry(row, self.v["no"], 5); e2.pack(side="left", padx=(6, 12), ipady=4)
        self.btn(row, "+  Add", self.add_player, "gradient").pack(side="left")
        for e in (e1, e2): e.bind("<Return>", lambda ev: self.add_player())
        self.btn(row, "Export CSV", self.export_csv).pack(side="right", padx=(6, 0))
        self.btn(row, "Import CSV", self.import_csv).pack(side="right", padx=(6, 0))
        self.btn(row, "Paste", self.paste).pack(side="right", padx=(6, 0))

        o, b = self.card(pg); o.grid(row=1, column=0, sticky="nsew", padx=(0, px(14))); b.rowconfigure(1, weight=1); b.columnconfigure(0, weight=1)
        bar = tk.Frame(b, bg=P["card"]); bar.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 8))
        self.lbl(bar, "Search").pack(side="left")
        self.entry(bar, self.v["search"], 22).pack(side="left", padx=8, ipady=3)
        self.bd_total = self.badge(bar, "0 players", P["info"]); self.bd_total.pack(side="left", padx=(8, 4))
        self.bd_warn = self.badge(bar, "0 warnings", P["warn"]); self.bd_warn.pack(side="left", padx=4)
        self.bd_err = self.badge(bar, "0 invalid", P["err"]); self.bd_err.pack(side="left", padx=4)
        self.btn(bar, "Clear All", self.clear_all, "danger").pack(side="right")
        self.btn(bar, "Delete Selected", self.del_selected).pack(side="right", padx=6)

        cols = ("idx", "name", "no", "size", "status")
        self.tree = t = ttk.Treeview(b, columns=cols, show="headings", style="Q.Treeview", selectmode="extended")
        for c, (w, anc) in zip(cols, ((50, "center"), (280, "w"), (90, "center"), (120, "center"), (200, "w"))):
            t.column(c, width=px(w), anchor=anc, stretch=c in ("name", "status"))
        self._headings()
        sc = ttk.Scrollbar(b, orient="vertical", command=t.yview); t.configure(yscrollcommand=sc.set)
        t.grid(row=1, column=0, sticky="nsew"); sc.grid(row=1, column=1, sticky="ns")
        t.tag_configure("even", background=P["card"]); t.tag_configure("odd", background=blend(P["card"], P["field"], 0.55))
        t.tag_configure("hit", background=P["acc_dim"])
        for tag, colr in (("warn", P["warn"]), ("err", P["err"]), ("ok", P["ok"]), ("busy", P["info"])): t.tag_configure(tag, foreground=colr)
        self.lbl(b, "Double-click a cell to edit  ·  click a header to sort  ·  Delete removes selected  ·  right-click for more"
                 + ("  ·  drop a CSV here" if self.dnd_ok else ""), muted=True, size=8, bold=False).grid(row=2, column=0, columnspan=2, sticky="w", pady=(8, 0))
        t.bind("<Double-1>", self.edit_cell); t.bind("<Button-1>", lambda e: self.end_edit(True))
        t.bind("<MouseWheel>", lambda e: self.end_edit(False)); t.bind("<Delete>", lambda e: self.del_selected())
        t.bind("<Control-a>", lambda e: (t.selection_set(t.get_children()), "break")[1]); t.bind("<Button-3>", self.ctx_menu)
        self.ctx = tk.Menu(self, tearoff=0, bg=P["card"], fg=P["fg"], activebackground=P["acc"], activeforeground=P["acc_fg"], bd=0)
        self.ctx.add_command(label="Duplicate", command=self.dup_selected); self.ctx.add_command(label="Delete", command=self.del_selected)
        if self.dnd_ok: self._dnd(t)
        return pg

    def _pg_run(self, parent):
        pg = tk.Frame(parent, bg=P["bg"]); pg.columnconfigure(0, weight=1); pg.rowconfigure(2, weight=1)
        o, b = self.card(pg, "Batch control", "play"); o.grid(row=0, column=0, sticky="ew", pady=(0, px(12)), padx=(0, px(14)))
        top = tk.Frame(b, bg=P["card"]); top.pack(fill="x")
        self.status = self.lbl(top, "Ready.", fg=P["acc_text"], size=10); self.status.pack(side="left")
        self.check(top, "Shut down PC after batch", self.shutdown).pack(side="right")
        self.check(top, "Turbo (prepare each size once)", self.turbo).pack(side="right", padx=(0, px(16)))
        self.check(top, "Fast mode (open template once)", self.fast).pack(side="right", padx=(0, px(16)))
        opts = tk.Frame(b, bg=P["card"]); opts.pack(fill="x", pady=(6, 0))
        self.lbl(opts, "Batch options:", muted=True, size=8).pack(side="left", padx=(0, 10))
        for txt, var in (("Sort into Size Folder", self.sort_size), ("Notify", self.notify),
                         ("Sound", self.sound), ("Save Report", self.report)):
            self.check(opts, txt, var).pack(side="left", padx=(0, 14))
        self.prog = ttk.Progressbar(b, style="Q.Horizontal.TProgressbar"); self.prog.pack(fill="x", pady=10)
        ctl = tk.Frame(b, bg=P["card"]); ctl.pack(fill="x")
        self.b_start = self.btn(ctl, "START BATCH", self.start, "gradient", h=42, size=11, icon="play"); self.b_start.pack(side="left", fill="x", expand=True)
        self.b_pause = self.btn(ctl, "Pause", self.pause, h=42); self.b_pause.pack(side="left", padx=(8, 0))
        self.b_resume = self.btn(ctl, "Resume", self.resume, h=42); self.b_resume.pack(side="left", padx=(8, 0))
        self.b_cancel = self.btn(ctl, "Cancel Job", self.cancel, "danger", h=42); self.b_cancel.pack(side="left", padx=(8, 0))
        self.b_retry = self.btn(ctl, "Retry Failed", self.retry_failed, h=42); self.b_retry.pack(side="left", padx=(8, 0))

        mt = tk.Frame(pg, bg=P["bg"]); mt.grid(row=1, column=0, sticky="ew", pady=(0, px(12)), padx=(0, px(14))); self.met = {}
        colors = {"Success": P["ok"], "Failed": P["err"]}
        names = {"Total": "Total", "Success": "Exported", "Failed": "Failed", "Time": "Elapsed", "ETA": "ETA", "Speed": "Speed"}
        for i, k in enumerate(self.met_vals):
            mt.columnconfigure(i, weight=1, uniform="m")
            t = tk.Frame(mt, bg=P["card"], highlightthickness=1, highlightbackground=P["border"])
            t.grid(row=0, column=i, sticky="ew", padx=(0 if i == 0 else 6, 0))
            self.lbl(t, names[k].upper(), muted=True, size=8).pack(anchor="w", padx=14, pady=(10, 0))
            self.met[k] = self.lbl(t, "0", fg=colors.get(k, P["acc_text"]), size=17); self.met[k].pack(anchor="w", padx=14, pady=(0, 10))

        bot = tk.Frame(pg, bg=P["bg"]); bot.grid(row=2, column=0, sticky="nsew", padx=(0, px(14))); bot.rowconfigure(0, weight=1)
        bot.columnconfigure(0, weight=1)
        o, b = self.card(bot, "Live activity log", "list"); o.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
        b.rowconfigure(0, weight=1); b.columnconfigure(0, weight=1)
        self.log = tk.Text(b, bg=P["field"], fg=P["fg"], relief="flat", state="disabled", font=("Consolas", 9), height=6,
                           highlightthickness=0, padx=8, pady=6)
        self.log.grid(row=0, column=0, sticky="nsew"); self.log.tag_config("ok", foreground=P["ok"]); self.log.tag_config("err", foreground=P["err"])
        sc = ttk.Scrollbar(b, orient="vertical", command=self.log.yview); self.log.configure(yscrollcommand=sc.set); sc.grid(row=0, column=1, sticky="ns")
        o, b = self.card(bot, "Live export preview", "chart"); o.grid(row=0, column=1, sticky="nsew", padx=(6, 0))
        self.prev = tk.Label(b, text="No export yet", bg=P["field"], fg=P["muted"], width=30, height=7, font=(FONT, 9)); self.prev.pack(fill="x")
        for t, c, k in (("Open Output Folder", self.open_out, "secondary"), ("View Last Export", self.view_last, "info"), ("Clear Log", self.clear_log, "secondary")):
            self.btn(b, t, c, k).pack(fill="x", pady=(8, 0))
        return pg

    # ---------- page state ----------
    def _st_roster(self):
        self.refresh_tree()

    def _st_run(self):
        self.status.config(text=self.status_text)
        self.prog.config(maximum=self.prog_max, value=self.prog_val)
        for k, val in self.met_vals.items(): self.met[k].config(text=val)
        self.log.config(state="normal"); self.log.delete("1.0", "end"); self.log.config(state="disabled")
        for ln in self.log_lines[-300:]: self._log_write(ln)
        self.set_run_buttons(); self.show_preview()

    def _sync_chips(self):
        g = self.v["garment"].get()
        for name, b in self.chips.items():
            try: b.set_kind("primary" if name == g else "secondary")
            except tk.TclError: pass

    def _st_sizes(self):
        self._sync_chips(); self._sizes_charts()

    def _sizes_charts(self):
        if not self._built("sizes"): return
        sizes = self.all_sizes(); cols = series_colors(len(sizes)); items = []
        for s, colr in zip(sizes, cols):
            try: wv, hv = float(self.dims[s][0].get()), float(self.dims[s][1].get())
            except ValueError: wv = hv = 0.0
            items.append((short(s), round(wv, 1), f'{hv:.1f}"', colr))
        self.sz_chart.set(items, integer=False)
        cnt = self._size_counts()
        n = max(1, len(self.rows))
        self.sz_pps.set([(short(s), cnt.get(s, 0), f"{round(100 * cnt.get(s, 0) / n)}%", colr) for s, colr in zip(sizes, cols)])

    def _st_setup(self):
        if not self._built("setup"): return
        r = self.rows[0] if self.rows else dict(name="SANTOS", no="10", size="SMALL")
        fix = CASE_FIX.get(self.v["case"].get())
        nm = fix(r["name"]) if fix else r["name"]
        ext = {"JPG": ".jpg", "PNG": ".png", "PDF": ".pdf"}.get(self.v["fmt"].get(), ".jpg")
        self.ex_lbl.config(text=make_filename(self.v["naming"].get(), self.v["garment"].get(), nm, r["no"], r["size"]) + ext)
        res = self._psd_result()
        if res is None:
            rows = [(("Layers", "Not scanned yet - click Validate PSD"), "info")]
        else:
            rows = [((t, "Found" if res.get(k) else "Missing"), "ok" if res.get(k) else ("warn" if k == "logo" else "err"))
                    for t, k in (("Name layer", "name"), ("Number layer", "no"), ("Size layer", "size"), ("Logo layer(s)", "logo"))]
            rows.append((("Layers scanned", str(res.get("layers", 0))), "info"))
        self._rows_table(self.psd_rows, ("Check", "Status"), (3, 2), ("w", "w"), rows)

    def _apply_state(self):
        self.paint_ps(); self._head_info()
        for key in PAGE_KEYS:
            if self._built(key):
                {"roster": self._st_roster, "run": self._st_run, "dashboard": self.refresh_dash,
                 "sizes": self._st_sizes, "setup": self._st_setup}[key]()

    # ---------- dashboard ----------
    def _size_counts(self):
        c = Counter()
        for r in self.rows: c[self.canon(r["size"]) or r["size"]] += 1
        return c

    def _psd_result(self):
        pc, tpl = self.psd_check, self.v["tpl"].get()
        if not pc or not tpl or pc.get("tpl") != tpl: return None
        try:
            if abs(os.path.getmtime(tpl) - float(pc.get("mtime", 0))) > 1: return None
        except OSError:
            return None
        return pc

    def _dash_soon(self, delay=None):
        """Throttled refresh of the dashboard / charts: at most a few times per second, even mid-batch."""
        if self._dash_job is not None: return
        self._dash_job = self.after((450 if LOW else 160) if delay is None else delay, self._dash_now)

    def _dash_now(self):
        self._dash_job = None
        try: self._head_info()
        except (AttributeError, tk.TclError): pass
        if self.page == "dashboard" and self._built("dashboard"): self.refresh_dash()
        elif self.page == "sizes": self._sizes_charts()
        elif self.page == "setup": self._st_setup()

    def refresh_dash(self):
        if not self._built("dashboard"): return
        rows, sizes = self.rows, self.all_sizes()
        n = len(rows)
        iss = self.issues()
        warn = sum(1 for v in iss.values() if v[1] == "warn"); err = sum(1 for v in iss.values() if v[1] == "err")
        per = {}
        for r in rows:
            k = self.canon(r["size"]) or r["size"]
            d = per.setdefault(k, [0, 0, 0])
            d[0] += 1
            if r["run"].startswith("✔"): d[1] += 1
            elif r["run"].startswith("✘"): d[2] += 1
        exp = sum(d[1] for d in per.values()); fail = sum(d[2] for d in per.values()); pend = n - exp - fail
        pct = round(100 * exp / n) if n else 0
        # batch overview
        self.d_ring.set([(exp, P["ok"]), (fail, P["err"]), (pend, P["acc"])], n, f"{pct}%")
        for k, val in (("Exported", exp), ("Pending", pend), ("Failed", fail)): self.d_leg[k].config(text=f"{k} ({val})")
        order = {s: i for i, s in enumerate(sizes)}
        sw = []
        for s in sorted(per, key=lambda x: order.get(x, 999)):
            tot, e, f = per[s]
            sw.append(((s.title() if s in SIZES else s, tot, e, f, tot - e - f, f"{round(100 * e / tot) if tot else 0}%"), "row"))
        if not sw: sw = [(("No players yet", "", "", "", "", ""), "info")]
        self._rows_table(self.d_sizewise, ("Size", "Players", "Exported", "Failed", "Pending", "%"), (3, 2, 2, 2, 2, 1),
                         ("w", "center", "center", "center", "center", "e"), sw)
        self._rows_table(self.d_ready, ("Check", "Status"), (1, 3), ("w", "w"), self._readiness(n, warn, err))
        # setup at a glance
        ready = max(0, n - warn - err)
        ring, t, l1, l2 = self.d_glance["roster"]
        ring.set([(ready, P["acc"]), (warn + err, P["warn"])], n, f"{round(100 * ready / n) if n else 0}%")
        t.config(text=f"Roster: {n}"); l1.config(text=f"Ready ({ready})"); l2.config(text=f"Issues ({warn + err})")
        ring, t, l1, l2 = self.d_glance["export"]
        ring.set([(exp, P["ok"]), (fail, P["err"])], n, f"{pct}%")
        t.config(text=f"Exported: {exp}"); l1.config(text=f"Exported ({exp})"); l2.config(text=f"Remaining ({pend + fail})")
        for lab, val in zip(self.d_stats, (str(len(sizes)), self.v["garment"].get(), f"{self.v['fmt'].get()} · {self.v['dpi'].get()}", self.v["mode"].get())):
            lab.config(text=val)
        # batch details
        self.d_tiles["Total"].set(str(n), "Total players")
        self.d_tiles["Success"].config(text=str(exp)); self.d_tiles["Failed"].config(text=str(fail))
        for k in ("Time", "ETA", "Speed"): self.d_tiles[k].config(text=self.met_vals[k])
        # size analytics
        cols = series_colors(len(sizes)); nn = max(1, n)
        big, cap, note, ch = self.d_charts["pps"]
        big.config(text=str(n)); cap.config(text="player" if n == 1 else "players")
        note.config(text=f"{sum(1 for s in sizes if per.get(s))} of {len(sizes)} sizes used")
        ch.set([(short(s), per.get(s, [0])[0], f"{round(100 * per.get(s, [0])[0] / nn)}%", c) for s, c in zip(sizes, cols)])
        big, cap, note, ch = self.d_charts["chart"]
        items, widest = [], 0.0
        for s, c in zip(sizes, cols):
            try: wv, hv = float(self.dims[s][0].get()), float(self.dims[s][1].get())
            except ValueError: wv = hv = 0.0
            widest = max(widest, wv); items.append((short(s), round(wv, 1), f'{hv:.1f}"', c))
        big.config(text=f'{widest:g}"'); cap.config(text="widest"); note.config(text="width bars · height below")
        ch.set(items, integer=False)

    def _readiness(self, n, warn, err):
        tpl, out = self.v["tpl"].get(), self.v["out"].get()
        rows = [(("PSD template", clip(os.path.basename(tpl), 60)), "ok") if os.path.isfile(tpl) else (("PSD template", "Not selected or not found"), "err"),
                (("Output folder", clip(out, 60)), "ok") if os.path.isdir(out) else (("Output folder", "Not selected or not found"), "err")]
        ps = {True: ("Connected" + (f" (v{self.ps_ver})" if self.ps_ver else ""), "ok"),
              False: ("Not detected (launches when the batch starts)", "info"), None: ("Checking…", "info"),
              "nocom": ("pywin32 missing - run:  pip install pywin32", "err")}[self.ps_ok]
        rows.append((("Photoshop", ps[0]), ps[1]))
        res = self._psd_result()
        if res is None:
            rows.append((("PSD layers", "Not scanned yet (Validate PSD on the Setup page)"), "info"))
        else:
            txt = "  ·  ".join(f"{t} {'✓' if res.get(k) else '✗'}" for t, k in (("Name", "name"), ("Number", "no"), ("Size", "size"), ("Logo", "logo")))
            rows.append((("PSD layers", txt), "ok" if res.get("name") and res.get("no") else "warn"))
        used = {self.canon(r["size"]) for r in self.rows} - {None}
        bad = []
        for s in used:
            try:
                if float(self.dims[s][0].get()) <= 0 or float(self.dims[s][1].get()) <= 0: bad.append(s)
            except ValueError:
                bad.append(s)
        rows.append((("Size chart", f"Check width / height for: {', '.join(sorted(bad))}"), "err") if bad else
                    (("Size chart", f"{len(self.all_sizes())} sizes · {self.v['garment'].get()}"), "ok"))
        txt = f"{n} player{'s' * (n != 1)} · {warn} warning(s) · {err} invalid"
        rows.append((("Roster", "Empty - add players on the Roster page"), "err") if n == 0 else
                    (("Roster", txt), "err" if err else "warn" if warn else "ok"))
        return rows

    # ---------- settings ----------
    def _load_cfg(self):
        for path in (CONFIG, OLD_CONFIG):  # fall back to settings saved under the old "QOW" name, once
            try:
                with open(path, encoding="utf-8") as f: cfg = json.load(f)
                return cfg if isinstance(cfg, dict) else {}
            except Exception:
                continue
        return {}

    def _save_soon(self):
        if self._sj:
            try: self.after_cancel(self._sj)
            except Exception: pass
        self._sj = self.after(800, self._save)

    def _save(self):
        self._sj = None
        try:
            data = {"ui_rev": UI_REV, "theme": self.theme, "mode": self.mode, "page": self.page, "collapsed": self.collapsed,
                    "low_spec": LOW, "fast": bool(self.fast.get()), "turbo": bool(self.turbo.get()),
                    "sort_size": bool(self.sort_size.get()), "notify": bool(self.notify.get()),
                    "sound": bool(self.sound.get()), "report": bool(self.report.get()),
                    "custom_sizes": list(self.custom_sizes), "psd_check": self.psd_check,
                    "settings": {k: self.v[k].get() for k in SAVED},
                    "dims": {s: [self.dims[s][0].get(), self.dims[s][1].get()] for s in self.all_sizes()}}
            tmp = CONFIG + ".tmp"
            with open(tmp, "w", encoding="utf-8") as f: json.dump(data, f)
            os.replace(tmp, CONFIG)  # atomic: a crash can never leave a half-written settings file
        except Exception:
            pass

    # ---------- appearance ----------
    def apply_theme(self, name):
        self.theme = name; self._theme_var.set(name); self.after(10, self._restyle)

    def set_mode(self, mode):
        if mode != self.mode: self.mode = mode; self.after(10, self._restyle)
        self._mode_var.set(self.mode)

    def toggle_mode(self):
        self.set_mode("light" if self.mode == "dark" else "dark")

    def toggle_low(self):
        global LOW
        LOW = not LOW; self._low_var.set(LOW)
        self.after(10, self._restyle)

    def toggle_sidebar(self):
        self.collapsed = not self.collapsed; self._col_var.set(self.collapsed)
        self._sidebar(); self._save_soon()

    def _rebuild(self):  # rebuild every page's widgets in place (new theme, new size chart, etc.)
        self.end_edit(False)
        for w in self.winfo_children():
            if not isinstance(w, tk.Toplevel) and not isinstance(w, tk.Menu): w.destroy()
        for m in (self._appm, getattr(self, "app_menu", None), getattr(self, "ctx", None)):
            try: m.destroy()
            except Exception: pass
        self._appm = None
        self._style(); self._build(); self._apply_state()
        self.after(120, self._build_rest, self._gen)

    def _restyle(self):
        set_palette(self.mode, self.theme); self.configure(bg=P["bg"])
        self._rebuild(); self._save()
        self.say(f"Look changed: {self.mode} mode, {self.theme}" + (", low-spec" if LOW else ""))

    def _menu(self, parent=None):
        return tk.Menu(parent or self, tearoff=0, bg=P["card"], fg=P["fg"], activebackground=P["acc"],
                       activeforeground=P["acc_fg"], selectcolor=P["acc_text"], bd=0)

    def appearance_menu(self):
        if self._appm is not None:
            try: self._appm.destroy()
            except tk.TclError: pass
        m = self._appm = self._menu()
        self._mode_var.set(self.mode); self._theme_var.set(self.theme); self._low_var.set(LOW); self._col_var.set(self.collapsed)
        m.add_radiobutton(label="Dark mode", variable=self._mode_var, value="dark", command=lambda: self.set_mode("dark"))
        m.add_radiobutton(label="Light mode", variable=self._mode_var, value="light", command=lambda: self.set_mode("light"))
        m.add_separator()
        acc = self._menu(m)
        for name in ACCENTS:
            acc.add_radiobutton(label=name, variable=self._theme_var, value=name, command=lambda n=name: self.apply_theme(n))
        m.add_cascade(label="Accent colour", menu=acc)
        m.add_separator()
        m.add_checkbutton(label="Low-spec mode (lighter graphics for older PCs)", variable=self._low_var, command=self.toggle_low)
        m.add_checkbutton(label="Compact sidebar", variable=self._col_var, command=self.toggle_sidebar)
        x, y = self.winfo_pointerxy(); m.tk_popup(x, y)

    # ---------- app pop-up menu ----------
    def _build_app_menu(self):
        self.app_menu = self._menu()
        self.app_menu.add_command(label="Quick actions…        Ctrl+K", command=self.quick_actions)
        self.app_menu.add_command(label="Appearance…", command=self.appearance_menu)
        self.app_menu.add_command(label="Help & shortcuts        F1", command=self.show_help)
        self.app_menu.add_command(label="About " + APP_NAME, command=self.show_about)
        self.app_menu.add_separator()
        self.app_menu.add_command(label="Open Settings Folder", command=self.open_settings_folder)
        self.app_menu.add_command(label="Reset Window Size", command=self.reset_window)
        self.app_menu.add_separator()
        self.app_menu.add_command(label="Exit", command=self.on_close)

    def show_about(self):
        messagebox.showinfo("About", f"{APP_TITLE}\n\nBatch jersey / garment personalisation for Adobe Photoshop.\n\n"
                                     f"Low-spec mode: {'on' if LOW else 'off'}")

    def show_help(self):
        messagebox.showinfo("Help & shortcuts",
                            "Ctrl+K\tQuick actions\nCtrl+1 … 5\tDashboard, Setup, Sizes, Roster, Run\n"
                            "Ctrl+Enter\tStart batch\nF1\tThis help\n\n"
                            "1. Setup: choose the PSD template and output folder, then Validate PSD.\n"
                            "2. Sizes: pick a garment preset or type your own size chart.\n"
                            "3. Roster: add, paste or import players (Name, No, Size).\n"
                            "4. Run: START BATCH. Fast mode + Turbo give the quickest batches.\n\n"
                            "Layer names: Name / Number / Size. Put “Logo” in a layer name to keep it from being stretched.")

    def open_settings_folder(self):
        folder = os.path.dirname(CONFIG)
        if os.path.isdir(folder) and hasattr(os, "startfile"): os.startfile(folder)

    def reset_window(self):
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w, h = min(px(1360), sw - 40), min(px(860), sh - 60)
        self.geometry("%dx%d+%d+%d" % (w, h, max(0, (sw - w) // 2), max(0, (sh - h) // 3)))

    # ---------- quick actions (Ctrl+K) ----------
    def _actions(self):
        acts = [("Start batch", "Ctrl+Enter", self.start), ("Retry failed rows", "", self.retry_failed),
                ("Validate PSD", "", self.validate), ("Choose PSD template…", "", self.pick_psd),
                ("Choose output folder…", "", self.pick_out)]
        acts += [(f"Go to {t}", f"Ctrl+{i}", (lambda k=k: self.show_page(k))) for i, (k, _, t) in enumerate(PAGES, 1)]
        acts += [("Add players from clipboard", "", self.paste), ("Import roster CSV…", "", self.import_csv),
                 ("Export roster CSV…", "", self.export_csv), ("Open output folder", "", self.open_out),
                 ("View last export", "", self.view_last), ("Toggle light / dark mode", "", self.toggle_mode),
                 ("Toggle low-spec mode", "", self.toggle_low), ("Collapse / expand sidebar", "", self.toggle_sidebar),
                 ("Help & shortcuts", "F1", self.show_help), ("About", "", self.show_about)]
        return acts

    def quick_actions(self, e=None):
        if self._qa is not None:
            try:
                if self._qa.winfo_exists(): self._qa.destroy(); self._qa = None; return
            except tk.TclError: pass
        acts = self._actions()
        top = tk.Toplevel(self); top.withdraw(); top.overrideredirect(True); top.configure(bg=P["acc"])
        top.transient(self); self._qa = top
        w, h = px(470), px(400)
        self.update_idletasks()
        x = self.winfo_rootx() + max(0, (self.winfo_width() - w) // 2); y = self.winfo_rooty() + px(90)
        top.geometry(f"{w}x{h}+{x}+{y}")
        body = tk.Frame(top, bg=P["card"]); body.pack(fill="both", expand=True, padx=1, pady=1)
        tk.Label(body, text="QUICK ACTIONS", bg=P["card"], fg=P["acc_text"], font=(FONT, 8, "bold")).pack(anchor="w", padx=px(14), pady=(px(12), px(6)))
        var = tk.StringVar()
        ent = self.entry(body, var, 30); ent.pack(fill="x", padx=px(14), ipady=6)
        lb = tk.Listbox(body, bg=P["card"], fg=P["fg"], selectbackground=P["acc"], selectforeground=P["acc_fg"], activestyle="none",
                        highlightthickness=0, bd=0, font=(FONT, 10), relief="flat")
        lb.pack(fill="both", expand=True, padx=px(14), pady=px(10))
        tk.Label(body, text="Type to filter  ·  ↑ ↓ to move  ·  Enter to run  ·  Esc to close", bg=P["card"],
                 fg=P["muted"], font=(FONT, 8)).pack(anchor="w", padx=px(14), pady=(0, px(10)))
        shown = []

        def close(*_):
            try: top.destroy()
            except tk.TclError: pass
            self._qa = None

        def fill(*_):
            q = var.get().lower().strip()
            shown[:] = [a for a in acts if q in a[0].lower()]
            lb.delete(0, "end")
            for a in shown: lb.insert("end", f"   {a[0]}" + (f"      {a[1]}" if a[1] else ""))
            if shown: lb.selection_set(0); lb.activate(0)

        def run(*_):
            sel = lb.curselection()
            if sel:
                fn = shown[sel[0]][2]; close(); self.after(20, fn)
            return "break"

        def move(d):
            if not shown: return "break"
            sel = lb.curselection(); i = min(len(shown) - 1, max(0, (sel[0] if sel else 0) + d))
            lb.selection_clear(0, "end"); lb.selection_set(i); lb.activate(i); lb.see(i)
            return "break"

        def focus_check():
            try:
                f = self.focus_get()
                if f is None or not str(f).startswith(str(top)): close()
            except (KeyError, tk.TclError):
                pass

        var.trace_add("write", fill); fill()
        ent.bind("<Return>", run); lb.bind("<Return>", run); lb.bind("<Double-1>", run)
        ent.bind("<Down>", lambda e: move(1)); ent.bind("<Up>", lambda e: move(-1))
        for wdg in (top, ent, lb): wdg.bind("<Escape>", close)
        top.bind("<FocusOut>", lambda e: top.after(150, focus_check))
        top.deiconify(); top.lift()
        top.after(30, lambda: (ent.focus_force(), None))

    # ---------- helpers ----------
    def post(self, fn, *a):
        """Thread-safe: run fn(*a) later on the Tk thread."""
        self.q.put((fn, a))

    def _pump(self):
        t0 = time.perf_counter()
        try:
            while time.perf_counter() - t0 < 0.025:  # never hog the UI thread for more than ~25 ms
                fn, a = self.q.get_nowait()
                try: fn(*a)
                except tk.TclError: pass  # widget was rebuilt / destroyed meanwhile
                except Exception: self.report_callback_exception(*sys.exc_info())
        except queue.Empty:
            pass
        finally:
            busy = not self.q.empty()
            self.after((15 if busy else 40) if not LOW else (30 if busy else 90), self._pump)

    def report_callback_exception(self, exc, val, tb):
        txt = "".join(traceback.format_exception(exc, val, tb))
        try:
            with open(CRASH_LOG, "a", encoding="utf-8") as f: f.write(time.strftime("%Y-%m-%d %H:%M:%S ") + txt + "\n")
        except OSError:
            pass
        try: self._say(f"[{time.strftime('%H:%M:%S')}] ✘ Internal error: {val}  (details: {CRASH_LOG})")
        except Exception: pass

    def _refresh_soon(self):  # debounce roster refresh while typing in the search box
        if self._rj:
            try: self.after_cancel(self._rj)
            except Exception: pass
        self._rj = self.after(120, self.refresh_tree)

    def say(self, msg):
        self.post(self._say, f"[{time.strftime('%H:%M:%S')}] {msg}")

    def _say(self, line):
        self.log_lines = (self.log_lines + [line])[-500:]; self._log_write(line)

    def _log_write(self, line):
        if not self._built("run"): return
        tag = "ok" if "] ✔" in line else ("err" if "] ✘" in line or "Fatal" in line else "")
        try:
            lg = self.log; lg.config(state="normal"); lg.insert("end", line + "\n", tag)
            if int(lg.index("end-1c").split(".")[0]) > 700: lg.delete("1.0", "201.0")  # keep the widget light
            lg.see("end"); lg.config(state="disabled")
        except (tk.TclError, AttributeError): pass

    def clear_log(self):
        self.log_lines = []
        if self._built("run"):
            self.log.config(state="normal"); self.log.delete("1.0", "end"); self.log.config(state="disabled")

    def paint_ps(self):
        col, txt = {None: (P["muted"], "● Photoshop: checking…"), True: (P["ok"], "● Photoshop connected"),
                    False: (P["warn"], "● Photoshop not detected (launches on start)"),
                    "nocom": (P["err"], "● pywin32 missing - cannot talk to Photoshop")}[self.ps_ok]
        try:
            self.ps_badge.config(text=txt, fg=col, bg=blend(col, P["bg"], 0.82))
            a = self.avatar; s = int(a["width"]); a.delete("all")
            a.create_oval(1, 1, s - 1, s - 1, fill=blend(P["acc"], P["bg"], 0.72), outline=P["acc"], width=max(1, px(1.5)))
            a.create_text(s / 2, s / 2, text=self.user[:1].upper(), fill=P["acc_text"], font=(FONT, 14, "bold"))
            d = px(12)
            a.create_oval(s - d - 1, s - d - 1, s - 1, s - 1, fill=col if self.ps_ok is not None else P["warn"], outline=P["bg"], width=2)
            if self.pill_lbl is not None: self.pill_lbl.config(text=self._pill_text())
        except (AttributeError, tk.TclError):
            pass

    def check_ps(self):  # the COM probe can block while Photoshop is busy -> never on the UI thread
        if not self.running and not self._ps_busy:
            self._ps_busy = True
            threading.Thread(target=self._ps_probe, daemon=True).start()
        self.after(4000 if not LOW else 7000, self.check_ps)

    def _ps_probe(self):
        state, ver = False, ""
        try:
            if not load_com(): state = "nocom"
            else:
                pythoncom.CoInitialize()
                try:
                    app = wc.GetActiveObject("Photoshop.Application"); state = True
                    try: ver = str(app.Version)
                    except Exception: pass
                except Exception: pass
                finally: pythoncom.CoUninitialize()
        except Exception:
            pass
        self.post(self._ps_done, state, ver)

    def _ps_done(self, state, ver=""):
        self._ps_busy = False
        if not self.running and (state != self.ps_ok or (ver and ver != self.ps_ver)):
            self.ps_ok = state
            if ver: self.ps_ver = ver
            self.paint_ps(); self._dash_soon()

    def pick_psd(self):
        p = filedialog.askopenfilename(filetypes=[("Photoshop", "*.psd *.psb")])
        if p: self.v["tpl"].set(p)

    def pick_out(self):
        p = filedialog.askdirectory()
        if p: self.v["out"].set(p)

    def apply_preset(self, g):
        self.v["garment"].set(g)
        k = GARMENT_SCALE[g]
        for s, (w, h) in zip(SIZES, BASE):
            self.dims[s][0].set(f"{w * k:.1f}"); self.dims[s][1].set(f"{h * k:.1f}")
        self._sync_chips()

    def make_default_size(self):
        """'Make it Default': names the current Custom width/height and saves it as a size of its own,
        selected by default on the Roster page - without touching the generic Custom row itself."""
        name = self.custom_name_var.get().strip()
        if not name: return messagebox.showwarning("Custom size", "Type a name for your custom size first.")
        if name.lower() in (s.lower() for s in SIZES[:-1]) or name.lower() == "custom" or name.lower() in SIZE_ALIAS_MAP:
            return messagebox.showwarning("Custom size", f"\"{name}\" is already a built-in size name.")
        try:
            w, h = float(self.dims["Custom"][0].get()), float(self.dims["Custom"][1].get())
            if w <= 0 or h <= 0: raise ValueError
        except ValueError:
            return messagebox.showwarning("Custom size", "Enter a valid width and height on the Custom row first.")
        if name not in self.custom_sizes: self.custom_sizes.append(name)
        if name not in self.dims:
            self.dims[name] = (tk.StringVar(), tk.StringVar())
            for var in self.dims[name]: var.trace_add("write", lambda *_: (self._save_soon(), self._dash_soon()))
        self.dims[name][0].set(f"{w:.1f}"); self.dims[name][1].set(f"{h:.1f}")
        self.v["size"].set(name)
        self._rebuild(); self._save()
        self.say(f"★ \"{name}\" saved as your default size ({w:.1f}\" × {h:.1f}\").")

    # ---------- drag & drop ----------
    def _dnd(self, widget):
        try:
            widget.drop_target_register(DND_FILES)
            widget.dnd_bind("<<Drop>>", lambda e: self.drop_files(self.tk.splitlist(e.data)))
        except Exception: pass

    def drop_files(self, paths):
        for p in paths:
            low = p.lower()
            if os.path.isdir(p): self.v["out"].set(p); self.say(f"Output folder set: {p}")
            elif low.endswith((".psd", ".psb")): self.v["tpl"].set(p); self.say(f"PSD template set: {os.path.basename(p)}")
            elif low.endswith((".csv", ".txt")): self.import_file(p); self.show_page("roster")

    # ---------- size chart (built-in sizes + any custom ones the user saved) ----------
    def all_sizes(self):
        base = SIZES[:-1]  # every built-in size except the trailing "Custom" slot
        extra = [n for n in self.custom_sizes if n not in base]
        return base + extra + ["Custom"]

    def canon(self, size):
        s = (size or "").strip().lower()
        for n in self.all_sizes():
            if n.lower() == s: return n
        return SIZE_ALIAS_MAP.get(s)

    # ---------- roster ----------
    def parse_line(self, ln):
        ln = ln.strip()
        if not ln: return None
        try: p = [x.strip() for x in (ln.split("\t") if "\t" in ln else next(csv.reader([ln])))]
        except Exception: return None
        if not p or p[0].lower() in ("name", "player name"): return None
        if len(p) >= 3: return p[0], p[1], p[2]
        if len(p) == 2: return p[0], p[1], self.v["size"].get()
        return None

    def add_rows(self, items):
        for n, no, sz in items:
            self.rows.append(dict(id=self._next_id, name=n, no=no, size=sz, run="", export="", err="")); self._next_id += 1
        self.refresh_tree()
        try: self.tree.yview_moveto(1)
        except (AttributeError, tk.TclError): pass

    def add_player(self):
        n, no = self.v["name"].get().strip(), self.v["no"].get().strip()
        if not n: return
        self.add_rows([(n, no, self.v["size"].get())]); self.v["name"].set(""); self.v["no"].set("")

    def paste(self):
        try: text = self.clipboard_get()
        except tk.TclError: return
        items = [i for i in map(self.parse_line, text.splitlines()) if i]
        self.add_rows(items); self.say(f"Pasted {len(items)} player(s)")

    def import_file(self, p):
        try:
            with open(p, "rb") as f: raw = f.read()
        except OSError as e:
            return messagebox.showerror("Import", f"Could not open the file:\n{e}")
        text = raw.decode("latin-1")
        for enc in ("utf-8-sig", "cp1252"):  # Excel on Windows saves CSV as Windows-1252
            try: text = raw.decode(enc); break
            except UnicodeDecodeError: continue
        items = [i for i in map(self.parse_line, text.splitlines()) if i]
        self.add_rows(items); self.say(f"Imported {len(items)} player(s) from {os.path.basename(p)}")

    def import_csv(self):
        p = filedialog.askopenfilename(filetypes=[("CSV/Text", "*.csv *.txt")])
        if p: self.import_file(p)

    def export_csv(self):
        p = filedialog.asksaveasfilename(defaultextension=".csv", filetypes=[("CSV", "*.csv")])
        if p:
            try:
                with open(p, "w", newline="", encoding="utf-8-sig") as f:
                    w = csv.writer(f); w.writerow(["Name", "No", "Size"]); w.writerows((r["name"], r["no"], r["size"]) for r in self.rows)
            except OSError as e:
                messagebox.showerror("Export", f"Could not save the file:\n{e}")

    def del_selected(self):
        ids = {int(i) for i in self.tree.selection()}
        if ids: self.rows = [r for r in self.rows if r["id"] not in ids]; self.refresh_tree()

    def dup_selected(self):
        ids = {int(i) for i in self.tree.selection()}
        self.add_rows([(r["name"], r["no"], r["size"]) for r in self.rows if r["id"] in ids])

    def clear_all(self):
        if self.rows and messagebox.askyesno("Clear roster", f"Remove all {len(self.rows)} players?"):
            self.rows = []; self.refresh_tree()

    def ctx_menu(self, e):
        iid = self.tree.identify_row(e.y)
        if iid:
            if iid not in self.tree.selection(): self.tree.selection_set(iid)
            self.ctx.tk_popup(e.x_root, e.y_root)

    def issues(self):
        nos = Counter(r["no"].strip().lower() for r in self.rows if r["no"].strip())
        full = Counter((r["name"].strip().lower(), r["no"].strip().lower(), r["size"].strip().lower()) for r in self.rows)
        out = {}
        for r in self.rows:
            n, no, sz = r["name"].strip().lower(), r["no"].strip().lower(), r["size"].strip().lower()
            if self.canon(r["size"]) is None: out[r["id"]] = ("✘ Unknown size", "err")
            elif full[(n, no, sz)] > 1: out[r["id"]] = ("⚠ Exact duplicate", "warn")
            elif no and nos[no] > 1: out[r["id"]] = ("⚠ Duplicate number", "warn")
            elif not n: out[r["id"]] = ("⚠ Missing name", "warn")
        return out

    def row_status(self, r, iss):
        run = r["run"]
        if run: return run, "ok" if run.startswith("✔") else "err" if run.startswith("✘") else "busy" if run.startswith("Proc") else ""
        return iss.get(r["id"], ("Ready", ""))

    def _headings(self):
        for c, t in zip(("idx", "name", "no", "size", "status"), ("#", "Name", "No", "Size", "Status")):
            arrow = (" ▼" if self.sort_rev else " ▲") if c == self.sort_col else ""
            self.tree.heading(c, text=t + arrow, anchor="w" if c in ("name", "status") else "center", command=lambda c=c: self.sort_by(c))

    def sort_by(self, col):
        self.end_edit(True)
        self.sort_rev = not self.sort_rev if col == self.sort_col else False; self.sort_col = col
        iss = self.issues(); sizes = self.all_sizes()

        def key(r):
            if col == "idx": return (0, r["id"], "")
            if col == "no":
                s = r["no"].strip(); return (0, int(s), "") if s.isdigit() else (1, 0, s.lower())
            if col == "size":
                c = self.canon(r["size"]); return (0, sizes.index(c) if c else 99, "")
            if col == "status": return (0, 0, self.row_status(r, iss)[0])
            return (0, 0, r["name"].lower())
        self.rows.sort(key=key, reverse=self.sort_rev); self._headings(); self.refresh_tree()

    def refresh_tree(self):
        self._rj = None
        self.by_id = {r["id"]: r for r in self.rows}
        self._dash_soon()
        if not self._built("roster"): return
        t = self.tree
        sel = set(t.selection()); t.delete(*t.get_children())
        iss, q, warn, err = self.issues(), self.v["search"].get().strip().lower(), 0, 0
        for i, r in enumerate(self.rows):
            text, lvl = self.row_status(r, iss)
            if not r["run"]: warn += lvl == "warn"; err += lvl == "err"
            tags = ["odd" if i % 2 else "even", lvl]
            if q and q in f"{r['name']} {r['no']} {r['size']}".lower(): tags.append("hit")
            t.insert("", "end", iid=str(r["id"]), values=(i + 1, r["name"], r["no"], r["size"], text), tags=tuple(x for x in tags if x))
        t.selection_set([s for s in sel if t.exists(s)])
        card = P["card"]
        for w, txt, col in ((self.bd_total, f"{len(self.rows)} player{'s' * (len(self.rows) != 1)}", P["info"]),
                            (self.bd_warn, f"⚠ {warn} warning{'s' * (warn != 1)}", P["warn"] if warn else P["muted"]),
                            (self.bd_err, f"✘ {err} invalid", P["err"] if err else P["muted"])):
            w.config(text=txt, fg=col, bg=blend(col, card, 0.82))
        self.set_run_buttons()  # keeps "Retry Failed" in step with the table

    # ---------- inline editing ----------
    def edit_cell(self, e):
        t = self.tree
        if t.identify_region(e.x, e.y) != "cell": return
        key, iid = {"#2": "name", "#3": "no", "#4": "size"}.get(t.identify_column(e.x)), t.identify_row(e.y)
        if not key or not iid: return
        self.end_edit(True)
        bbox = t.bbox(iid, t.identify_column(e.x))
        if not bbox: return
        x, y, w, h = bbox
        row = self.by_id.get(int(iid))
        if row is None: return
        if key == "size":
            ed = ttk.Combobox(t, values=self.all_sizes(), state="readonly", font=(FONT, 10)); ed.set(row[key])
            ed.bind("<<ComboboxSelected>>", lambda ev: self.end_edit(True))
        else:
            ed = tk.Entry(t, bg=P["field"], fg=P["fg"], insertbackground=P["fg"], relief="flat", font=(FONT, 10), highlightthickness=2,
                          highlightbackground=P["acc"], highlightcolor=P["acc"])
            ed.insert(0, row[key]); ed.select_range(0, "end")
            ed.bind("<FocusOut>", lambda ev: self.after_idle(self.end_edit, True))
        ed.bind("<Return>", lambda ev: self.end_edit(True)); ed.bind("<Escape>", lambda ev: self.end_edit(False))
        ed.place(x=x, y=y, width=w, height=h); ed.focus_set(); self._ed = (ed, row, key)

    def end_edit(self, commit):
        if not self._ed: return
        ed, row, key = self._ed; self._ed = None
        try: val = ed.get().strip()
        except tk.TclError: val = None
        try: ed.destroy()
        except tk.TclError: pass
        if commit and val is not None and val != row[key]:
            row[key], row["run"] = val, ""; self.refresh_tree()

    # ---------- Photoshop ----------
    def _dlg(self, kind, title, msg):
        self.after(10, lambda: getattr(messagebox, kind)(title, msg))

    def validate(self):
        tpl = self.v["tpl"].get()
        if not os.path.isfile(tpl): return messagebox.showwarning("PSD", "Choose a PSD template first.")
        if self.running: return messagebox.showinfo("Validate PSD", "A batch is running - validate again when it finishes.")
        if not load_com(): return messagebox.showerror("Missing", "Install pywin32:  pip install pywin32")
        self.say("Validating PSD… (Photoshop may take a moment)")
        threading.Thread(target=self._validate_job, args=(tpl,), daemon=True).start()

    def _validate_job(self, tpl):  # runs off the UI thread so the window never freezes
        try:
            pythoncom.CoInitialize()
            try:
                ps = com_retry(wc.Dispatch, "Photoshop.Application")
                try: com_retry(setattr, ps, "DisplayDialogs", 3)  # no pop-ups that would keep Photoshop "busy"
                except Exception: pass
                doc = com_retry(ps.Open, tpl)
                try: names = com_retry(lambda: [l.Name for l in walk(doc)])
                finally:
                    try: doc.Close(2)
                    except Exception: pass
            finally:
                pythoncom.CoUninitialize()
        except Exception as e:
            return self.post(self._dlg, "showerror", "Validate PSD", f"Could not read the PSD in Photoshop:\n{e}")
        self.post(self._validate_done, tpl, names)

    def _validate_done(self, tpl, names):
        low = [n.lower().strip() for n in names]
        res = {"name": any(n in NAME_KEYS for n in low), "no": any(n in NUM_KEYS for n in low),
               "size": any(n in SIZE_KEYS for n in low), "logo": any("logo" in n for n in low)}
        try: mtime = os.path.getmtime(tpl)
        except OSError: mtime = 0
        self.psd_check = dict(res, tpl=tpl, mtime=mtime, layers=len(names))
        self._save_soon(); self._dash_soon(1)
        labels = (("Name layer", "name"), ("Number layer", "no"), ("Size layer", "size"), ("Logo layer(s)", "logo"))
        self._dlg("showinfo", "Validate PSD", "\n".join(f"{'✔' if res[k] else '✘'} {t}" for t, k in labels)
                  + f"\n\n{len(names)} layers scanned.")

    def _setup_ps(self, ps):
        saved = {}
        try: saved["DisplayDialogs"] = ps.DisplayDialogs; ps.DisplayDialogs = 3  # no pop-ups that would stall a batch
        except Exception: pass
        saved["RulerUnits"] = com_retry(lambda: ps.Preferences.RulerUnits); com_retry(setattr, ps.Preferences, "RulerUnits", 2)  # inches
        return saved

    def _restore_ps(self, ps, saved):
        if "DisplayDialogs" in saved:
            try: ps.DisplayDialogs = saved["DisplayDialogs"]
            except Exception: pass
        try: ps.Preferences.RulerUnits = saved["RulerUnits"]
        except Exception: pass

    # The render steps. Each Photoshop call goes through com_retry so a slow PC that answers "busy" just waits.
    @staticmethod
    def _fill(doc, tg, strict, vals):
        for key, val in vals:
            for ref in list(tg[key]):
                try:
                    lay = com_retry(layer_at, doc, *ref)
                    com_retry(setattr, lay.TextItem, "Contents", val)
                except Exception:
                    if strict: raise
                    tg[key].remove(ref)  # not a text layer: ignore it from now on

    @staticmethod
    def _resize(doc, tg, ow, oh, W, H, dpi):
        logos = []
        for ref in tg["logo"]:
            try: logos.append(com_retry(layer_at, doc, *ref))
            except Exception: pass
        com_retry(doc.ResizeImage, W, H, dpi, 4)  # bicubic
        for l in logos:  # undo distortion on logos
            try: com_retry(l.Resize, 100 * ow / W, 100 * oh / H, 5)
            except Exception: pass

    @staticmethod
    def _convert(doc, c):
        want = 3 if (c["mode"] == "CMYK" and c["fmt"] != "PNG") else 2  # Photoshop modes: 2 = RGB, 3 = CMYK
        try: cur = doc.Mode
        except Exception: cur = None
        if cur != want: com_retry(doc.ChangeMode, want)

    def _save_doc(self, doc, c, ctx, name, no, size, size_c):
        fmt = c["fmt"]
        fname = make_filename(c["naming"], c["garment"], name, no, size)
        ext = {"JPG": ".jpg", "PNG": ".png", "PDF": ".pdf"}[fmt]
        outdir = c["out"]
        if c.get("sort_size"):
            folder = re.sub(r'[\\/:*?"<>|]+', "", size_c).strip() or "Unsized"
            outdir = os.path.join(c["out"], folder)
            os.makedirs(outdir, exist_ok=True)
        path, i = os.path.join(outdir, fname + ext), 1
        while os.path.exists(path):
            path = os.path.join(outdir, f"{fname}_{i}{ext}"); i += 1
        opt = ctx.get("opt")
        if opt is None:  # created once per batch instead of once per file
            opt = wc.Dispatch({"JPG": "Photoshop.JPEGSaveOptions", "PNG": "Photoshop.PNGSaveOptions", "PDF": "Photoshop.PDFSaveOptions"}[fmt])
            if fmt == "JPG": opt.Quality = 12
            ctx["opt"] = opt
        com_retry(doc.SaveAs, path, opt, True)
        return path

    def _prep_master(self, ps, ctx, c):  # template opened once for the whole batch
        if ctx["master"] is None:
            m = com_retry(ps.Open, c["tpl"])
            try: ow, oh, tg = m.Width, m.Height, classify(com_retry(scan_layers, m))
            except Exception:
                try: m.Close(2)
                except Exception: pass
                raise
            ctx.update(master=m, ow=ow, oh=oh, tg=tg)

    def _size_doc(self, ps, ctx, c, size_c, W, H):
        """Turbo: one copy of the template per size, already resized, logo-corrected and colour-converted.
        The roster is sorted by size, so only one of these is open at a time (light on memory)."""
        if ctx["sz_key"] == size_c and ctx["sz_doc"] is not None: return ctx["sz_doc"]
        self._close_size_doc(ctx)
        self._prep_master(ps, ctx, c)
        d = com_retry(ctx["master"].Duplicate)
        try:
            self._resize(d, ctx["tg"], ctx["ow"], ctx["oh"], W, H, c["dpi"])
            self._convert(d, c)
        except Exception:
            try: d.Close(2)
            except Exception: pass
            raise
        ctx.update(sz_key=size_c, sz_doc=d)
        return d

    @staticmethod
    def _close_size_doc(ctx):
        d = ctx.get("sz_doc")
        ctx["sz_doc"] = ctx["sz_key"] = None
        if d is not None:
            try: d.Close(2)
            except Exception: pass

    def _slow(self, ps, c, ctx, vals, name, no, size, size_c, W, H):  # classic method: open the PSD for every player
        doc = com_retry(ps.Open, c["tpl"])
        try:
            ow, oh = doc.Width, doc.Height
            tg = classify(com_retry(scan_layers, doc))
            self._fill(doc, tg, False, vals)
            self._resize(doc, tg, ow, oh, W, H, c["dpi"])
            self._convert(doc, c)
            return self._save_doc(doc, c, ctx, name, no, size, size_c)
        finally:
            try: doc.Close(2)  # never save changes to the template
            except Exception: pass

    def process(self, ps, row, c, ctx):
        name, no, size, size_c = row
        fix = CASE_FIX.get(c["case"])
        if fix: name = fix(name)
        W, H = c["dims"][size_c]
        vals = (("name", name), ("no", no), ("size", size))
        fast_err = None
        if ctx["fast"]:
            doc = None
            try:
                base = None
                if ctx["turbo"]:
                    try: base = self._size_doc(ps, ctx, c, size_c, W, H)
                    except Exception as e:
                        ctx["turbo"] = False; self._close_size_doc(ctx)
                        self.say(f"Turbo switched off for this batch ({e}); using fast mode.")
                if base is not None:  # turbo: copy the ready-sized document, fill the text, save
                    doc = com_retry(base.Duplicate)
                    self._fill(doc, ctx["tg"], ctx["probed"], vals)
                else:  # fast: copy the template, fill, resize, convert, save
                    self._prep_master(ps, ctx, c)
                    doc = com_retry(ctx["master"].Duplicate)
                    self._fill(doc, ctx["tg"], ctx["probed"], vals)
                    self._resize(doc, ctx["tg"], ctx["ow"], ctx["oh"], W, H, c["dpi"])
                    self._convert(doc, c)
                path = self._save_doc(doc, c, ctx, name, no, size, size_c)
                ctx["probed"] = True
                return path
            except Exception as e:
                fast_err = e
            finally:
                if doc is not None:
                    try: doc.Close(2)
                    except Exception: pass
        path = self._slow(ps, c, ctx, vals, name, no, size, size_c, W, H)  # (a genuine error, e.g. disk full, is raised from here)
        if fast_err is not None:
            ctx["fast"] = ctx["turbo"] = False; self._close_size_doc(ctx)
            self.say(f"Fast mode switched off for this batch ({fast_err}); using the normal method.")
        return path

    # ---------- batch control ----------
    def retry_failed(self):
        self.start(retry=True)

    def start(self, retry=False):
        if self.running: return
        self.end_edit(True)
        if not load_com(): return messagebox.showerror("Missing", "Install pywin32:  pip install pywin32")
        if not self.rows: return messagebox.showwarning("Roster", "Roster is empty. Add players on the Roster page.")
        if not os.path.isfile(self.v["tpl"].get()) or not os.path.isdir(self.v["out"].get()):
            self.show_page("setup"); return messagebox.showwarning("Setup", "Select a valid PSD template and output folder.")
        iss = self.issues()
        bad = [r for r in self.rows if iss.get(r["id"], ("", ""))[1] == "err"]
        if bad:
            self.show_page("roster"); self.tree.selection_set([str(r["id"]) for r in bad]); self.tree.see(str(bad[0]["id"]))
            return messagebox.showwarning("Size", f"Unknown size: {bad[0]['size']}")
        warns = [r for r in self.rows if iss.get(r["id"], ("", ""))[1] == "warn"]
        if warns and not retry and not messagebox.askyesno("Check roster", f"{len(warns)} row(s) have warnings (duplicates or missing names).\n\nStart the batch anyway?"):
            self.show_page("roster"); self.tree.selection_set([str(r["id"]) for r in warns]); return
        todo = [r for r in self.rows if r["run"].startswith("✘")] if retry else list(self.rows)
        if not todo: return messagebox.showinfo("Retry failed", "There are no failed rows to retry.")
        dims = {}
        try:
            for s in {self.canon(r["size"]) for r in todo}:
                w, h = (float(x.get()) for x in self.dims[s])
                if w <= 0 or h <= 0: raise ValueError
                dims[s] = (w, h)
            dpi = int(self.v["dpi"].get())
        except ValueError:
            self.show_page("sizes"); return messagebox.showwarning("Size dimensions", "Check the width / height values for the sizes used in your roster.")
        cfg = dict(tpl=self.v["tpl"].get(), out=self.v["out"].get(), garment=self.v["garment"].get(), fmt=self.v["fmt"].get(),
                   mode=self.v["mode"].get(), dpi=dpi, naming=self.v["naming"].get(), case=self.v["case"].get(), dims=dims,
                   fast=bool(self.fast.get()), turbo=bool(self.turbo.get()), sort_size=bool(self.sort_size.get()),
                   size_order=self.all_sizes())
        jobs = [(r["id"], r["name"], r["no"], r["size"], self.canon(r["size"])) for r in todo]
        todo_ids = {r["id"] for r in todo}
        for r in self.rows:
            if r["id"] in todo_ids: r["run"], r["export"], r["err"] = "Queued", "", ""
            elif not retry: r["run"] = ""
        self.cancel_ev.clear(); self.pause_ev.set(); self.running, self.paused = True, False
        self.prog_val, self.prog_max = 0, len(jobs); self.status_text = "Starting…"
        self.met_vals = {k: "0" for k in self.met_vals}; self.met_vals["Total"] = str(len(jobs))
        self._apply_state()
        self.worker_thread = threading.Thread(target=self.worker, args=(jobs, cfg), daemon=True)
        self.worker_thread.start()

    def worker(self, jobs, cfg):  # background thread: talks to Photoshop, reports through self.post()
        ok = bad = 0; t0 = time.time(); n = len(jobs)
        prev_every = 1 if n <= 20 else 5  # bigger batches redraw the live preview less often
        if cfg["fast"]:  # same sizes back to back -> each size is prepared once (turbo) and stays warm in Photoshop
            order = {s: i for i, s in enumerate(cfg["size_order"])}
            jobs = sorted(jobs, key=lambda j: order.get(j[4], 999))
        ctx = dict(master=None, fast=cfg["fast"], turbo=cfg["fast"] and cfg["turbo"], probed=False, sz_key=None, sz_doc=None, opt=None)
        ps = saved = None; com = False
        try:
            pythoncom.CoInitialize(); com = True
            ps = com_retry(wc.Dispatch, "Photoshop.Application"); saved = self._setup_ps(ps)
            self.say(f"Batch started: {n} item(s)" + ("  ·  fast mode" if ctx["fast"] else "") + ("  ·  turbo" if ctx["turbo"] else ""))
            for i, (rid, name, no, size, size_c) in enumerate(jobs, 1):
                self.pause_ev.wait()
                if self.cancel_ev.is_set(): self.say("Cancelled."); break
                self.post(self.set_run, rid, "Processing…")
                try:
                    self.last_export = self.process(ps, (name, no, size, size_c), cfg, ctx); ok += 1
                    self.say(f"✔ {os.path.basename(self.last_export)}")
                    self.post(self.set_run, rid, "✔ Done", self.last_export, "")
                    if i == n or i % prev_every == 0: self.post(self.show_preview)
                except Exception as e:
                    bad += 1; self.say(f"✘ {name} #{no}: {e}"); self.post(self.set_run, rid, "✘ Failed", "", str(e))
                self.post(self.update_metrics, i, n, ok, bad, time.time() - t0)
        except Exception as e:
            self.say(f"Fatal: {e}")
        finally:
            self._close_size_doc(ctx)
            if ctx["master"] is not None:
                try: ctx["master"].Close(2)
                except Exception: pass
            ctx["opt"] = None
            if saved is not None: self._restore_ps(ps, saved)
            ps = None
            if com:
                try: pythoncom.CoUninitialize()
                except Exception: pass
        self.post(self.finish, ok, bad, time.time() - t0)

    def set_run(self, rid, text, export="", err=""):  # updates ONE table row instead of rebuilding the whole table
        r = self.by_id.get(rid)
        if r is None: return
        r["run"] = text
        if export: r["export"] = export
        if err: r["err"] = err
        self._dash_soon()
        if not self._built("roster"): return
        t, iid = self.tree, str(rid)
        try:
            if not t.exists(iid): return
            i = t.index(iid); q = self.v["search"].get().strip().lower()
            tags = ["odd" if i % 2 else "even", self.row_status(r, {})[1]]
            if q and q in f"{r['name']} {r['no']} {r['size']}".lower(): tags.append("hit")
            t.item(iid, values=(i + 1, r["name"], r["no"], r["size"], text), tags=tuple(x for x in tags if x))
            if self.page == "roster": t.see(iid)
        except tk.TclError: pass

    def update_metrics(self, i, n, ok, bad, el):
        self.prog_val, self.prog_max, self.status_text = i, n, f"Processing {i}/{n}"
        self.met_vals = dict(zip(self.met_vals, [str(n), str(ok), str(bad), fmt_dur(el),
                                                 fmt_dur(el / i * (n - i)) if i else "0", f"{i / el * 60:.1f}/min" if el else "0"]))
        self._dash_soon()
        if not self._built("run"): return
        try:
            self.prog.config(maximum=n, value=i); self.status.config(text=self.status_text)
            for k, val in self.met_vals.items(): self.met[k].config(text=val)
        except tk.TclError: pass

    def set_run_buttons(self):
        if not self._built("run"): return
        failed = not self.running and any(r["run"].startswith("✘") for r in self.rows)
        for b, flag in ((self.b_start, not self.running), (self.b_pause, self.running and not self.paused),
                        (self.b_resume, self.running and self.paused), (self.b_cancel, self.running), (self.b_retry, failed)):
            b.set_enabled(flag)

    def _set_status(self, text):
        self.status_text = text
        if self._built("run"):
            try: self.status.config(text=text)
            except tk.TclError: pass

    def finish(self, ok=0, bad=0, el=0.0):
        cancelled = self.cancel_ev.is_set()
        self.running = self.paused = False
        for r in self.rows:
            if r["run"] in ("Queued", "Processing…"): r["run"] = ""
        self._set_status(("Cancelled." if cancelled else "Done.") + f"  {ok} ok, {bad} failed")
        self.set_run_buttons(); self.refresh_tree(); self.show_preview()
        self.say(f"Finished: {ok} done, {bad} failed in {fmt_dur(el)}")
        if not cancelled:
            self._play_finish_sound()
            self._save_report(ok, bad, el)
            if self.notify.get():
                self._flash_taskbar()
                self._toast(APP_NAME, f"Batch finished: {ok} done, {bad} failed in {fmt_dur(el)}.")
        if self.shutdown.get() and not cancelled:
            try:
                subprocess.run(["shutdown", "/s", "/t", "60"], creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
                self.say("PC will shut down in 60s (run 'shutdown /a' to abort).")
            except Exception as e:
                self.say(f"Could not schedule shutdown: {e}")
        self.check_ps_once()

    def check_ps_once(self):
        if not self._ps_busy:
            self._ps_busy = True
            threading.Thread(target=self._ps_probe, daemon=True).start()

    def _play_finish_sound(self):  # a quick two-tone "pop" instead of one flat beep; "Sound" turns it off
        if not (winsound and self.sound.get()): return

        def go():
            try: winsound.Beep(1046, 90); winsound.Beep(1568, 110)
            except Exception:
                try: winsound.MessageBeep(0x40)
                except Exception: pass
        threading.Thread(target=go, daemon=True).start()

    def _flash_taskbar(self):  # flashes the taskbar button so a finished batch gets noticed from another window
        try:
            import ctypes
            ctypes.windll.user32.FlashWindow(int(self.frame(), 16), True)
        except Exception:
            pass

    def _toast(self, title, msg):  # small in-app pop-up in the corner of the screen, auto-dismisses
        try:
            top = tk.Toplevel(self); top.overrideredirect(True); top.attributes("-topmost", True)
            w, h = px(330), px(80)
            x = self.winfo_screenwidth() - w - 24; y = self.winfo_screenheight() - h - 60
            top.geometry(f"{w}x{h}+{x}+{y}"); top.configure(bg=P["card"], highlightthickness=2, highlightbackground=P["acc"])
            tk.Label(top, text=title, bg=P["card"], fg=P["acc_text"], font=(FONT, 10, "bold"), anchor="w").pack(fill="x", padx=14, pady=(10, 0))
            tk.Label(top, text=msg, bg=P["card"], fg=P["fg"], font=(FONT, 9), anchor="w", justify="left",
                     wraplength=w - 28).pack(fill="x", padx=14, pady=(2, 10))
            top.bind("<Button-1>", lambda e: top.destroy()); top.after(4500, lambda: top.winfo_exists() and top.destroy())
        except Exception:
            pass

    def _save_report(self, ok, bad, el):  # "Save Report": a CSV summary dropped in the output folder
        if not self.report.get(): return
        outdir = self.v["out"].get()
        if not os.path.isdir(outdir): return
        path = os.path.join(outdir, "Batch_Report_" + time.strftime("%Y%m%d_%H%M%S") + ".csv")
        try:
            with open(path, "w", newline="", encoding="utf-8-sig") as f:
                w = csv.writer(f)
                w.writerow(["Batch finished", time.strftime("%Y-%m-%d %H:%M:%S"), f"{ok} succeeded", f"{bad} failed", fmt_dur(el)])
                w.writerow([])
                w.writerow(["Name", "No", "Size", "Result", "Export file", "Details"])
                for r in self.rows:
                    w.writerow([r["name"], r["no"], r["size"], r["run"], os.path.basename(r.get("export") or ""), r.get("err", "")])
            self.say(f"Report saved: {os.path.basename(path)}")
        except Exception as e:
            self.say(f"Could not save report: {e}")

    def pause(self):
        self.pause_ev.clear(); self.paused = True; self._set_status("Paused"); self.set_run_buttons()

    def resume(self):
        self.pause_ev.set(); self.paused = False; self._set_status(f"Processing {self.prog_val}/{self.prog_max}"); self.set_run_buttons()

    def cancel(self):
        self.cancel_ev.set(); self.pause_ev.set(); self.paused = False; self.set_run_buttons()

    # ---------- preview (thumbnail is made in a background thread) ----------
    def show_preview(self):
        if not self._built("run"): return
        p, w = self.last_export, self.prev
        if not p: return
        if p == self._img_path and self._img is not None:
            w.config(image=self._img, text="", width=0, height=0)
        elif p.lower().endswith((".jpg", ".png")):
            if not self._pv_busy:
                self._pv_busy = True
                threading.Thread(target=self._preview_job, args=(p,), daemon=True).start()
        else:
            w.config(image="", text=os.path.basename(p), width=30, height=7)

    def _preview_job(self, path):
        im = None
        try:
            if load_pil():
                im = Image.open(path)
                try: im.draft("RGB", (px(500), px(300)))  # JPEG: decode at reduced size = much faster
                except Exception: pass
                im = im.convert("RGB"); im.thumbnail((px(250), px(150)))
        except Exception:
            im = None
        self.post(self._thumb_ready, im, path)

    def _thumb_ready(self, im, path):
        self._pv_busy = False
        if im is not None and self._built("run"):
            self._img = ImageTk.PhotoImage(im); self._img_path = path
            self.prev.config(image=self._img, text="", width=0, height=0)
        if self.last_export and self.last_export != path: self.show_preview()  # a newer export arrived meanwhile

    def on_close(self):
        if self.running:
            if not messagebox.askyesno("Batch running", "A batch is still running.\n\nCancel it and exit?"): return
            self.cancel()
            if self.worker_thread is not None: self.worker_thread.join(5)
        self._save(); self.destroy()

    def open_out(self):
        if os.path.isdir(self.v["out"].get()) and hasattr(os, "startfile"): os.startfile(self.v["out"].get())

    def view_last(self):
        if self.last_export and os.path.exists(self.last_export) and hasattr(os, "startfile"): os.startfile(self.last_export)


def main():
    try:
        App().mainloop()
    except Exception:
        txt = traceback.format_exc()
        try:
            with open(CRASH_LOG, "a", encoding="utf-8") as f: f.write(time.strftime("%Y-%m-%d %H:%M:%S ") + txt + "\n")
        except OSError:
            pass
        try:
            r = tk.Tk(); r.withdraw()
            messagebox.showerror(APP_NAME, "The app could not start.\n\n" + txt[-700:] + "\nDetails saved to:\n" + CRASH_LOG)
            r.destroy()
        except Exception:
            pass


if __name__ == "__main__":
    main()
