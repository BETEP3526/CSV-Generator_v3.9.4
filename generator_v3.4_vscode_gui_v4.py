import csv
import os
import sys
import re
import json
import queue
import threading
from datetime import datetime
import tkinter as tk
import tkinter.font as tkfont
from tkinter import ttk, filedialog
from openpyxl import load_workbook

VERSION = "3.9.4"
APP_NAME = "ТСД Генератор заданий"

if getattr(sys, 'frozen', False):
    SCRIPT_DIR = os.path.dirname(sys.executable)
else:
    SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

BASE_DIR = os.path.join(SCRIPT_DIR, 'data_base')
BASE_FILE = os.path.join(BASE_DIR, 'base_full.xlsx')
OUTPUT_DIR = os.path.join(SCRIPT_DIR, 'CSV-задания')
LOG_DIR = os.path.join(SCRIPT_DIR, 'logs')
SETTINGS_FILE = os.path.join(SCRIPT_DIR, 'settings.json')

os.makedirs(OUTPUT_DIR, exist_ok=True)
os.makedirs(LOG_DIR, exist_ok=True)

# ============================================================
# ТЕМЫ ОФОРМЛЕНИЯ
# ============================================================

THEMES = {
    "vscode": {
        "label": "VS Code",
        "bg": "#1e1e1e", "sidebar": "#252526", "header": "#333333",
        "input": "#3c3c3c", "border": "#474747", "fg": "#d4d4d4",
        "muted": "#858585", "accent": "#0e639c", "accent_h": "#1177bb",
        "accent_fg": "#ffffff", "success": "#4ec9b0", "warn": "#cca700",
        "error": "#f48771", "blue": "#569cd6", "term_bg": "#181818",
        "term_fg": "#d4d4d4", "status": "#007acc", "status_fg": "#ffffff",
        "base_box": "#04d127", "header_fg": "#d4d4d4", "term_muted": "#858585",
        "header_ok": "#4ec9b0", "header_warn": "#cca700", "header_err": "#f48771",
        "header_ver": "#569cd6",
        "term_ok": "#4ec9b0", "term_warn": "#cca700", "term_err": "#f48771",
        "term_accent": "#569cd6",
        "font_ui": ("Segoe UI", 10), "font_title": ("Segoe UI", 13, "bold"),
        "btn_pady": 7, "header_h": 48,
    },
    "industrial": {
        "label": "Цех",
        "bg": "#1a1c16", "sidebar": "#23261c", "header": "#2c301f",
        "input": "#333828", "border": "#4a5138", "fg": "#e6e2d3",
        "muted": "#a8a48f", "accent": "#d0891a", "accent_h": "#e09a2e",
        "accent_fg": "#1a1408", "success": "#c6d36a", "warn": "#e0b84a",
        "error": "#e07a5a", "blue": "#d4c48a", "term_bg": "#12140f",
        "term_fg": "#e6e2d3", "status": "#3d432c", "status_fg": "#f0e6c8",
        "base_box": "#d0891a", "header_fg": "#f0e6c8", "term_muted": "#a8a48f",
        "header_ok": "#c6d36a", "header_warn": "#e0b84a", "header_err": "#e07a5a",
        "header_ver": "#d4c48a",
        "term_ok": "#c6d36a", "term_warn": "#e0b84a", "term_err": "#e07a5a",
        "term_accent": "#d4c48a",
        "font_ui": ("Segoe UI", 10), "font_title": ("Segoe UI", 13, "bold"),
        "btn_pady": 7, "header_h": 48,
    },
    "nordic": {
        "label": "Скандинавия",
        "bg": "#eef1f4", "sidebar": "#f7f8fa", "header": "#2f3b4a",
        "input": "#ffffff", "border": "#cfd6de", "fg": "#243140",
        "muted": "#667484", "accent": "#3d6b8c", "accent_h": "#4a7d9f",
        "accent_fg": "#ffffff", "success": "#2f6f5e", "warn": "#9a6b12",
        "error": "#b42318", "blue": "#3d6b8c", "term_bg": "#243140",
        "term_fg": "#e8eef3", "status": "#2f3b4a", "status_fg": "#f4f7fa",
        "base_box": "#3d6b8c", "header_fg": "#f4f7fa", "term_muted": "#9aabba",
        "header_ok": "#8fd4b8", "header_warn": "#e0c36a", "header_err": "#f0a090",
        "header_ver": "#8fb8d4",
        "term_ok": "#8fd4b8", "term_warn": "#e0c36a", "term_err": "#f0a090",
        "term_accent": "#8fb8d4",
        "font_ui": ("Segoe UI", 10), "font_title": ("Segoe UI", 13, "bold"),
        "btn_pady": 7, "header_h": 50,
    },
    "floral": {
        "label": "Цветочный",
        "bg": "#fff6f8", "sidebar": "#fffafb", "header": "#c45c7a",
        "input": "#fdecef", "border": "#efc5d0", "fg": "#4a2a34",
        "muted": "#8a5a68", "accent": "#c45c7a", "accent_h": "#d46d8a",
        "accent_fg": "#ffffff", "success": "#3d8b6e", "warn": "#b8860b",
        "error": "#c0392b", "blue": "#8a4a6a", "term_bg": "#3a2430",
        "term_fg": "#f8e8ee", "status": "#c45c7a", "status_fg": "#ffffff",
        "base_box": "#3d8b6e", "header_fg": "#ffffff", "term_muted": "#c4a0ae",
        "header_ok": "#d8ffe8", "header_warn": "#ffe7a3", "header_err": "#ffe0dc",
        "header_ver": "#ffe8ef",
        "term_ok": "#8fd4b8", "term_warn": "#e0c36a", "term_err": "#f0a0a0",
        "term_accent": "#e8b4c4",
        "font_ui": ("Segoe UI", 10), "font_title": ("Georgia", 14, "bold"),
        "btn_pady": 8, "header_h": 54,
    },
}

THEME_ORDER = ("vscode", "industrial", "nordic", "floral")
THEME_LABELS = [THEMES[k]["label"] for k in THEME_ORDER]
THEME_BY_LABEL = {THEMES[k]["label"]: k for k in THEME_ORDER}

C_BG = C_SIDEBAR = C_HEADER = C_INPUT = C_BORDER = C_FG = C_FG_MUTED = ""
C_ACCENT = C_ACCENT_H = C_ACCENT_FG = C_SUCCESS = C_WARN = C_ERROR = ""
C_BLUE = C_TERM_BG = C_TERM_FG = C_TERM_MUTED = C_STATUS = C_STATUS_FG = C_BASE_BOX = ""
C_HEADER_FG = C_HEADER_OK = C_HEADER_WARN = C_HEADER_ERR = C_HEADER_VER = ""
C_TERM_OK = C_TERM_WARN = C_TERM_ERR = C_TERM_ACCENT = ""
FONT_UI = FONT_UI_B = FONT_TITLE = FONT_SMALL = FONT_MONO = None
THEME_BTN_PADY = 7
THEME_HEADER_H = 48


def normalize_theme(theme_id):
    return theme_id if theme_id in THEMES else "vscode"


def normalize_article_mode(mode):
    return mode if mode in ('auto', 'all', 'partial', 'none') else 'auto'


def normalize_address_mode(mode):
    return mode if mode in ('auto', 'on', 'off') else 'auto'


def normalize_sort_mode(mode):
    return mode if mode in ('address', 'article', 'name', 'none') else 'article'


def normalize_address_separator(sep):
    s = '' if sep is None else str(sep)
    return s if s else '-'


def apply_palette(theme_id):
    global C_BG, C_SIDEBAR, C_HEADER, C_INPUT, C_BORDER, C_FG, C_FG_MUTED
    global C_ACCENT, C_ACCENT_H, C_ACCENT_FG, C_SUCCESS, C_WARN, C_ERROR
    global C_BLUE, C_TERM_BG, C_TERM_FG, C_TERM_MUTED, C_STATUS, C_STATUS_FG, C_BASE_BOX
    global C_HEADER_FG, C_HEADER_OK, C_HEADER_WARN, C_HEADER_ERR, C_HEADER_VER
    global C_TERM_OK, C_TERM_WARN, C_TERM_ERR, C_TERM_ACCENT
    global FONT_UI, FONT_UI_B, FONT_TITLE, FONT_SMALL, FONT_MONO
    global THEME_BTN_PADY, THEME_HEADER_H

    t = THEMES[normalize_theme(theme_id)]
    C_BG = t["bg"]
    C_SIDEBAR = t["sidebar"]
    C_HEADER = t["header"]
    C_INPUT = t["input"]
    C_BORDER = t["border"]
    C_FG = t["fg"]
    C_FG_MUTED = t["muted"]
    C_ACCENT = t["accent"]
    C_ACCENT_H = t["accent_h"]
    C_ACCENT_FG = t["accent_fg"]
    C_SUCCESS = t["success"]
    C_WARN = t["warn"]
    C_ERROR = t["error"]
    C_BLUE = t["blue"]
    C_TERM_BG = t["term_bg"]
    C_TERM_FG = t["term_fg"]
    C_TERM_MUTED = t["term_muted"]
    C_STATUS = t["status"]
    C_STATUS_FG = t["status_fg"]
    C_BASE_BOX = t["base_box"]
    C_HEADER_FG = t["header_fg"]
    C_HEADER_OK = t["header_ok"]
    C_HEADER_WARN = t["header_warn"]
    C_HEADER_ERR = t["header_err"]
    C_HEADER_VER = t["header_ver"]
    C_TERM_OK = t["term_ok"]
    C_TERM_WARN = t["term_warn"]
    C_TERM_ERR = t["term_err"]
    C_TERM_ACCENT = t["term_accent"]
    FONT_UI = t["font_ui"]
    FONT_UI_B = (t["font_ui"][0], t["font_ui"][1], "bold")
    FONT_TITLE = t["font_title"]
    FONT_SMALL = (t["font_ui"][0], 9)
    FONT_MONO = ("Consolas", 10)
    THEME_BTN_PADY = t["btn_pady"]
    THEME_HEADER_H = t["header_h"]


apply_palette("vscode")


def _hex_rgb(color):
    h = color.lstrip('#')
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def _rgb_hex(rgb):
    return '#{:02x}{:02x}{:02x}'.format(*[max(0, min(255, int(c))) for c in rgb])


def _mix(c1, c2, t):
    a, b = _hex_rgb(c1), _hex_rgb(c2)
    return _rgb_hex(tuple(a[i] + (b[i] - a[i]) * t for i in range(3)))


def _is_dark(color):
    r, g, b = _hex_rgb(color)
    return (0.2126 * r + 0.7152 * g + 0.0722 * b) < 150


def hover_color(base):
    return _mix(base, '#ffffff', 0.14) if _is_dark(base) else _mix(base, '#000000', 0.07)


def press_color(base):
    return _mix(base, '#000000', 0.16 if _is_dark(base) else 0.12)


def _rel_luma(color):
    def _chan(c):
        c = c / 255.0
        return c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4
    r, g, b = _hex_rgb(color)
    return 0.2126 * _chan(r) + 0.7152 * _chan(g) + 0.0722 * _chan(b)


def _contrast(c1, c2):
    l1, l2 = _rel_luma(c1), _rel_luma(c2)
    lighter, darker = max(l1, l2), min(l1, l2)
    return (lighter + 0.05) / (darker + 0.05)


def _readable_on(bg, preferred):
    if _contrast(preferred, bg) >= 3.0:
        return preferred
    return '#ffffff' if _is_dark(bg) else '#1a1a1a'


def _round_rect(canvas, x1, y1, x2, y2, r, **kwargs):
    r = max(0, min(r, (x2 - x1) / 2, (y2 - y1) / 2))
    canvas.create_arc(x1, y1, x1 + 2 * r, y1 + 2 * r, start=90, extent=90, style='pieslice', **kwargs)
    canvas.create_arc(x2 - 2 * r, y1, x2, y1 + 2 * r, start=0, extent=90, style='pieslice', **kwargs)
    canvas.create_arc(x1, y2 - 2 * r, x1 + 2 * r, y2, start=180, extent=90, style='pieslice', **kwargs)
    canvas.create_arc(x2 - 2 * r, y2 - 2 * r, x2, y2, start=270, extent=90, style='pieslice', **kwargs)
    canvas.create_rectangle(x1 + r, y1, x2 - r, y2, **kwargs)
    canvas.create_rectangle(x1, y1 + r, x2, y2 - r, **kwargs)


def _draw_round_button(canvas, w, h, r, fill, outline, border=1):
    if border and outline and outline != fill:
        _round_rect(canvas, 1, 1, w - 2, h - 2, r, fill=outline, outline=outline)
        inner_r = max(0, r - border)
        _round_rect(canvas, 1 + border, 1 + border, w - 2 - border, h - 2 - border,
                    inner_r, fill=fill, outline=fill)
    else:
        _round_rect(canvas, 1, 1, w - 2, h - 2, r, fill=fill, outline=fill)


class UiButton(tk.Canvas):
    def __init__(self, parent, text, command, kind='secondary', compact=False):
        self._parent_bg = parent.cget('bg')
        self._text = text
        self._command = command
        self._kind = kind
        self._compact = compact
        self._state = 'normal'
        self._hover = False
        self._pressed = False
        self._font = FONT_SMALL if compact else (FONT_UI_B if kind == 'primary' else FONT_UI)
        self._radius = 6 if not compact else 5
        self._height = 28 if compact else 34
        pad_x = 12 if compact else 16
        width = tkfont.Font(font=self._font).measure(text) + pad_x * 2
        super().__init__(parent, width=width, height=self._height,
                         bg=self._parent_bg, highlightthickness=0, bd=0, cursor='hand2')
        self.bind('<Enter>', self._on_enter)
        self.bind('<Leave>', self._on_leave)
        self.bind('<ButtonPress-1>', self._on_press)
        self.bind('<ButtonRelease-1>', self._on_release)
        self.bind('<Configure>', lambda _e: self._redraw())
        self._redraw()

    def configure(self, cnf=None, **kwargs):
        if cnf:
            kwargs.update(cnf)
        changed = False
        if 'state' in kwargs:
            self._state = kwargs.pop('state')
            changed = True
        if 'text' in kwargs:
            self._text = kwargs.pop('text')
            pad_x = 12 if self._compact else 16
            width = tkfont.Font(font=self._font).measure(self._text) + pad_x * 2
            super().configure(width=width)
            changed = True
        if kwargs:
            super().configure(**kwargs)
        if changed:
            self._redraw()

    config = configure

    def _palette(self):
        if self._kind == 'primary':
            fill, fg, outline = C_ACCENT, C_ACCENT_FG, C_ACCENT
        elif self._kind == 'ghost':
            fill, fg, outline = self._parent_bg, C_FG, C_BORDER
        else:
            fill, fg, outline = C_INPUT, C_FG, C_BORDER
        if self._state == 'disabled':
            fill = _mix(fill, self._parent_bg, 0.45)
            fg = C_FG_MUTED
            outline = _mix(outline, self._parent_bg, 0.4)
        elif self._pressed:
            fill = press_color(fill if self._kind != 'ghost' else C_INPUT)
            if self._kind == 'ghost':
                outline = C_BORDER
        elif self._hover:
            if self._kind == 'primary':
                fill = C_ACCENT_H
            else:
                fill = hover_color(fill if self._kind != 'ghost' else _mix(self._parent_bg, C_INPUT, 0.85))
        return fill, fg, outline

    def _redraw(self):
        self.delete('all')
        w = max(self.winfo_width(), 2)
        h = max(self.winfo_height(), 2)
        fill, fg, outline = self._palette()
        use_border = self._kind != 'primary' or self._state == 'disabled'
        _draw_round_button(self, w, h, self._radius, fill, outline, border=1 if use_border else 0)
        self.create_text(w / 2, h / 2 + (1 if self._pressed and self._state != 'disabled' else 0),
                         text=self._text, fill=fg, font=self._font)
        self.configure(cursor='arrow' if self._state == 'disabled' else 'hand2')

    def _on_enter(self, _event):
        if self._state == 'disabled':
            return
        self._hover = True
        self._redraw()

    def _on_leave(self, _event):
        self._hover = False
        self._pressed = False
        self._redraw()

    def _on_press(self, _event):
        if self._state == 'disabled':
            return
        self._pressed = True
        self._redraw()

    def _on_release(self, event):
        if self._state == 'disabled':
            return
        was_pressed = self._pressed
        self._pressed = False
        self._redraw()
        if was_pressed and 0 <= event.x <= self.winfo_width() and 0 <= event.y <= self.winfo_height():
            if self._command:
                self._command()


class ThemeSwitch(tk.Canvas):
    def __init__(self, parent, current_id, command):
        self._command = command
        self._current = current_id
        self._hover = None
        self._height = 28
        font = tkfont.Font(font=FONT_SMALL)
        self._seg_ws = [max(72, font.measure(THEMES[k]['label']) + 24) for k in THEME_ORDER]
        width = sum(self._seg_ws) + 8
        super().__init__(parent, width=width, height=self._height,
                         bg=C_HEADER, highlightthickness=0, bd=0, cursor='hand2')
        self.bind('<Motion>', self._on_motion)
        self.bind('<Leave>', self._on_leave)
        self.bind('<Button-1>', self._on_click)
        self._redraw()

    def _track(self):
        return _mix(C_HEADER, '#000000' if _is_dark(C_HEADER) else '#ffffff', 0.22)

    def _selected_colors(self):
        fill = C_ACCENT
        if _contrast(fill, C_HEADER) < 1.45 or _contrast(fill, self._track()) < 1.35:
            fill = _mix(C_ACCENT, '#ffffff' if _is_dark(C_HEADER) else '#000000', 0.28)
        return fill, _readable_on(fill, C_ACCENT_FG)

    def _seg_bounds(self, index):
        x1 = 4 + sum(self._seg_ws[:index])
        return x1, x1 + self._seg_ws[index]

    def _redraw(self):
        self.delete('all')
        w, h = sum(self._seg_ws) + 8, self._height
        track = self._track()
        _round_rect(self, 0, 0, w, h, 8, fill=track, outline=track)
        idle_fg = _readable_on(track, C_HEADER_FG)
        for i, theme_id in enumerate(THEME_ORDER):
            x1, x2 = self._seg_bounds(i)
            selected = theme_id == self._current
            hovered = self._hover == i
            if selected:
                fill, fg = self._selected_colors()
            elif hovered:
                fill = hover_color(track)
                fg = idle_fg
            else:
                fill = track
                fg = idle_fg
            if selected or hovered:
                _round_rect(self, x1, 3, x2, h - 3, 6, fill=fill, outline=fill)
            self.create_text((x1 + x2) / 2, h / 2, text=THEMES[theme_id]['label'],
                             fill=fg, font=FONT_SMALL)

    def _index_at(self, x):
        for i in range(len(THEME_ORDER)):
            x1, x2 = self._seg_bounds(i)
            if x1 <= x < x2:
                return i
        return None

    def _on_motion(self, event):
        idx = self._index_at(event.x)
        if idx != self._hover:
            self._hover = idx
            self._redraw()

    def _on_leave(self, _event):
        self._hover = None
        self._redraw()

    def _on_click(self, event):
        idx = self._index_at(event.x)
        if idx is None:
            return
        theme_id = THEME_ORDER[idx]
        if theme_id != self._current:
            self._command(THEMES[theme_id]['label'])


SOURCE_LABELS = {
    'shk':  'ШК',
    'art':  'Артикул',
    'qty':  'Количество',
    'desc': 'Описание',
    'addr': 'Адрес',
}

ARTICLE_MODE_LABELS = {
    'auto':    'Автоопределение',
    'all':     'У всех есть артикулы',
    'partial': 'Не у всех есть артикулы',
    'none':    'Нет артикулов',
}
ARTICLE_MODE_BY_LABEL = {v: k for k, v in ARTICLE_MODE_LABELS.items()}

ADDRESS_MODE_LABELS = {
    'auto': 'Автоопределение',
    'on':   'Адреса есть',
    'off':  'Адресов нет',
}
ADDRESS_MODE_BY_LABEL = {v: k for k, v in ADDRESS_MODE_LABELS.items()}

SORT_MODE_LABELS = {
    'address': 'По адресам',
    'article': 'По артикулам',
    'name':    'По названию',
    'none':    'Без сортировки',
}
SORT_MODE_BY_LABEL = {v: k for k, v in SORT_MODE_LABELS.items()}

MISSING_ARTICLE_TOKENS = {'нет', 'none', '-', '—', '–', 'n/a', 'na'}

# ============================================================
# НАСТРОЙКИ
# ============================================================

DEFAULT_SETTINGS = {
    "base_file": "",
    "theme": "vscode",
    "base": {
        "article":       {"name": "Артикул",        "pos": None},
        "barcode":       {"name": "Штрихкод",       "pos": None},
        "items_per_box": {"name": "Штук_в_коробке", "pos": None},
        "type":          {"name": "Тип",            "pos": None},
        "description":   {"name": "Описание",       "pos": None},
        "address":       {"name": "Адрес",          "pos": None},
    },
    "article_mode": "auto",
    "address_mode": "auto",
    "address_separator": "-",
    "sort": {
        "mode": "article",
        "hyphen_splits_words": False,
    },
    "txt": {
        "article":            {"pos": 1},
        "description":        {"pos": 2},
        "numbers_start":      {"pos": 3},
        "boxes_num_index":    0,
        "quantity_num_index": 1,
        "units":              ["шт", "кг", "г", "м", "л"],
    },
    "output": {
        "delimiter": ";",
        "columns": [
            {"name": "Адрес",      "source": "addr"},
            {"name": "ШК",         "source": "shk"},
            {"name": "Артикул",    "source": "art"},
            {"name": "Количество", "source": "qty"},
            {"name": "Описание",   "source": "desc"},
        ]
    },
}

FORBIDDEN_DELIMITERS = {'"', '\r', '\n', ''}

def resolve_base_file(settings):
    custom = (settings.get('base_file') or '').strip()
    if custom:
        if not os.path.isabs(custom):
            return os.path.normpath(os.path.join(SCRIPT_DIR, custom))
        return custom
    return BASE_FILE

def _delimiter_to_ui(delim):
    if delim == '\t':
        return '\\t'
    return delim

def _delimiter_from_ui(text):
    t = text.strip()
    low = t.lower()
    if low in ('\\t', '<tab>', 'tab', 'таб'):
        return '\t', None
    if low in ('\\n', '<newline>', 'newline', 'перенос'):
        return None, "Разделитель не может быть переносом строки"
    if len(t) == 0:
        return None, "Разделитель не может быть пустым"
    if len(t) > 1:
        return None, "Разделитель должен быть одним символом (или \\t для Tab)"
    if t in FORBIDDEN_DELIMITERS:
        return None, f"Символ '{t}' нельзя использовать как разделитель"
    return t, None

def _delimiter_display(delim):
    if delim == '\t':
        return 'TAB (\\t)'
    if delim == ' ':
        return 'ПРОБЕЛ'
    return f"'{delim}'"

def _col_letter(n):
    """1 -> A, 26 -> Z, 27 -> AA."""
    s = ''
    while n > 0:
        n, rem = divmod(n - 1, 26)
        s = chr(65 + rem) + s
    return s

def _migrate_old_settings(saved):
    new = json.loads(json.dumps(DEFAULT_SETTINGS))
    base = saved.get('base', {})
    txt = saved.get('txt', {})
    if 'article_header' in base or 'barcode_header' in base:
        new['base']['article']['name']       = base.get('article_header', 'Артикул')
        new['base']['barcode']['name']       = base.get('barcode_header', 'Штрихкод')
        new['base']['items_per_box']['name'] = base.get('items_per_box_header', 'Штук_в_коробке')
        new['base']['type']['name']          = base.get('type_header', 'Тип')
        new['base']['description']['name']   = base.get('description_header', 'Описание')
        new['base']['address']['name']       = base.get('address_header', 'Адрес')
    if 'article_pos' in txt:
        new['txt']['article']['pos']       = txt.get('article_pos', 1)
        new['txt']['description']['pos']   = txt.get('description_pos', 2)
        new['txt']['numbers_start']['pos'] = txt.get('numbers_start_pos', 3)
        new['txt']['boxes_num_index']      = txt.get('boxes_num_index', 0)
        new['txt']['quantity_num_index']   = txt.get('quantity_num_index', 1)
        new['txt']['units']                = txt.get('units', ['шт', 'кг', 'г', 'м', 'л'])
    return new

def _deep_merge(target, source):
    for k, v in source.items():
        if k in target and isinstance(v, dict) and isinstance(target[k], dict):
            _deep_merge(target[k], v)
        else:
            target[k] = v
    return target

def load_settings():
    if os.path.exists(SETTINGS_FILE):
        try:
            with open(SETTINGS_FILE, 'r', encoding='utf-8') as f:
                saved = json.load(f)
            if 'base' in saved and ('article_header' in saved['base']
                                    or 'barcode_header' in saved['base']):
                saved = _migrate_old_settings(saved)
            result = json.loads(json.dumps(DEFAULT_SETTINGS))
            merged = _deep_merge(result, saved)
            merged['theme'] = normalize_theme(merged.get('theme'))
            merged['article_mode'] = normalize_article_mode(merged.get('article_mode'))
            merged['address_mode'] = normalize_address_mode(merged.get('address_mode'))
            merged['address_separator'] = normalize_address_separator(merged.get('address_separator'))
            sort_cfg = merged.setdefault('sort', {})
            sort_cfg['mode'] = normalize_sort_mode(sort_cfg.get('mode'))
            sort_cfg['hyphen_splits_words'] = bool(sort_cfg.get('hyphen_splits_words'))
            if 'address' not in merged.get('base', {}):
                merged['base']['address'] = {"name": "Адрес", "pos": None}
            out_cols = merged.setdefault('output', {}).setdefault('columns', [])
            if not any(col.get('source') == 'addr' for col in out_cols):
                out_cols.insert(0, {"name": "Адрес", "source": "addr"})
            return merged
        except Exception:
            pass
    return json.loads(json.dumps(DEFAULT_SETTINGS))

def save_settings(settings):
    with open(SETTINGS_FILE, 'w', encoding='utf-8') as f:
        json.dump(settings, f, ensure_ascii=False, indent=2)

# ============================================================
# ЛОГИРОВАНИЕ
# ============================================================

log_filename = f"log_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
log_filepath = os.path.join(LOG_DIR, log_filename)
_log_queue = queue.Queue()

def _determine_tag(msg):
    if "[OK]" in msg: return "ok"
    if "[WARN]" in msg: return "warn"
    if "[ERR]" in msg: return "err"
    if "[TEST]" in msg: return "accent"
    if msg.startswith("  "): return "muted"
    return "info"

def log_print(*args, tag=None):
    msg = ' '.join(str(a) for a in args)
    with open(log_filepath, 'a', encoding='utf-8') as f:
        f.write(msg + '\n')
    _log_queue.put((tag if tag else _determine_tag(msg), msg))

# ============================================================
# УТИЛИТЫ
# ============================================================

def read_lines(file_path):
    try:
        with open(file_path, 'r', encoding='utf-8-sig') as f:
            return f.readlines()
    except UnicodeDecodeError:
        with open(file_path, 'r', encoding='utf-8', errors='replace') as f:
            return f.readlines()

def to_float(s):
    s = s.strip()
    if re.fullmatch(r'\d+(?:[.,]\d+)?', s):
        try:
            return float(s.replace(',', '.'))
        except ValueError:
            return None
    return None

def split_columns(line):
    if '\t' in line:
        tokens = [t.strip() for t in line.split('\t')]
    else:
        tokens = [t.strip() for t in re.split(r'\s{2,}', line.strip())]
    return [t for t in tokens if t]

def sanitize_filename(name):
    if not name:
        return 'заказ'
    forbidden = set('<>:"/\\|?*')
    result = []
    for c in name:
        if ord(c) < 32 or c in forbidden:
            result.append('_')
        else:
            result.append(c)
    s = ''.join(result).rstrip(' .')
    return s if s else 'заказ'

def extract_order_number(line):
    idx = line.find('№')
    if idx == -1:
        return None
    tail = line[idx + 1:].replace('\u00a0', ' ')
    m = re.search(r'\s+от\s+', tail)
    if m:
        tail = tail[:m.start()]
    parts = tail.strip().split()
    return parts[0] if parts else None

def cell_str(value):
    if value is None:
        return ''
    return str(value).strip()

def normalize_description_for_match(value):
    """Ключ сравнения описаний: крайние пробелы и хвостовые не буквы/не цифры."""
    s = cell_str(value)
    while s and not s[-1].isalnum():
        s = s[:-1].rstrip()
    return s

def is_missing_article(value):
    s = cell_str(value)
    if not s:
        return True
    if s.casefold() in MISSING_ARTICLE_TOKENS:
        return True
    return bool(re.fullmatch(r'0+', s))

def natural_key(text):
    parts = re.split(r'(\d+)', cell_str(text).casefold())
    key = []
    for part in parts:
        if not part:
            continue
        if part.isdigit():
            key.append((0, int(part)))
        else:
            key.append((1, part))
    return key

def article_sort_key(article):
    s = cell_str(article)
    if is_missing_article(s):
        return (2, [], s)
    has_letter = bool(re.search(r'[^\d\s]', s))
    group = 0 if has_letter else 1
    return (group, natural_key(s), s.casefold())

def parse_address_parts(address, separator):
    raw = cell_str(address)
    if not raw:
        return []
    sep = normalize_address_separator(separator)
    return [p.strip() for p in raw.split(sep) if p.strip()]

def address_sort_key(address, separator):
    parts = parse_address_parts(address, separator)
    if not parts:
        return (1, [])
    # 3 части: ряд, стеллаж, полка. 4 части: ряд, стеллаж, полка, ячейка.
    # Обход: ряд → стеллаж слева направо → полка снизу вверх → ячейка.
    return (0, [natural_key(p) for p in parts])

def normalize_name_for_sort(name, hyphen_splits_words=False):
    s = cell_str(name)
    s = re.sub(r'\s+', ' ', s)
    if hyphen_splits_words:
        s = s.replace('-', ' ')
        s = re.sub(r'\s+', ' ', s).strip()
    if hyphen_splits_words:
        s = re.sub(r'[^\w\s]+', '', s, flags=re.UNICODE)
    else:
        s = re.sub(r'[^\w\s\-]+', '', s, flags=re.UNICODE)
    s = re.sub(r'\s+', ' ', s).strip()
    return s.casefold()

def name_sort_key(name, hyphen_splits_words=False):
    full = normalize_name_for_sort(name, hyphen_splits_words)
    words = full.split(' ') if full else []
    if len(words) < 2:
        primary = full
    else:
        primary = words[0] + ' ' + words[1]
    return (primary, full)

def sort_result_groups(groups, settings, address_enabled, article_mode):
    sort_cfg = settings.get('sort') or {}
    mode = normalize_sort_mode(sort_cfg.get('mode'))
    hyphen = bool(sort_cfg.get('hyphen_splits_words'))
    sep = normalize_address_separator(settings.get('address_separator'))

    if mode == 'none':
        log_print(f"  Сортировка задания: {SORT_MODE_LABELS[mode]}")
        rows = []
        for group in groups:
            rows.extend(group)
        return rows

    if mode == 'address' and not address_enabled:
        fallback = 'article' if article_mode != 'none' else 'name'
        log_print(f"[WARN] Сортировка по адресам недоступна: адресов нет. Использую «{SORT_MODE_LABELS[fallback]}»")
        mode = fallback
    if mode == 'article' and article_mode == 'none':
        log_print("[WARN] Сортировка по артикулам недоступна: артикулов нет. Использую «По названию»")
        mode = 'name'

    def group_key(group):
        sample = group[0] if isinstance(group, list) else group
        art = sample.get('art', '')
        desc = sample.get('desc', '')
        addr = sample.get('addr', '')
        if mode == 'address':
            missing = 1 if not cell_str(addr) else 0
            return (missing, address_sort_key(addr, sep), article_sort_key(art), name_sort_key(desc, hyphen))
        if mode == 'article':
            missing = 1 if is_missing_article(art) else 0
            return (missing, article_sort_key(art), name_sort_key(desc, hyphen))
        return (name_sort_key(desc, hyphen), article_sort_key(art))

    log_print(f"  Сортировка задания: {SORT_MODE_LABELS[mode]}")
    rows = []
    if mode == 'address':
        for group in groups:
            rows.extend(group)
        rows.sort(key=group_key)
        return rows
    ordered = sorted(groups, key=group_key)
    for group in ordered:
        rows.extend(group)
    return rows

# ============================================================
# ИЗВЛЕЧЕНИЕ ТОВАРА ИЗ СТРОКИ (структурно, без имён)
# ============================================================

def extract_item_from_tokens(tokens, cfg):
    article_pos       = cfg['article']['pos']
    description_pos   = cfg['description']['pos']
    numbers_start_pos = cfg['numbers_start']['pos']
    boxes_idx         = cfg['boxes_num_index']
    qty_idx           = cfg['quantity_num_index']
    units_set         = {u.lower() for u in cfg['units']}

    min_required = max(article_pos, description_pos, numbers_start_pos) + 1
    if len(tokens) < min_required:
        return None

    article = tokens[article_pos] if len(tokens) > article_pos else ''
    description = tokens[description_pos] if len(tokens) > description_pos else ''
    if is_missing_article(article) and not description:
        return None

    rest = tokens[numbers_start_pos:] if len(tokens) > numbers_start_pos else []
    if not rest:
        return None

    nums = []
    unit = ''
    unit_found = False
    for t in rest:
        if t.lower() in units_set:
            unit = t.lower()
            unit_found = True
            break
        v = to_float(t)
        if v is not None:
            nums.append(v)

    if not unit_found:
        nums = [v for v in (to_float(t) for t in rest) if v is not None]

    max_idx = max(boxes_idx, qty_idx)
    if len(nums) <= max_idx:
        return None

    boxes = nums[boxes_idx]
    quantity = nums[qty_idx]
    if boxes <= 0:
        return None
    if quantity == 0:
        quantity = boxes

    return {
        'article': article,
        'description': description,
        'boxes': boxes,
        'quantity': quantity,
        'unit': unit,
    }

# ============================================================
# БАЗА
# ============================================================

def _row_value(row, col):
    if col is None:
        return None
    idx = col - 1
    if idx < 0 or idx >= len(row):
        return None
    return row[idx]


def _pack_rows_into_products(rows):
    products = []
    for row in rows:
        placed = False
        for product in products:
            if row['type'] not in product['types']:
                product['rows'].append(row)
                product['types'].add(row['type'])
                placed = True
                break
        if not placed:
            products.append({'rows': [row], 'types': {row['type']}})
    return products


def _product_from_rows(rows):
    barcodes = {}
    article = ''
    description = ''
    address = ''
    for row in rows:
        barcodes[row['shk']] = {
            'cap': row['cap'],
            'type': row['type'],
            'description': row['desc'],
            'address': row['addr'],
        }
        if not article and not is_missing_article(row['art']):
            article = row['art']
        if not description and row['desc']:
            description = row['desc']
        if not address and row['addr']:
            address = row['addr']
    return {
        'article': article,
        'description': description,
        'address': address,
        'barcodes': barcodes,
    }


def detect_article_mode(article_col_found, filled, empty, total):
    if not article_col_found or total == 0 or filled == 0:
        return 'none'
    if empty == 0:
        return 'all'
    return 'partial'


def detect_address_enabled(address_col_found, filled):
    return bool(address_col_found and filled > 0)


def load_base(file_path, settings):
    """Возвращает (catalog, cols_map).
    catalog — индекс базы: товары, поиск по артикулу и описанию, режимы и статистика.
    cols_map = {'article': 3, 'barcode': 4, ...} — реальные номера колонок (1-based)."""
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"Файл базы не найден:\n{file_path}")

    wb = load_workbook(file_path, data_only=True)
    ws = wb.active
    headers = [str(cell.value).strip() if cell.value else '' for cell in ws[1]]
    cfg = settings['base']
    article_mode_setting = normalize_article_mode(settings.get('article_mode'))
    address_mode_setting = normalize_address_mode(settings.get('address_mode'))

    def find_col(field):
        fcfg = cfg.get(field) or {}
        name = (fcfg.get('name') or '').strip()
        pos  = fcfg.get('pos')
        if name and name in headers:
            return headers.index(name) + 1, f"по имени '{name}'"
        if pos is not None:
            if 1 <= pos <= len(headers):
                return pos, f"по позиции {pos}"
            else:
                raise ValueError(f"Позиция {pos} вне диапазона (1..{len(headers)})")
        return None, f"не найдено (имя='{name}', поз={pos})"

    cols = {}
    details = []
    errors = []
    optional_notes = []

    for field, label in [
        ('barcode',       'Штрихкод'),
        ('items_per_box', 'Штук_в_коробке'),
        ('type',          'Тип'),
        ('description',   'Описание'),
    ]:
        col, how = find_col(field)
        if col is None:
            errors.append(f"{label}: {how}")
        else:
            cols[field] = col
            details.append(f"{label} -> col {col} ({how})")

    art_col, art_how = find_col('article')
    if art_col is None:
        optional_notes.append(f"Артикул: {art_how}")
    else:
        cols['article'] = art_col
        details.append(f"Артикул -> col {art_col} ({art_how})")

    addr_col, addr_how = find_col('address')
    if addr_col is None:
        optional_notes.append(f"Адрес: {addr_how}")
    else:
        cols['address'] = addr_col
        details.append(f"Адрес -> col {addr_col} ({addr_how})")

    if errors:
        raise ValueError("Не найдены колонки в базе:\n" + "\n".join(errors)
                         + f"\n\nЗаголовки в файле: {headers}")

    for line in details:
        log_print(f"  [база] {line}")
    for line in optional_notes:
        log_print(f"  [база] {line}")

    raw_rows = []
    article_filled = 0
    article_empty = 0
    address_filled = 0
    address_empty = 0

    for row in ws.iter_rows(min_row=2, values_only=True):
        shk = cell_str(_row_value(row, cols['barcode']))
        if not shk:
            continue
        art = cell_str(_row_value(row, cols.get('article')))
        cap = _row_value(row, cols['items_per_box'])
        typ = cell_str(_row_value(row, cols['type'])).lower()
        desc = cell_str(_row_value(row, cols['description']))
        addr = cell_str(_row_value(row, cols.get('address')))
        try:
            cap = float(cap) if cap is not None and cap != '' else 0
        except Exception:
            cap = 0

        if is_missing_article(art):
            article_empty += 1
            art = ''
        else:
            article_filled += 1
        if addr:
            address_filled += 1
        else:
            address_empty += 1

        raw_rows.append({
            'art': art, 'shk': shk, 'cap': cap, 'type': typ,
            'desc': desc, 'addr': addr,
        })

    total = len(raw_rows)
    detected_article_mode = detect_article_mode('article' in cols, article_filled, article_empty, total)
    detected_address_on = detect_address_enabled('address' in cols, address_filled)

    if article_mode_setting == 'auto':
        article_mode = detected_article_mode
        article_mode_src = 'автоопределение'
    else:
        article_mode = article_mode_setting
        article_mode_src = 'настройка'

    if address_mode_setting == 'auto':
        address_enabled = detected_address_on
        address_mode_src = 'автоопределение'
    elif address_mode_setting == 'on':
        address_enabled = True
        address_mode_src = 'настройка'
    else:
        address_enabled = False
        address_mode_src = 'настройка'

    log_print("[DATA] Статистика артикулов:")
    log_print(f"  строк всего: {total}")
    log_print(f"  с артикулом: {article_filled}")
    log_print(f"  пустых: {article_empty}")
    log_print(f"  колонка артикула: {'есть' if 'article' in cols else 'нет'}")
    log_print(f"  автоопределение: {ARTICLE_MODE_LABELS[detected_article_mode]}")
    log_print(f"  режим артикулов: {ARTICLE_MODE_LABELS[article_mode]} ({article_mode_src})")

    log_print("[DATA] Статистика адресов:")
    log_print(f"  колонка адреса: {'есть' if 'address' in cols else 'нет'}")
    log_print(f"  с адресом: {address_filled}")
    log_print(f"  пустых: {address_empty}")
    log_print(f"  адреса включены: {'да' if address_enabled else 'нет'} ({address_mode_src})")

    if article_mode == 'all' and article_empty:
        log_print(f"[WARN] Режим «У всех есть артикулы», но пустых артикулов: {article_empty}")
    if article_mode == 'all' and 'article' not in cols:
        raise ValueError("Режим «У всех есть артикулы», но колонка «Артикул» в базе не найдена")
    if article_mode_setting == 'all' and detected_article_mode != 'all':
        log_print("[WARN] Ручной режим требует артикулы у всех, автоопределение видит другую картину")
    if address_enabled and 'address' not in cols:
        raise ValueError("Адреса включены, но колонка «Адрес» в базе не найдена")
    if address_mode_setting == 'on' and not detected_address_on:
        log_print("[WARN] Адреса включены вручную, но заполненных адресов в базе нет")

    use_articles = article_mode != 'none' and 'article' in cols
    if not use_articles:
        for item in raw_rows:
            item['art'] = ''
            item['addr'] = item['addr'] if address_enabled else ''
    elif not address_enabled:
        for item in raw_rows:
            item['addr'] = ''

    products = []
    by_article = {}
    by_description = {}

    grouped_by_art = {}
    no_art_rows = []
    for item in raw_rows:
        if use_articles and item['art']:
            grouped_by_art.setdefault(item['art'], []).append(item)
        else:
            no_art_rows.append(item)

    for art, rows in grouped_by_art.items():
        product = _product_from_rows(rows)
        products.append(product)
        by_article[art] = product

    no_art_by_desc = {}
    for item in no_art_rows:
        key = normalize_description_for_match(item['desc'])
        no_art_by_desc.setdefault(key, []).append(item)
    for desc, rows in no_art_by_desc.items():
        for packed in _pack_rows_into_products(rows):
            products.append(_product_from_rows(packed['rows']))

    for product in products:
        desc = normalize_description_for_match(product['description'])
        if desc:
            by_description.setdefault(desc, []).append(product)

    catalog = {
        'products': products,
        'by_article': by_article,
        'by_description': by_description,
        'article_mode': article_mode,
        'detected_article_mode': detected_article_mode,
        'address_enabled': address_enabled,
        'stats': {
            'total': total,
            'article_filled': article_filled,
            'article_empty': article_empty,
            'address_filled': address_filled,
            'address_empty': address_empty,
            'products': len(products),
        },
    }
    return catalog, cols


def lookup_product(catalog, article, description):
    """Ищет товар: сначала артикул, если артикула нет — описание.
    Сравнение описаний: без крайних пробелов и хвостовых не букв/не цифр.
    Возвращает (product, error)."""
    article_mode = catalog.get('article_mode', 'all')
    use_article = article_mode != 'none' and not is_missing_article(article)

    if use_article:
        product = catalog['by_article'].get(cell_str(article))
        if product is None:
            return None, f"{article} (нет в базе)"
        return product, None

    desc = normalize_description_for_match(description)
    if not desc:
        label = cell_str(article) or 'без артикула'
        return None, f"{label} (нет артикула и нет описания)"

    matches = catalog['by_description'].get(desc) or []
    if not matches:
        return None, f"{cell_str(description)} (нет в базе по описанию)"
    if len(matches) > 1:
        return None, f"{cell_str(description)} (несколько товаров с одинаковым описанием)"
    return matches[0], None

# ============================================================
# ПАРСЕР TXT (структурный)
# ============================================================

def parse_txt_order(file_path, settings):
    lines = read_lines(file_path)
    log_print(f"[FILE] Прочитано строк: {len(lines)}")

    order_number = None
    customer = None

    for line in lines:
        if order_number is None and 'Заказ покупателя' in line and '№' in line:
            num = extract_order_number(line)
            if num:
                order_number = num
                log_print(f"  Найден номер заказа: {order_number}")
        if customer is None and 'Заказчик:' in line:
            customer = line.split('Заказчик:')[1].strip()
            log_print(f"  Найден заказчик: {customer}")

    cfg = settings['txt']
    items = []
    first_data_lineno = None

    for lineno, line in enumerate(lines, 1):
        if 'ИТОГО' in line:
            log_print(f"  Дошли до ИТОГО (строка {lineno})")
            break
        if not line.strip():
            continue
        tokens = split_columns(line)
        item = extract_item_from_tokens(tokens, cfg)
        if item is None:
            continue
        if first_data_lineno is None:
            first_data_lineno = lineno
            log_print(f"  Первая строка данных: {lineno}")
        items.append(item)

    if first_data_lineno is None:
        log_print("[WARN] НЕ НАЙДЕНО НИ ОДНОЙ СТРОКИ С ДАННЫМИ!")
        log_print("  Показаны первые непустые строки для диагностики:")
        shown = 0
        for lineno, line in enumerate(lines, 1):
            if not line.strip():
                continue
            log_print(f"  Строка {lineno}: {line[:120].strip()}")
            shown += 1
            if shown >= 20:
                break

    log_print(f"[DATA] Найдено позиций: {len(items)}")
    return order_number, customer, items

# ============================================================
# ОБРАБОТКА ОДНОГО ЗАКАЗА
# ============================================================

def process_order(file_path, catalog, settings):
    log_print("  Парсинг TXT-файла...")
    order_number, customer, items = parse_txt_order(file_path, settings)

    if not items:
        return None, None, [], ["Заказ пуст или не содержит данных"], []

    result_groups = []
    not_found = []
    warnings = []

    for item in items:
        art         = item['article']
        korob       = item['boxes']
        shtuk       = item['quantity']
        ed_izm      = item['unit']
        description = item['description']

        product, err = lookup_product(catalog, art, description)
        if product is None:
            not_found.append(err)
            continue

        out_art = product['article'] or ('' if is_missing_article(art) else cell_str(art))
        label = out_art or description or 'товар'
        barcodes = product.get('barcodes') or {}

        shk_korob = shk_shtuk = shk_kg = None
        box_value = 0
        for shk, info in product['barcodes'].items():
            if info['type'] == 'коробка':
                shk_korob = shk
                box_value = info['cap']
            elif info['type'] == 'штука':
                shk_shtuk = shk
            elif info['type'] == 'кг':
                shk_kg = shk

        if product.get('description'):
            description = product['description']

        group = []

        def add_row(shk, qty):
            addr = ''
            if catalog.get('address_enabled'):
                addr = cell_str((barcodes.get(shk) or {}).get('address', ''))
            group.append({
                'shk': shk,
                'art': out_art,
                'qty': str(qty),
                'desc': description,
                'addr': addr,
            })

        if shk_kg and ed_izm == 'кг':
            add_row(shk_kg, shtuk)
            result_groups.append(group)
            continue

        if shk_korob and korob > 0:
            boxes = int(korob)
            if boxes > 0:
                add_row(shk_korob, boxes)
            if box_value > 0:
                fraction = korob - boxes
                if fraction > 0:
                    remainder = round(fraction * box_value)
                    if remainder > 0 and shk_shtuk:
                        add_row(shk_shtuk, remainder)
                    elif remainder > 0 and not shk_shtuk:
                        warnings.append(f"{label}: остаток {remainder} шт, нет ШК для штук")
            if group:
                result_groups.append(group)
            continue

        if shk_shtuk and shtuk > 0:
            add_row(shk_shtuk, int(shtuk))
            result_groups.append(group)
            continue

        not_found.append(f"{label} (нет подходящего ШК для типа '{ed_izm}')")

    result_rows = sort_result_groups(
        result_groups, settings,
        catalog.get('address_enabled'),
        catalog.get('article_mode'),
    )
    log_print(f"[DATA] Сгенерировано позиций: {len(result_rows)}")
    return order_number, customer, result_rows, not_found, warnings

# ============================================================
# ПАКЕТНАЯ ОБРАБОТКА
# ============================================================

SOURCE_INDEX = {'shk': 0, 'art': 1, 'qty': 2, 'desc': 3, 'addr': 4}

def _row_to_list(row):
    if isinstance(row, dict):
        return [row.get('shk', ''), row.get('art', ''), row.get('qty', ''),
                row.get('desc', ''), row.get('addr', '')]
    return list(row) + [''] * (5 - len(row))

def _output_columns_for_catalog(settings, catalog):
    cols = [dict(col) for col in settings['output']['columns']]
    address_on = bool(catalog.get('address_enabled'))
    if not address_on:
        cols = [col for col in cols if col.get('source') != 'addr']
    return cols

def process_batch(order_files, catalog, settings, progress_cb=None):
    log_print(f"[BATCH] Файлов к обработке: {len(order_files)}")

    output_cfg = _output_columns_for_catalog(settings, catalog)
    output_names   = [col['name'] for col in output_cfg]
    output_sources = [col['source'] for col in output_cfg]
    source_indices = [SOURCE_INDEX[src] for src in output_sources]

    delimiter = settings['output'].get('delimiter', ';')
    log_print(f"  CSV разделитель: {_delimiter_display(delimiter)}")
    log_print(f"  CSV заголовок: {delimiter.join(output_names)}")
    log_print(f"  Режим артикулов: {ARTICLE_MODE_LABELS[catalog.get('article_mode', 'all')]}")
    log_print(f"  Адреса: {'включены' if catalog.get('address_enabled') else 'выключены'}")

    for idx, order_file in enumerate(order_files, 1):
        if progress_cb:
            progress_cb(idx, len(order_files), os.path.basename(order_file))
        log_print(f"\n[FILE] Обрабатываю ({idx}/{len(order_files)}): {os.path.basename(order_file)}")
        order_number, customer, result_rows, not_found, warnings = process_order(order_file, catalog, settings)

        if not result_rows:
            log_print("[WARN] 0 позиций")
            continue

        if not customer:
            customer = os.path.splitext(os.path.basename(order_file))[0]

        filename = (f"{order_number}_{customer}" if order_number and customer
                    else customer or order_number
                    or datetime.now().strftime("заказ_%Y%m%d_%H%M%S"))
        filename = sanitize_filename(filename)

        today = datetime.now().strftime("%d.%m.%Y")
        output_day_dir = os.path.join(OUTPUT_DIR, today)
        os.makedirs(output_day_dir, exist_ok=True)

        output_csv = os.path.join(output_day_dir, f"{filename}.csv")
        counter = 1
        while os.path.exists(output_csv):
            output_csv = os.path.join(output_day_dir, f"{filename}_{counter}.csv")
            counter += 1

        with open(output_csv, 'w', newline='', encoding='utf-8-sig') as f:
            writer = csv.writer(f, delimiter=delimiter)
            writer.writerow(output_names)
            for row in result_rows:
                values = _row_to_list(row)
                writer.writerow([values[i] for i in source_indices])

        log_print(f"[OK] CSV сохранён: {output_csv}")
        log_print(f"[DATA] Позиций: {len(result_rows)}")

        if not_found or warnings:
            lost_file = os.path.join(output_day_dir, f"Потеряшки_{filename}.txt")
            with open(lost_file, 'w', encoding='utf-8') as f:
                f.write("=" * 60 + "\n")
                f.write(f"ОТЧЁТ ПО ПОТЕРЯШКАМ\nФайл: {filename}.csv\n"
                        f"Дата: {datetime.now().strftime('%d.%m.%Y %H:%M:%S')}\n")
                f.write("=" * 60 + "\n\n")
                if not_found:
                    f.write(f"НЕ НАЙДЕНЫ В БАЗЕ ({len(not_found)} шт):\n")
                    for item in not_found:
                        f.write(f"  - {item}\n")
                    f.write("\n")
                if warnings:
                    f.write(f"ПРЕДУПРЕЖДЕНИЯ ({len(warnings)} шт):\n")
                    for item in warnings:
                        f.write(f"  - {item}\n")
                    f.write("\n")
                f.write("=" * 60 + "\n")
            log_print(f"[WARN] Отчёт по потеряшкам: {lost_file}")

# ============================================================
# ПРЕДПРОСМОТР TXT (структурный)
# ============================================================

def preview_txt_file(file_path, settings):
    out = []
    lines = read_lines(file_path)
    cfg = settings['txt']

    article_pos       = cfg['article']['pos']
    description_pos   = cfg['description']['pos']
    numbers_start_pos = cfg['numbers_start']['pos']

    out.append(("muted",
        f"  Настройки TXT: article_pos={article_pos}, "
        f"description_pos={description_pos}, "
        f"numbers_start_pos={numbers_start_pos}, "
        f"boxes_idx={cfg['boxes_num_index']}, qty_idx={cfg['quantity_num_index']}, "
        f"units={','.join(cfg['units'])}"))
    out.append(("muted",
        "  Строки товаров определяются структурно (по позициям), "
        "названия заголовков в файле не важны."))
    out.append(("muted", "  " + "-" * 58))

    checked = 0
    skipped_shown = 0
    first_data_found = False

    for lineno, line in enumerate(lines, 1):
        if 'ИТОГО' in line:
            out.append(("muted", f"  [строка {lineno}] ИТОГО — конец данных"))
            break
        if not line.strip():
            continue
        tokens = split_columns(line)
        item = extract_item_from_tokens(tokens, cfg)

        if item is None:
            if not first_data_found and skipped_shown < 5 and tokens:
                first_preview = tokens[0][:45] + ('...' if len(tokens[0]) > 45 else '')
                out.append(("muted",
                    f"  [строка {lineno}] пропущено (не похоже на товар): "
                    f"токенов={len(tokens)}, [0]='{first_preview}'"))
                skipped_shown += 1
            continue

        checked += 1
        if not first_data_found:
            first_data_found = True
            out.append(("accent",
                f"\n  >> Первая строка с данными: файл, строка #{lineno}"))

        out.append(("accent",
            f"\n  >> Строка данных #{checked} (файл строка {lineno}): "
            f"токенов после фильтра = {len(tokens)}"))

        for i, t in enumerate(tokens[:14]):
            preview = t if len(t) < 55 else t[:52] + "..."
            out.append(("muted", f"     [{i}]  {preview}"))
        if len(tokens) > 14:
            out.append(("muted", f"     ... ещё {len(tokens) - 14}"))

        article     = tokens[article_pos] if len(tokens) > article_pos else "<НЕТ>"
        description = tokens[description_pos] if len(tokens) > description_pos else "<НЕТ>"
        art_note = article if not is_missing_article(article) else f"{article} → поиск по описанию"
        out.append(("ok", f"     -> Артикул  = '{art_note}'"))
        out.append(("ok", f"     -> Описание = '{description[:70]}'"))
        out.append(("ok",
            f"     -> Коробов = {item['boxes']},  Штук = {item['quantity']},  "
            f"Ед = '{item['unit'] or '—'}'"))

        if checked >= 3:
            break

    if checked == 0:
        out.append(("err",
            "  [ERR] Не найдено ни одной строки с данными! "
            "Проверьте настройки позиций и структуру файла."))

    out_cfg = settings['output']['columns']
    delim = settings['output'].get('delimiter', ';')
    out.append(("accent", "\n  CSV (текущий output-конфиг):"))
    out.append(("ok", f"     Разделитель: {_delimiter_display(delim)}"))
    out.append(("ok", "     " + delim.join(col['name'] for col in out_cfg)))
    for col in out_cfg:
        out.append(("muted",
            f"     {col['name']:15s} <- {SOURCE_LABELS[col['source']]} ({col['source']})"))

    return out

# ============================================================
# GUI
# ============================================================

class dark_parser_app(tk.Tk):
    def __init__(self):
        super().__init__()
        self.settings = load_settings()
        apply_palette(self.settings.get('theme', 'vscode'))

        self.title(f"{APP_NAME} v{VERSION}")
        self.configure(bg=C_BG)
        self.geometry("1320x900")
        self.minsize(1140, 760)

        self.base = {}
        self.base_loaded = False
        self.base_cols = {}
        self.base_info = {}
        self.worker = None
        self._busy = False
        self._base_status_text = "База: загрузка..."
        self._base_status_kind = "loading"
        self._task_text = "Готов к работе"
        self._progress_value = 0
        self._progress_max = 100
        self._settings_open = True
        self._settings_tab = 'excel'

        self.vars = {}
        self.base_col_lbls = {}
        self.output_name_vars = []
        self.output_sources = ['addr', 'shk', 'art', 'qty', 'desc']
        self.output_source_lbls = []
        self.delim_var = tk.StringVar(value=';')
        self.theme_var = tk.StringVar()
        self.article_mode_var = tk.StringVar()
        self.address_mode_var = tk.StringVar()
        self.address_sep_var = tk.StringVar(value='-')
        self.sort_mode_var = tk.StringVar()
        self.hyphen_split_var = tk.BooleanVar(value=False)
        self._init_vars()

        self._build_styles()
        self._build_ui()
        self._load_settings_to_vars()
        self._update_status_bar()

        self.after(80, self._poll_logs)
        self.after(150, self.reload_base_thread)

        log_print("=" * 60)
        log_print(f"{APP_NAME} v{VERSION}")
        log_print(f"Лог-файл: {log_filepath}")
        bf_setting = self.settings.get('base_file', '')
        if bf_setting:
            log_print(f"Файл базы: из settings.json -> {resolve_base_file(self.settings)}")
        else:
            log_print(f"Файл базы: по умолчанию -> {resolve_base_file(self.settings)}")
        log_print(f"Тема: {THEMES[normalize_theme(self.settings.get('theme'))]['label']}")
        log_print("=" * 60)

    def _init_vars(self):
        self.vars['base_file'] = tk.StringVar()
        for key in ('article', 'barcode', 'items_per_box', 'type', 'description', 'address'):
            self.vars[f'base_{key}_name'] = tk.StringVar()
            self.vars[f'base_{key}_pos'] = tk.StringVar()
        self.vars['txt_article_pos'] = tk.StringVar()
        self.vars['txt_description_pos'] = tk.StringVar()
        self.vars['txt_numbers_start_pos'] = tk.StringVar()
        self.vars['txt_boxes_num_index'] = tk.StringVar()
        self.vars['txt_quantity_num_index'] = tk.StringVar()
        self.vars['txt_units'] = tk.StringVar()

    def _build_styles(self):
        st = ttk.Style(self)
        st.theme_use('clam')
        st.configure("Dark.Horizontal.TProgressbar",
                     troughcolor=C_INPUT, background=C_ACCENT,
                     bordercolor=C_BG, lightcolor=C_ACCENT, darkcolor=C_ACCENT,
                     thickness=8, borderwidth=0)
        st.configure("Dark.TNotebook", background=C_SIDEBAR, borderwidth=0,
                     tabmargins=(0, 0, 0, 0),
                     lightcolor=C_SIDEBAR, darkcolor=C_SIDEBAR, bordercolor=C_SIDEBAR)
        st.configure("Dark.TNotebook.Tab", background=C_SIDEBAR, foreground=C_FG_MUTED,
                     padding=(14, 6), borderwidth=0,
                     lightcolor=C_SIDEBAR, darkcolor=C_SIDEBAR, bordercolor=C_SIDEBAR)
        st.map("Dark.TNotebook.Tab",
               background=[('selected', C_INPUT), ('active', hover_color(C_SIDEBAR))],
               foreground=[('selected', C_FG), ('active', C_FG)],
               lightcolor=[('selected', C_INPUT), ('active', C_SIDEBAR)],
               darkcolor=[('selected', C_INPUT), ('active', C_SIDEBAR)])
        st.configure("Theme.TCombobox",
                     fieldbackground=C_INPUT, background=C_INPUT,
                     foreground=C_FG, arrowcolor=C_FG,
                     bordercolor=C_BORDER, lightcolor=C_BORDER, darkcolor=C_BORDER)
        st.map("Theme.TCombobox",
               fieldbackground=[('readonly', C_INPUT)],
               foreground=[('readonly', C_FG)],
               selectbackground=[('readonly', C_ACCENT)],
               selectforeground=[('readonly', C_ACCENT_FG)])

    def _build_ui(self):
        top = tk.Frame(self, bg=C_HEADER, height=THEME_HEADER_H)
        top.pack(fill='x', side='top')
        top.pack_propagate(False)

        brand = tk.Frame(top, bg=C_HEADER)
        brand.pack(side='left', padx=16)
        tk.Label(brand, text=APP_NAME, bg=C_HEADER, fg=C_HEADER_FG,
                 font=FONT_TITLE).pack(side='left')
        tk.Label(brand, text=f"  v{VERSION}", bg=C_HEADER, fg=C_HEADER_VER,
                 font=FONT_SMALL).pack(side='left', pady=(4, 0))

        right_head = tk.Frame(top, bg=C_HEADER)
        right_head.pack(side='right', padx=16)
        self.status_base_lbl = tk.Label(
            right_head, text=self._base_status_text,
            bg=C_HEADER, fg=self._header_status_color(), font=FONT_SMALL)
        self.status_base_lbl.pack(side='right', padx=(12, 0))

        self.theme_switch = ThemeSwitch(
            right_head, normalize_theme(self.settings.get('theme')),
            self._select_theme_label)
        self.theme_switch.pack(side='right')

        toolbar = tk.Frame(self, bg=C_SIDEBAR)
        toolbar.pack(fill='x', padx=16, pady=(12, 8))
        actions = tk.Frame(toolbar, bg=C_SIDEBAR)
        actions.pack(fill='x', padx=10, pady=8)

        self.btn_folder = self._make_button(
            actions, "Обработать папку", self.on_process_folder, kind='primary')
        self.btn_folder.pack(side='left', padx=(0, 8))
        self.btn_files = self._make_button(
            actions, "Обработать файлы", self.on_process_files, kind='secondary')
        self.btn_files.pack(side='left', padx=(0, 8))
        self._make_button(actions, "Предпросмотр TXT",
                          self.on_test_file, kind='secondary').pack(side='left')

        right_actions = tk.Frame(actions, bg=C_SIDEBAR)
        right_actions.pack(side='right')
        self.btn_settings = self._make_button(
            right_actions,
            "Скрыть настройки" if self._settings_open else "Настройки",
            self._toggle_settings, kind='ghost')
        self.btn_settings.pack(side='right', padx=(8, 0))
        self._make_button(right_actions, "Открыть CSV",
                          self.on_open_output, kind='ghost').pack(side='right')

        base_bar = tk.Frame(self, bg=C_BG)
        base_bar.pack(fill='x', padx=16, pady=(0, 8))
        tk.Label(base_bar, text="База", bg=C_BG, fg=C_FG_MUTED,
                 font=FONT_SMALL).pack(side='left', padx=(0, 8))
        tk.Entry(base_bar, textvariable=self.vars['base_file'], bg=C_INPUT, fg=C_FG,
                 insertbackground=C_FG, relief='flat', bd=0,
                 highlightthickness=1, highlightbackground=C_BORDER,
                 highlightcolor=C_ACCENT, font=FONT_SMALL).pack(
            side='left', fill='x', expand=True, ipady=4)
        self._make_button(base_bar, "Выбрать", self.on_choose_base_main,
                          kind='secondary', compact=True).pack(side='left', padx=(8, 0))
        self._make_button(base_bar, "По умолчанию", self.on_reset_base_main,
                          kind='ghost', compact=True).pack(side='left', padx=(6, 0))
        self._make_button(base_bar, "Обновить", self.on_reload_base_main,
                          kind='ghost', compact=True).pack(side='left', padx=(6, 0))

        prog_row = tk.Frame(self, bg=C_BG)
        prog_row.pack(fill='x', padx=16, pady=(0, 8))
        self.task_lbl = tk.Label(prog_row, text=self._task_text,
                                 bg=C_BG, fg=C_FG_MUTED, font=FONT_SMALL)
        self.task_lbl.pack(side='left')
        self.progress = ttk.Progressbar(prog_row, style="Dark.Horizontal.TProgressbar",
                                        mode='determinate', length=240)
        self.progress.pack(side='right')
        self.progress.configure(maximum=self._progress_max, value=self._progress_value)

        body = tk.Frame(self, bg=C_BG)
        body.pack(fill='both', expand=True, padx=16, pady=(0, 12))
        self.body = body

        self.sidebar = tk.Frame(body, bg=C_SIDEBAR, width=500)
        self.sidebar.pack_propagate(False)

        sb_head = tk.Frame(self.sidebar, bg=C_SIDEBAR)
        sb_head.pack(fill='x', padx=14, pady=(12, 6))
        tk.Label(sb_head, text="Настройки парсера", bg=C_SIDEBAR, fg=C_FG,
                 font=FONT_UI_B).pack(side='left')
        tk.Label(sb_head, text="settings.json", bg=C_SIDEBAR, fg=C_FG_MUTED,
                 font=FONT_SMALL).pack(side='right')
        tk.Frame(self.sidebar, bg=C_BORDER, height=1).pack(fill='x', padx=14)

        self._tab_bar = tk.Frame(self.sidebar, bg=C_SIDEBAR)
        self._tab_bar.pack(fill='x', padx=10, pady=(10, 0))
        self._tab_host = tk.Frame(self.sidebar, bg=C_SIDEBAR)
        self._tab_host.pack(fill='both', expand=True, padx=4, pady=(4, 0))
        self._settings_tabs = {}
        self._tab_buttons = {}
        for key, title, builder in (
            ('excel', 'Excel-база', self._build_excel_tab),
            ('txt', 'TXT-заказ', self._build_txt_tab),
            ('task', 'Правила', self._build_task_tab),
            ('output', 'Выходной CSV', self._build_output_tab),
        ):
            btn = self._make_button(
                self._tab_bar, title, lambda k=key: self._show_settings_tab(k),
                kind='secondary', compact=True)
            btn.pack(side='left', padx=(0, 6))
            self._tab_buttons[key] = btn
            self._settings_tabs[key] = builder(self._tab_host)
        self._show_settings_tab(self._settings_tab)

        btn_row = tk.Frame(self.sidebar, bg=C_SIDEBAR)
        btn_row.pack(fill='x', padx=14, pady=(6, 14))
        self._make_button(btn_row, "Сброс", self.on_reset_settings,
                          kind='ghost').pack(side='left')
        self._make_button(btn_row, "Сохранить настройки", self.on_save_settings,
                          kind='primary').pack(side='right')

        self.term_frame = tk.Frame(body, bg=C_TERM_BG)
        self.term_frame.pack(side='left', fill='both', expand=True)

        term_head = tk.Frame(self.term_frame, bg=C_SIDEBAR, height=32)
        term_head.pack(fill='x')
        term_head.pack_propagate(False)
        tk.Label(term_head, text="  Журнал выполнения",
                 bg=C_SIDEBAR, fg=C_FG_MUTED, font=FONT_SMALL).pack(side='left')
        self._make_button(term_head, "Очистить", self.clear_terminal,
                          kind='ghost', compact=True).pack(side='right', padx=6, pady=3)

        text_wrap = tk.Frame(self.term_frame, bg=C_TERM_BG)
        text_wrap.pack(fill='both', expand=True)
        self.terminal = tk.Text(text_wrap, bg=C_TERM_BG, fg=C_TERM_FG,
                                insertbackground=C_TERM_FG, relief='flat', bd=0,
                                font=FONT_MONO, wrap='word', state='disabled',
                                padx=10, pady=8)
        self.terminal.pack(side='left', fill='both', expand=True)
        scroll = ttk.Scrollbar(text_wrap, orient='vertical', command=self.terminal.yview)
        scroll.pack(side='right', fill='y')
        self.terminal.configure(yscrollcommand=scroll.set)

        self.terminal.tag_configure("ok", foreground=C_TERM_OK)
        self.terminal.tag_configure("warn", foreground=C_TERM_WARN)
        self.terminal.tag_configure("err", foreground=C_TERM_ERR)
        self.terminal.tag_configure("muted", foreground=C_TERM_MUTED)
        self.terminal.tag_configure("info", foreground=C_TERM_FG)
        self.terminal.tag_configure("accent", foreground=C_TERM_ACCENT)

        status = tk.Frame(self, bg=C_STATUS, height=26)
        status.pack(fill='x', side='bottom')
        status.pack_propagate(False)
        self.status_bar_lbl = tk.Label(status, text="",
                                       bg=C_STATUS, fg=C_STATUS_FG, font=FONT_SMALL)
        self.status_bar_lbl.pack(side='left', padx=6)

        self._apply_settings_visibility()

        if self._busy:
            self._set_busy(True)

    def _update_status_bar(self):
        base_file = resolve_base_file(self.settings)
        self.status_bar_lbl.configure(
            text=f"  База: {base_file}   |   Выход: {OUTPUT_DIR}")

    def _clear_base_col_hints(self):
        for lbl in self.base_col_lbls.values():
            lbl.configure(text="—", fg=C_FG_MUTED)

    def _show_base_col_hints(self, cols):
        self.base_cols = cols or {}
        for key, lbl in self.base_col_lbls.items():
            col = self.base_cols.get(key)
            if col:
                lbl.configure(text=f"→ {_col_letter(col)} ({col})", fg=C_SUCCESS)
            else:
                lbl.configure(text="—", fg=C_FG_MUTED)

    def _show_settings_tab(self, key):
        self._settings_tab = key if key in ('excel', 'txt', 'task', 'output') else 'excel'
        for tab_key, frame in self._settings_tabs.items():
            if tab_key == self._settings_tab:
                frame.pack(fill='both', expand=True)
            else:
                frame.pack_forget()
        for tab_key, btn in self._tab_buttons.items():
            btn._kind = 'primary' if tab_key == self._settings_tab else 'ghost'
            btn._redraw()

    def _build_excel_tab(self, parent):
        tab = tk.Frame(parent, bg=C_SIDEBAR)

        tk.Label(tab,
                 text="Поиск по имени заголовка. Если не найдено — по позиции (1=A, 2=B...).",
                 bg=C_SIDEBAR, fg=C_FG_MUTED, font=FONT_SMALL,
                 wraplength=400, justify='left').pack(anchor='w', padx=14, pady=(12, 4))
        tk.Label(tab,
                 text="Справа цветом темы — колонка, реально найденная в базе (буква и номер).",
                 bg=C_SIDEBAR, fg=C_FG_MUTED, font=FONT_SMALL,
                 wraplength=400, justify='left').pack(anchor='w', padx=14, pady=(0, 8))

        self.base_col_lbls = {}
        self._add_excel_field(tab, 'article',       'Артикул')
        self._add_excel_field(tab, 'barcode',       'Штрихкод')
        self._add_excel_field(tab, 'items_per_box', 'Штук в коробке')
        self._add_excel_field(tab, 'type',          'Тип')
        self._add_excel_field(tab, 'description',   'Описание')
        self._add_excel_field(tab, 'address',       'Адрес')
        tk.Label(tab,
                 text="Артикул и адрес необязательны: наличие определяется при загрузке "
                      "или задаётся на вкладке «Правила».",
                 bg=C_SIDEBAR, fg=C_FG_MUTED, font=FONT_SMALL,
                 wraplength=400, justify='left').pack(anchor='w', padx=14, pady=(8, 8))
        return tab

    def _add_excel_field(self, parent, key, label):
        row = tk.Frame(parent, bg=C_SIDEBAR)
        row.pack(fill='x', padx=14, pady=4)
        tk.Label(row, text=label, bg=C_SIDEBAR, fg=C_FG,
                 font=FONT_UI, width=15, anchor='w').pack(side='left')

        tk.Entry(row, textvariable=self.vars[f'base_{key}_name'], bg=C_INPUT, fg=C_FG,
                 insertbackground=C_FG, relief='flat', bd=0,
                 highlightthickness=1, highlightbackground=C_BORDER,
                 highlightcolor=C_ACCENT, font=FONT_UI, width=15).pack(
            side='left', padx=(2, 4), ipady=2, fill='x', expand=True)

        tk.Label(row, text="поз.", bg=C_SIDEBAR, fg=C_FG_MUTED,
                 font=FONT_SMALL).pack(side='left')
        tk.Entry(row, textvariable=self.vars[f'base_{key}_pos'], bg=C_INPUT, fg=C_FG,
                 insertbackground=C_FG, relief='flat', bd=0,
                 highlightthickness=1, highlightbackground=C_BORDER,
                 highlightcolor=C_ACCENT, font=FONT_UI, width=4).pack(
            side='left', padx=(2, 0), ipady=2)

        col_lbl = tk.Label(row, text="—", bg=C_SIDEBAR, fg=C_FG_MUTED,
                           font=FONT_SMALL, width=11, anchor='w')
        col_lbl.pack(side='left', padx=(8, 0))
        self.base_col_lbls[key] = col_lbl

    def _build_txt_tab(self, parent):
        tab = tk.Frame(parent, bg=C_SIDEBAR)

        tk.Label(tab,
                 text="Позиции считаются с 0 в списке токенов (после фильтра пустых). "
                      "Названия колонок в файле не важны — важны только позиции.",
                 bg=C_SIDEBAR, fg=C_FG_MUTED, font=FONT_SMALL,
                 wraplength=400, justify='left').pack(anchor='w', padx=14, pady=(12, 6))

        self._add_txt_field(tab, 'article', 'Артикул')
        self._add_txt_field(tab, 'description', 'Описание')

        row = tk.Frame(tab, bg=C_SIDEBAR)
        row.pack(fill='x', padx=14, pady=4)
        tk.Label(row, text="Начало чисел", bg=C_SIDEBAR, fg=C_FG,
                 font=FONT_UI, width=15, anchor='w').pack(side='left')
        tk.Entry(row, textvariable=self.vars['txt_numbers_start_pos'], bg=C_INPUT, fg=C_FG,
                 insertbackground=C_FG, relief='flat', bd=0,
                 highlightthickness=1, highlightbackground=C_BORDER,
                 highlightcolor=C_ACCENT, font=FONT_UI, width=8).pack(
            side='left', padx=(2, 0), ipady=2)

        tk.Frame(tab, bg=C_BORDER, height=1).pack(fill='x', padx=14, pady=(10, 6))
        tk.Label(tab,
                 text="После «Начало чисел» индексы начинаются снова с 0.",
                 bg=C_SIDEBAR, fg=C_FG_MUTED, font=FONT_SMALL,
                 wraplength=400, justify='left').pack(anchor='w', padx=14, pady=(0, 6))

        row2 = tk.Frame(tab, bg=C_SIDEBAR)
        row2.pack(fill='x', padx=14, pady=4)
        tk.Label(row2, text="Индекс «Короба»", bg=C_SIDEBAR, fg=C_FG,
                 font=FONT_UI, width=15, anchor='w').pack(side='left')
        tk.Entry(row2, textvariable=self.vars['txt_boxes_num_index'], bg=C_INPUT, fg=C_FG,
                 insertbackground=C_FG, relief='flat', bd=0,
                 highlightthickness=1, highlightbackground=C_BORDER,
                 highlightcolor=C_ACCENT, font=FONT_UI, width=8).pack(
            side='left', padx=(2, 0), ipady=2)

        row3 = tk.Frame(tab, bg=C_SIDEBAR)
        row3.pack(fill='x', padx=14, pady=4)
        tk.Label(row3, text="Индекс «Штуки»", bg=C_SIDEBAR, fg=C_FG,
                 font=FONT_UI, width=15, anchor='w').pack(side='left')
        tk.Entry(row3, textvariable=self.vars['txt_quantity_num_index'], bg=C_INPUT, fg=C_FG,
                 insertbackground=C_FG, relief='flat', bd=0,
                 highlightthickness=1, highlightbackground=C_BORDER,
                 highlightcolor=C_ACCENT, font=FONT_UI, width=8).pack(
            side='left', padx=(2, 0), ipady=2)

        row4 = tk.Frame(tab, bg=C_SIDEBAR)
        row4.pack(fill='x', padx=14, pady=4)
        tk.Label(row4, text="Ед. изм.", bg=C_SIDEBAR, fg=C_FG,
                 font=FONT_UI, width=15, anchor='w').pack(side='left')
        tk.Entry(row4, textvariable=self.vars['txt_units'], bg=C_INPUT, fg=C_FG,
                 insertbackground=C_FG, relief='flat', bd=0,
                 highlightthickness=1, highlightbackground=C_BORDER,
                 highlightcolor=C_ACCENT, font=FONT_UI).pack(
            side='left', padx=(2, 0), ipady=2, fill='x', expand=True)
        return tab

    def _add_txt_field(self, parent, key, label):
        row = tk.Frame(parent, bg=C_SIDEBAR)
        row.pack(fill='x', padx=14, pady=4)
        tk.Label(row, text=label, bg=C_SIDEBAR, fg=C_FG,
                 font=FONT_UI, width=15, anchor='w').pack(side='left')
        tk.Entry(row, textvariable=self.vars[f'txt_{key}_pos'], bg=C_INPUT, fg=C_FG,
                 insertbackground=C_FG, relief='flat', bd=0,
                 highlightthickness=1, highlightbackground=C_BORDER,
                 highlightcolor=C_ACCENT, font=FONT_UI, width=8).pack(
            side='left', padx=(2, 0), ipady=2)

    def _add_combo_row(self, parent, label, variable, values):
        row = tk.Frame(parent, bg=C_SIDEBAR)
        row.pack(fill='x', padx=14, pady=4)
        tk.Label(row, text=label, bg=C_SIDEBAR, fg=C_FG,
                 font=FONT_UI, width=16, anchor='w').pack(side='left')
        combo = ttk.Combobox(row, textvariable=variable, values=values,
                             state='readonly', style="Theme.TCombobox", font=FONT_UI)
        combo.pack(side='left', fill='x', expand=True, ipady=2)
        return combo

    def _build_task_tab(self, parent):
        tab = tk.Frame(parent, bg=C_SIDEBAR)

        tk.Label(tab,
                 text="Артикулы, адреса. Порядок строк в CSV-задании.",
                 bg=C_SIDEBAR, fg=C_FG_MUTED, font=FONT_SMALL,
                 wraplength=400, justify='left').pack(anchor='w', padx=14, pady=(12, 8))

        tk.Label(tab, text="Артикулы в базе", bg=C_SIDEBAR, fg=C_FG,
                 font=FONT_UI_B).pack(anchor='w', padx=14, pady=(4, 2))
        self._add_combo_row(tab, "Режим", self.article_mode_var,
                            list(ARTICLE_MODE_LABELS.values()))
        tk.Label(tab,
                 text="Авто: нет колонки или все пустые → нет артикулов; "
                      "заполнена полностью → у всех; частично → не у всех. "
                      "Пустой артикул, нули, «нет», «-», «none» считаются отсутствием.",
                 bg=C_SIDEBAR, fg=C_FG_MUTED, font=FONT_SMALL,
                 wraplength=400, justify='left').pack(anchor='w', padx=14, pady=(0, 8))

        tk.Frame(tab, bg=C_BORDER, height=1).pack(fill='x', padx=14, pady=(4, 8))
        tk.Label(tab, text="Адреса хранения", bg=C_SIDEBAR, fg=C_FG,
                 font=FONT_UI_B).pack(anchor='w', padx=14, pady=(0, 2))
        self._add_combo_row(tab, "Наличие", self.address_mode_var,
                            list(ADDRESS_MODE_LABELS.values()))

        sep_row = tk.Frame(tab, bg=C_SIDEBAR)
        sep_row.pack(fill='x', padx=14, pady=4)
        tk.Label(sep_row, text="Разделитель", bg=C_SIDEBAR, fg=C_FG,
                 font=FONT_UI, width=16, anchor='w').pack(side='left')
        tk.Entry(sep_row, textvariable=self.address_sep_var, bg=C_INPUT, fg=C_FG,
                 insertbackground=C_FG, relief='flat', bd=0,
                 highlightthickness=1, highlightbackground=C_BORDER,
                 highlightcolor=C_ACCENT, font=FONT_UI, width=6,
                 justify='center').pack(side='left', ipady=2)
        tk.Label(tab,
                 text="Формат: ряд-стеллаж-полка или ряд-стеллаж-полка-ячейка. "
                      "Примеры: А-12-1-6, 04-2-15-3, 4-7-3. "
                      "Обход: слева направо и снизу вверх. "
                      "Если адреса включены, колонка адреса пишется в CSV по настройкам вкладки «Выходной CSV».",
                 bg=C_SIDEBAR, fg=C_FG_MUTED, font=FONT_SMALL,
                 wraplength=400, justify='left').pack(anchor='w', padx=14, pady=(0, 8))

        tk.Frame(tab, bg=C_BORDER, height=1).pack(fill='x', padx=14, pady=(4, 8))
        tk.Label(tab, text="Сортировка задания", bg=C_SIDEBAR, fg=C_FG,
                 font=FONT_UI_B).pack(anchor='w', padx=14, pady=(0, 2))
        self._add_combo_row(tab, "Ключ", self.sort_mode_var,
                            list(SORT_MODE_LABELS.values()))
        tk.Label(tab,
                 text="По адресам: пустые адреса в конец. "
                      "По артикулам: сначала с буквами, потом только цифры. "
                      "По названию: первые два слова, без учёта регистра. "
                      "Артикула с буквой как в начале, так и в конце - попадают в начало списка. "
                      "Без сортировки: строки идут в порядке заказа.",
                 bg=C_SIDEBAR, fg=C_FG_MUTED, font=FONT_SMALL,
                 wraplength=400, justify='left').pack(anchor='w', padx=14, pady=(0, 6))

        chk = tk.Checkbutton(
            tab, text="Дефис разделяет слова в названии",
            variable=self.hyphen_split_var,
            bg=C_SIDEBAR, fg=C_FG, selectcolor=C_INPUT,
            activebackground=C_SIDEBAR, activeforeground=C_FG,
            font=FONT_UI, anchor='w')
        chk.pack(fill='x', padx=14, pady=(0, 4))
        tk.Label(tab,
                 text="По умолчанию дефис — часть слова, как в «нож-бабочка».",
                 bg=C_SIDEBAR, fg=C_FG_MUTED, font=FONT_SMALL,
                 wraplength=400, justify='left').pack(anchor='w', padx=14, pady=(0, 8))
        return tab

    def _build_output_tab(self, parent):
        tab = tk.Frame(parent, bg=C_SIDEBAR)

        delim_frame = tk.Frame(tab, bg=C_SIDEBAR)
        delim_frame.pack(fill='x', padx=14, pady=(12, 6))

        tk.Label(delim_frame, text="Разделитель колонок:",
                 bg=C_SIDEBAR, fg=C_FG, font=FONT_UI_B,
                 anchor='w').pack(anchor='w', pady=(0, 4))

        delim_row = tk.Frame(delim_frame, bg=C_SIDEBAR)
        delim_row.pack(fill='x')

        tk.Entry(delim_row, textvariable=self.delim_var, bg=C_INPUT, fg=C_FG,
                 insertbackground=C_FG, relief='flat', bd=0,
                 highlightthickness=1, highlightbackground=C_BORDER,
                 highlightcolor=C_ACCENT, font=FONT_MONO, width=6,
                 justify='center').pack(side='left', padx=(0, 6), ipady=3)

        tk.Label(delim_row, text="быстрый выбор:", bg=C_SIDEBAR, fg=C_FG_MUTED,
                 font=FONT_SMALL).pack(side='left', padx=(0, 4))

        for label, value in [(';', ';'), (',', ','), ('|', '|'), ('Tab', '\\t')]:
            self._make_button(delim_row, label, lambda v=value: self.delim_var.set(v),
                              kind='secondary', compact=True).pack(side='left', padx=2)

        tk.Label(delim_frame,
                 text="Один символ, или введите \\t для Tab. "
                      "Запрещены: \" (кавычка), перенос строки.",
                 bg=C_SIDEBAR, fg=C_FG_MUTED, font=FONT_SMALL,
                 wraplength=400, justify='left').pack(anchor='w', pady=(4, 0))

        tk.Frame(tab, bg=C_BORDER, height=1).pack(fill='x', padx=14, pady=(10, 6))

        tk.Label(tab,
                 text="Порядок колонок и заголовки в CSV.\n"
                      "▲▼ — переместить. Пустое имя = колонка пропускается.",
                 bg=C_SIDEBAR, fg=C_FG_MUTED, font=FONT_SMALL,
                 wraplength=400, justify='left').pack(anchor='w', padx=14, pady=(6, 6))

        self.output_rows_frame = tk.Frame(tab, bg=C_SIDEBAR)
        self.output_rows_frame.pack(fill='x', padx=14)
        self._rebuild_output_rows()

        tk.Label(tab,
                 text="Источник (в скобках) — какие данные идут в колонку: "
                      "Адрес, ШК, Артикул, Количество (короба/штуки), Описание. "
                      "Колонка адреса попадает в CSV только когда адреса включены.",
                 bg=C_SIDEBAR, fg=C_FG_MUTED, font=FONT_SMALL,
                 wraplength=400, justify='left').pack(anchor='w', padx=14, pady=(12, 8))
        return tab

    def _rebuild_output_rows(self):
        current_names = [v.get() for v in self.output_name_vars] if self.output_name_vars else \
            ['' for _ in self.output_sources]
        self._render_output_rows(current_names)

    def _render_output_rows(self, current_names):
        for w in self.output_rows_frame.winfo_children():
            w.destroy()
        self.output_name_vars = []
        self.output_source_lbls = []

        for i, src in enumerate(self.output_sources):
            row = tk.Frame(self.output_rows_frame, bg=C_SIDEBAR)
            row.pack(fill='x', pady=3)

            tk.Label(row, text=f"{i+1}.", bg=C_SIDEBAR, fg=C_FG_MUTED,
                     font=FONT_UI, width=2).pack(side='left')

            name_var = tk.StringVar(value=current_names[i] if i < len(current_names) else '')
            self.output_name_vars.append(name_var)
            tk.Entry(row, textvariable=name_var, bg=C_INPUT, fg=C_FG,
                     insertbackground=C_FG, relief='flat', bd=0,
                     highlightthickness=1, highlightbackground=C_BORDER,
                     highlightcolor=C_ACCENT, font=FONT_UI, width=14).pack(
                side='left', padx=(2, 4), ipady=2, fill='x', expand=True)

            src_lbl = tk.Label(row, text=f"({src})", bg=C_SIDEBAR, fg=C_FG_MUTED,
                               font=FONT_SMALL, width=10, anchor='w')
            src_lbl.pack(side='left', padx=(0, 4))
            self.output_source_lbls.append(src_lbl)

            btn_up = self._make_button(row, "▲", lambda idx=i: self._output_move(idx, -1),
                                       kind='secondary', compact=True)
            btn_up.pack(side='left', padx=1)
            if i == 0:
                btn_up.configure(state='disabled')

            btn_dn = self._make_button(row, "▼", lambda idx=i: self._output_move(idx, 1),
                                       kind='secondary', compact=True)
            btn_dn.pack(side='left', padx=1)
            if i == len(self.output_sources) - 1:
                btn_dn.configure(state='disabled')

    def _output_move(self, idx, delta):
        j = idx + delta
        if j < 0 or j >= len(self.output_sources):
            return
        current_names = [v.get() for v in self.output_name_vars]
        current_names[idx], current_names[j] = current_names[j], current_names[idx]
        self.output_sources[idx], self.output_sources[j] = \
            self.output_sources[j], self.output_sources[idx]
        self._render_output_rows(current_names)

    def _make_button(self, parent, text, command, kind='secondary', compact=False, accent=False):
        if accent:
            kind = 'primary'
        return UiButton(parent, text, command, kind=kind, compact=compact)

    def _select_theme_label(self, label):
        self.theme_var.set(label)
        self.on_theme_selected()

    def _toggle_settings(self):
        self._settings_open = not self._settings_open
        self._apply_settings_visibility()

    def _apply_settings_visibility(self):
        if not hasattr(self, 'sidebar') or not self.sidebar.winfo_exists():
            return
        if self._settings_open:
            self.sidebar.pack(side='left', fill='y', before=self.term_frame, padx=(0, 12))
            if hasattr(self, 'btn_settings') and self.btn_settings.winfo_exists():
                self.btn_settings.configure(text="Скрыть настройки")
        else:
            self.sidebar.pack_forget()
            if hasattr(self, 'btn_settings') and self.btn_settings.winfo_exists():
                self.btn_settings.configure(text="Настройки")

    def _load_settings_to_vars(self):
        self.vars['base_file'].set(resolve_base_file(self.settings))

        b = self.settings['base']
        for key in ('article', 'barcode', 'items_per_box', 'type', 'description', 'address'):
            field = b.get(key) or {}
            self.vars[f'base_{key}_name'].set(field.get('name', ''))
            pos = field.get('pos')
            self.vars[f'base_{key}_pos'].set('' if pos is None else str(pos))

        self.article_mode_var.set(ARTICLE_MODE_LABELS[normalize_article_mode(
            self.settings.get('article_mode'))])
        self.address_mode_var.set(ADDRESS_MODE_LABELS[normalize_address_mode(
            self.settings.get('address_mode'))])
        self.address_sep_var.set(normalize_address_separator(
            self.settings.get('address_separator')))
        sort_cfg = self.settings.get('sort') or {}
        self.sort_mode_var.set(SORT_MODE_LABELS[normalize_sort_mode(sort_cfg.get('mode'))])
        self.hyphen_split_var.set(bool(sort_cfg.get('hyphen_splits_words')))

        t = self.settings['txt']
        self.vars['txt_article_pos'].set(str(t['article']['pos']))
        self.vars['txt_description_pos'].set(str(t['description']['pos']))
        self.vars['txt_numbers_start_pos'].set(str(t['numbers_start']['pos']))
        self.vars['txt_boxes_num_index'].set(str(t['boxes_num_index']))
        self.vars['txt_quantity_num_index'].set(str(t['quantity_num_index']))
        self.vars['txt_units'].set(', '.join(t['units']))

        delim = self.settings['output'].get('delimiter', ';')
        self.delim_var.set(_delimiter_to_ui(delim))

        theme_id = normalize_theme(self.settings.get('theme'))
        self.theme_var.set(THEMES[theme_id]['label'])

        cols = self.settings['output']['columns']
        self.output_sources = [c['source'] for c in cols]
        current_names = [c['name'] for c in cols]
        self._render_output_rows(current_names)

    def _poll_logs(self):
        try:
            while True:
                tag, msg = _log_queue.get_nowait()
                if hasattr(self, 'terminal') and self.terminal.winfo_exists():
                    self.terminal.configure(state='normal')
                    self.terminal.insert('end', msg + '\n', (tag,))
                    self.terminal.see('end')
                    self.terminal.configure(state='disabled')
        except queue.Empty:
            pass
        except tk.TclError:
            pass
        self.after(80, self._poll_logs)

    def clear_terminal(self):
        self.terminal.configure(state='normal')
        self.terminal.delete('1.0', 'end')
        self.terminal.configure(state='disabled')

    def _set_busy(self, busy):
        self._busy = busy
        state = 'disabled' if busy else 'normal'
        if hasattr(self, 'btn_folder') and self.btn_folder.winfo_exists():
            self.btn_folder.configure(state=state)
            self.btn_files.configure(state=state)

    def _snapshot_ui(self):
        term = ''
        if hasattr(self, 'terminal') and self.terminal.winfo_exists():
            term = self.terminal.get('1.0', 'end-1c')
        names = [v.get() for v in self.output_name_vars] if self.output_name_vars else None
        try:
            self._progress_value = self.progress['value']
            self._progress_max = self.progress['maximum']
        except Exception:
            pass
        if hasattr(self, 'task_lbl') and self.task_lbl.winfo_exists():
            self._task_text = self.task_lbl.cget('text')
        if hasattr(self, 'status_base_lbl') and self.status_base_lbl.winfo_exists():
            self._base_status_text = self.status_base_lbl.cget('text')
        return term, names

    def _restore_ui(self, term, names):
        if names is not None:
            self._render_output_rows(names)
        if term:
            self.terminal.configure(state='normal')
            self.terminal.insert('end', term)
            self.terminal.see('end')
            self.terminal.configure(state='disabled')
        if self.base_cols:
            self._show_base_col_hints(self.base_cols)
        self._update_status_bar()

    def _rebuild_themed_ui(self):
        term, names = self._snapshot_ui()
        for child in self.winfo_children():
            child.destroy()
        self.configure(bg=C_BG)
        self._build_styles()
        self._build_ui()
        self.theme_var.set(THEMES[normalize_theme(self.settings.get('theme'))]['label'])
        self._restore_ui(term, names)

    def on_theme_selected(self, _event=None):
        label = self.theme_var.get()
        theme_id = THEME_BY_LABEL.get(label, 'vscode')
        if theme_id == normalize_theme(self.settings.get('theme')):
            return
        self.settings['theme'] = theme_id
        saved = load_settings()
        saved['theme'] = theme_id
        save_settings(saved)
        apply_palette(theme_id)
        self._rebuild_themed_ui()
        log_print(f"[OK] Тема: {THEMES[theme_id]['label']}")

    def on_reset_settings(self):
        current_theme = normalize_theme(self.settings.get('theme'))
        self.settings = json.loads(json.dumps(DEFAULT_SETTINGS))
        self.settings['theme'] = current_theme
        self._load_settings_to_vars()
        self._clear_base_col_hints()
        self._update_status_bar()
        log_print("[INFO] Поля сброшены к значениям по умолчанию "
                  "(нажмите «Сохранить настройки» чтобы применить)")

    def _apply_base_file_from_var(self):
        bf_input = self.vars['base_file'].get().strip()
        resolved = resolve_base_file({'base_file': bf_input})
        if not os.path.exists(resolved):
            log_print(f"[ERR] Файл базы не найден:\n{resolved}")
            return False
        if os.path.normpath(resolved) == os.path.normpath(BASE_FILE):
            self.settings['base_file'] = ''
        else:
            self.settings['base_file'] = bf_input
        save_settings(self.settings)
        self._update_status_bar()
        log_print(f"[OK] База применена: {resolved}")
        self.reload_base_thread()
        return True

    def on_choose_base_main(self):
        cur = self.vars['base_file'].get().strip()
        initial = os.path.dirname(cur) if cur and os.path.isdir(os.path.dirname(cur)) \
                  else SCRIPT_DIR
        path = filedialog.askopenfilename(
            title="Выбор файла базы данных",
            filetypes=[("Excel", "*.xlsx *.xlsm"), ("Все файлы", "*.*")],
            initialdir=initial,
        )
        if not path:
            return
        self.vars['base_file'].set(path)
        self._apply_base_file_from_var()

    def on_reset_base_main(self):
        self.vars['base_file'].set(BASE_FILE)
        self._apply_base_file_from_var()

    def on_reload_base_main(self):
        self._apply_base_file_from_var()

    def _read_all_settings_from_gui(self):
        settings = json.loads(json.dumps(self.settings))

        bf_input = self.vars['base_file'].get().strip()
        resolved_bf = resolve_base_file({'base_file': bf_input})
        if not os.path.exists(resolved_bf):
            return False, None, f"Файл базы не найден:\n{resolved_bf}"
        if os.path.normpath(resolved_bf) == os.path.normpath(BASE_FILE):
            settings['base_file'] = ''
        else:
            settings['base_file'] = bf_input

        article_mode = ARTICLE_MODE_BY_LABEL.get(self.article_mode_var.get(), 'auto')
        address_mode = ADDRESS_MODE_BY_LABEL.get(self.address_mode_var.get(), 'auto')
        settings['article_mode'] = article_mode
        settings['address_mode'] = address_mode

        required_base = ('barcode', 'items_per_box', 'type', 'description')
        optional_base = ('article', 'address')
        for key in required_base + optional_base:
            name = self.vars[f'base_{key}_name'].get().strip()
            pos_s = self.vars[f'base_{key}_pos'].get().strip()
            pos = None
            if pos_s:
                try:
                    pos = int(pos_s)
                except ValueError:
                    return False, None, f"Excel: '{key}' позиция должна быть числом"
                if pos < 1:
                    return False, None, f"Excel: '{key}' позиция должна быть >= 1"
            if key in required_base and not name and pos is None:
                return False, None, f"Excel: '{key}' должен быть задан name или pos"
            settings['base'][key] = {'name': name, 'pos': pos}

        sep = self.address_sep_var.get()
        if sep == '':
            return False, None, "Адрес: разделитель не может быть пустым"
        settings['address_separator'] = sep
        settings['sort'] = {
            'mode': SORT_MODE_BY_LABEL.get(self.sort_mode_var.get(), 'article'),
            'hyphen_splits_words': bool(self.hyphen_split_var.get()),
        }

        def parse_int(key, label):
            v = self.vars[key].get().strip()
            try:
                n = int(v)
            except ValueError:
                return None, f"TXT: '{label}' должно быть целым числом"
            if n < 0:
                return None, f"TXT: '{label}' не может быть отрицательным"
            return n, None

        for field, label in [('article', 'Позиция артикула'),
                             ('description', 'Позиция описания')]:
            pos, err = parse_int(f'txt_{field}_pos', label)
            if err: return False, None, err
            settings['txt'][field] = {'pos': pos}

        for key, label in [('txt_numbers_start_pos', 'Начало чисел'),
                           ('txt_boxes_num_index', 'Индекс «Короба»'),
                           ('txt_quantity_num_index', 'Индекс «Штуки»')]:
            n, err = parse_int(key, label)
            if err: return False, None, err

        settings['txt']['numbers_start']['pos'] = int(
            self.vars['txt_numbers_start_pos'].get().strip())
        settings['txt']['boxes_num_index'] = int(
            self.vars['txt_boxes_num_index'].get().strip())
        settings['txt']['quantity_num_index'] = int(
            self.vars['txt_quantity_num_index'].get().strip())

        if settings['txt']['numbers_start']['pos'] <= settings['txt']['article']['pos']:
            return False, None, "TXT: «Начало чисел» должно быть ПОСЛЕ позиции артикула"

        settings['txt']['units'] = [
            u.strip() for u in self.vars['txt_units'].get().split(',') if u.strip()
        ]

        delim, err = _delimiter_from_ui(self.delim_var.get())
        if err:
            return False, None, f"CSV: {err}"
        settings['output']['delimiter'] = delim

        out_cols = []
        used_sources = set()
        for i, src in enumerate(self.output_sources):
            name = self.output_name_vars[i].get().strip()
            if not name:
                continue
            if src in used_sources:
                return False, None, f"CSV: источник '{src}' использован дважды"
            used_sources.add(src)
            out_cols.append({'name': name, 'source': src})

        if not out_cols:
            return False, None, "CSV: все колонки имеют пустые имена — нечего выводить"

        settings['output']['columns'] = out_cols
        settings['theme'] = normalize_theme(self.settings.get('theme'))
        return True, settings, None

    def on_save_settings(self):
        ok, new_settings, err = self._read_all_settings_from_gui()
        if not ok:
            log_print(f"[ERR] {err}")
            return
        self.settings = new_settings
        save_settings(self.settings)
        delim = self.settings['output']['delimiter']
        log_print(f"[OK] Настройки сохранены. CSV разделитель: {_delimiter_display(delim)}")
        log_print(f"[OK] Файл базы: {resolve_base_file(self.settings)}")
        self._update_status_bar()
        self.reload_base_thread()

    def on_test_file(self):
        ok, new_settings, err = self._read_all_settings_from_gui()
        if not ok:
            log_print(f"[ERR] {err}")
            return

        path = filedialog.askopenfilename(
            title="Тестовый TXT-файл заказа",
            filetypes=[("Текстовые файлы", "*.txt"), ("Все файлы", "*.*")]
        )
        if not path:
            return

        log_print("")
        log_print("=" * 60)
        log_print(f"[TEST] Предпросмотр: {os.path.basename(path)}")
        log_print("=" * 60)

        try:
            for tag, text in preview_txt_file(path, new_settings):
                log_print(text, tag=tag)
        except Exception as e:
            log_print(f"[ERR] Ошибка предпросмотра: {e}")

        log_print("=" * 60)
        log_print("[TEST] Конец предпросмотра")

    def reload_base_thread(self):
        if self.worker and self.worker.is_alive():
            log_print("[WARN] Дождитесь окончания текущей операции")
            return
        self._base_status_text = "База: загрузка..."
        self._base_status_kind = "loading"
        if hasattr(self, 'status_base_lbl') and self.status_base_lbl.winfo_exists():
            self.status_base_lbl.configure(text="База: загрузка...", fg=C_HEADER_WARN)
        self.worker = threading.Thread(target=self._reload_base_worker, daemon=True)
        self.worker.start()

    def _reload_base_worker(self):
        try:
            base_file = resolve_base_file(self.settings)
            log_print(f"[FILE] Загрузка базы: {base_file}")
            catalog, cols = load_base(base_file, self.settings)
            self.base = catalog
            self.base_loaded = True
            self.base_cols = cols
            self.base_info = catalog
            stats = catalog['stats']
            art_label = ARTICLE_MODE_LABELS[catalog['article_mode']]
            addr_label = 'адреса есть' if catalog['address_enabled'] else 'адресов нет'
            self._base_status_text = (
                f"База: {stats['products']} тов. | {art_label} | {addr_label}")
            self._base_status_kind = "ok"
            self.after(0, lambda: self._apply_base_status())
            self.after(0, lambda: self._show_base_col_hints(cols))
            log_print(f"[OK] База загружена: {stats['products']} товаров, "
                      f"{stats['total']} строк со штрихкодом")
            log_print(f"[OK] Артикулы: {art_label}. "
                      f"С артикулом: {stats['article_filled']}, "
                      f"пустых: {stats['article_empty']}, "
                      f"всего: {stats['total']}")
            log_print(f"[OK] Адреса: {addr_label}. "
                      f"С адресом: {stats['address_filled']}, "
                      f"пустых: {stats['address_empty']}")
        except Exception as e:
            self.base_loaded = False
            self.base_cols = {}
            self.base_info = {}
            self._base_status_text = "База: ОШИБКА загрузки"
            self._base_status_kind = "error"
            self.after(0, lambda: self._apply_base_status())
            self.after(0, self._clear_base_col_hints)
            log_print(f"[ERR] Не удалось загрузить базу: {e}")

    def _header_status_color(self):
        return {
            "ok": C_HEADER_OK,
            "error": C_HEADER_ERR,
        }.get(self._base_status_kind, C_HEADER_WARN)

    def _apply_base_status(self):
        if hasattr(self, 'status_base_lbl') and self.status_base_lbl.winfo_exists():
            self.status_base_lbl.configure(
                text=self._base_status_text, fg=self._header_status_color())

    def on_process_folder(self):
        if not self._check_base():
            return
        folder = filedialog.askdirectory(title="Каталог с TXT-файлами заказов")
        if not folder:
            return
        files = sorted(
            os.path.join(folder, n) for n in os.listdir(folder)
            if n.lower().endswith('.txt') and os.path.isfile(os.path.join(folder, n))
        )
        if not files:
            log_print("[WARN] В каталоге нет *.txt файлов")
            return
        self._start_batch(files)

    def on_process_files(self):
        if not self._check_base():
            return
        files = filedialog.askopenfilenames(
            title="Файлы заказов (TXT)",
            filetypes=[("Текстовые файлы", "*.txt"), ("Все файлы", "*.*")]
        )
        if not files:
            return
        self._start_batch(list(files))

    def _check_base(self):
        if not self.base_loaded:
            log_print("[ERR] База ещё не загружена или ошибка загрузки. "
                      "Нажмите «Перезагрузить базу».")
            return False
        return True

    def _start_batch(self, files):
        if self.worker and self.worker.is_alive():
            log_print("[WARN] Уже выполняется операция")
            return
        self._set_busy(True)
        self._progress_max = len(files)
        self._progress_value = 0
        self.progress.configure(maximum=len(files), value=0)
        self.worker = threading.Thread(target=self._batch_worker, args=(files,), daemon=True)
        self.worker.start()

    def _batch_worker(self, files):
        def cb(idx, total, name):
            self.after(0, lambda: self._update_progress(idx, total, name))

        try:
            process_batch(files, self.base, self.settings, progress_cb=cb)
            self._task_text = "Готово"
            self.after(0, self._mark_batch_done)
        except Exception as e:
            log_print(f"[ERR] Ошибка пакетной обработки: {e}")
        finally:
            self.after(0, lambda: self._set_busy(False))

    def _mark_batch_done(self):
        if hasattr(self, 'task_lbl') and self.task_lbl.winfo_exists():
            self.task_lbl.configure(text="Готово")

    def _update_progress(self, idx, total, name):
        self._progress_value = idx
        self._progress_max = total
        self._task_text = f"Обработка {idx}/{total}: {name}"
        if hasattr(self, 'progress') and self.progress.winfo_exists():
            self.progress.configure(value=idx)
        if hasattr(self, 'task_lbl') and self.task_lbl.winfo_exists():
            self.task_lbl.configure(text=self._task_text)

    def on_open_output(self):
        today_dir = os.path.join(OUTPUT_DIR, datetime.now().strftime("%d.%m.%Y"))
        target = today_dir if os.path.exists(today_dir) else OUTPUT_DIR
        try:
            if sys.platform.startswith('win'):
                os.startfile(target)
            else:
                log_print(f"[INFO] Папка результатов: {target}")
        except Exception as e:
            log_print(f"[WARN] Не удалось открыть папку: {e}")


if __name__ == "__main__":
    app = dark_parser_app()
    app.mainloop()
