#!/usr/bin/env python3
"""
DNDC Calibration Studio
========================
A Bayesian-optimization GUI for calibrating the DNDC biogeochemical model.

The tool wraps scikit-optimize (gp_minimize) around repeated DNDC95.exe runs,
automatically tuning user-selected .dnd parameters to minimise RMSE between
modelled and observed data for any of the 15 standard DNDC output CSV files.

Key features
------------
* 3-stage target selector  — File → Parameter → Depth / Crop
* Searchable combo-boxes with type-to-filter
* Dark / light theme toggle  (Ctrl+T)
* DPI-aware scaling + Ctrl+/- zoom
* Per-iteration .dnd backups and output snapshots
* Excel report with charts on completion
* Crop-block discovery & tied crop parameters (v4) — calibrate one value per
  (crop, field) and have it written to every occurrence of that crop across a
  multi-year rotation, instead of one free parameter per year

Usage
-----
    python dndc_calibration_studio.py

Requirements
------------
    pandas, numpy, scikit-optimize, openpyxl, scikit-learn, portalocker

License
-------
    MIT — see LICENSE for details.

Authors
-------
    <your name / org here>
"""

# ── Standard library ────────────────────────────────────────────────
import os
import sys
import re
import copy
import json
import time
import math
import shutil
import logging
import argparse
import tempfile
import subprocess
import threading
import statistics
from dataclasses import dataclass, field
from datetime import datetime, timezone
from collections import OrderedDict

# ── Third-party ─────────────────────────────────────────────────────
import numpy as np
import pandas as pd
import yaml
import portalocker
from scipy.stats import norm, qmc
from skopt import gp_minimize
from skopt.space import Real, Categorical, Space
from skopt.sampler.base import InitialPointGenerator
from sklearn.utils import check_random_state
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.legend import Legend
from openpyxl.styles import PatternFill
from sklearn.metrics import mean_squared_error, mean_absolute_error, r2_score
from sklearn.linear_model import LinearRegression

# ── GUI (imported lazily-safe; headless mode never builds a window) ──
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

try:
    import ctypes
except Exception:  # pragma: no cover - non-Windows / stripped builds
    ctypes = None

# ── Logging ─────────────────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s",
)

# Tool version string — recorded in run_config.json / run_summary.json as
# part of every run's provenance record (Task 5).
TOOL_VERSION = "4.0.0"


# ====================================================================
#  PyInstaller resource helper
# ====================================================================
def resource_path(relative_path: str) -> str:
    """Return the absolute path to a resource, works for dev and PyInstaller."""
    try:
        base_path = sys._MEIPASS
    except AttributeError:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)


# ====================================================================
#  Global state
# ====================================================================
ROOT_FOLDER = r"C:\DNDC"

stop_calibration_flag: bool = False
calibration_thread: threading.Thread | None = None
last_results_dir: str | None = None  # results_dir of the most recently run/started calibration

# Keeps the single-instance lock held for the whole process lifetime.
_lock_file_handle = None

# ── Headless / logging plumbing (Task 5) ────────────────────────────
# HEADLESS is True when the tool runs from the command line (--config /
# --selftest) with no Tk window. UI-only calls (root.after, widget access)
# must no-op in that mode; the guards below and _ui_call() enforce that.
HEADLESS: bool = False

# The log sink is a single callable(str). By default it prints and, if a run
# log file is open, mirrors there. create_ui() overrides it to also append to
# the Text widget, so log_message() itself never touches Tk directly.
_run_log_file = None            # open file handle for results_dir/run.log, or None


def _default_log_sink(message: str) -> None:
    """Print to stdout and mirror to the run log file if one is open.

    Robust against a legacy console encoding (Windows cp1252): the log uses ✓/✗/
    °/µ etc., which would otherwise raise UnicodeEncodeError and abort a headless
    run. Unencodable characters are replaced rather than crashing.
    """
    try:
        print(message, flush=True)
    except UnicodeEncodeError:
        enc = (sys.stdout.encoding or "utf-8")
        sys.stdout.write(message.encode(enc, "replace").decode(enc) + "\n")
        sys.stdout.flush()
    if _run_log_file is not None:
        try:
            _run_log_file.write(message + "\n")
            _run_log_file.flush()
        except Exception:
            pass


_log_sink = _default_log_sink


def _open_run_log(results_dir: str) -> None:
    """Open results_dir/run.log for mirroring; failures are non-fatal."""
    global _run_log_file
    try:
        os.makedirs(results_dir, exist_ok=True)
        _run_log_file = open(os.path.join(results_dir, "run.log"), "a", encoding="utf-8")
    except Exception:
        _run_log_file = None


def _ui_call(fn, *args) -> None:
    """Schedule *fn(*args)* on the Tk main loop, or no-op when headless.

    Worker-thread code uses this instead of touching ``root.after`` directly so
    the same engine runs unchanged with or without a window.
    """
    if HEADLESS or root is None:
        return
    try:
        root.after(0, lambda: fn(*args))
    except Exception:
        pass


# Forward-declared so module-level UI helpers referencing them never NameError
# in headless mode (create_ui rebinds them to the real Tk widgets).
root = None
log_display = None
progress_bar = None
progress_label = None
crop_params_container = None    # ScrollableFrame — Crop Parameters card (v4 Task E)
crop_params_status = None
crop_group_panels: list = []


def _set_progress(pct: float) -> None:
    """Update the progress bar/label on the Tk thread; no-op when headless."""
    if HEADLESS or root is None:
        return

    def _do():
        try:
            progress_bar.set_value(pct)
            progress_label.config(text=f"{pct:.0f}%")
        except Exception:
            pass
    try:
        root.after(0, _do)
    except Exception:
        pass


# ====================================================================
#  DPI / Scaling engine
# ====================================================================
base_dpi_scale: float = 1.0
user_zoom: float = 1.0


def _detect_dpi_scale() -> None:
    """Read the system DPI and set *base_dpi_scale* accordingly."""
    global base_dpi_scale
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass
    try:
        hdc = ctypes.windll.user32.GetDC(0)
        dpi = ctypes.windll.gdi32.GetDeviceCaps(hdc, 88)
        ctypes.windll.user32.ReleaseDC(0, hdc)
        base_dpi_scale = dpi / 96.0
    except Exception:
        base_dpi_scale = 1.0


_detect_dpi_scale()


def _scale_factor() -> float:
    """Combined DPI × user-zoom multiplier."""
    return base_dpi_scale * user_zoom


def S(val: int | float) -> int:
    """Scale an integer pixel value."""
    return int(val * _scale_factor())


def SF(base_size: int) -> int:
    """Scale a font size, clamped to a minimum of 7."""
    return max(7, int(base_size * _scale_factor()))


# ── Font catalogue ──────────────────────────────────────────────────
_FONT_DEFS = {
    "heading_xl": ("Segoe UI", 22, "bold"),
    "heading_lg": ("Segoe UI", 16, "bold"),
    "heading_md": ("Segoe UI", 13, "bold"),
    "heading_sm": ("Segoe UI", 11, "bold"),
    "body":       ("Segoe UI", 10),
    "body_sm":    ("Segoe UI", 9),
    "mono":       ("Cascadia Code", 9),
    "mono_sm":    ("Cascadia Code", 8),
    "label":      ("Segoe UI", 10),
    "label_bold": ("Segoe UI", 10, "bold"),
    "button":     ("Segoe UI", 10, "bold"),
    "button_sm":  ("Segoe UI", 9, "bold"),
    "tag":        ("Segoe UI", 8, "bold"),
}


def F(key: str) -> tuple:
    """Return a scaled (family, size[, weight]) font tuple."""
    family, size, *rest = _FONT_DEFS.get(key, _FONT_DEFS["body"])
    return (family, SF(size), *rest)


# ── Widget rescale registry ─────────────────────────────────────────
_scalable_widgets: list = []


def _register(widget):
    """Register a custom widget so it is rescaled on zoom changes."""
    _scalable_widgets.append(widget)
    return widget


def _labeled(parent, text, font_tag, **kw):
    """Create a tk.Label that remembers its font_tag for rescaling."""
    lbl = tk.Label(parent, text=text, font=F(font_tag), **kw)
    lbl._font_tag = font_tag
    return lbl


# ====================================================================
#  Zoom controls
# ====================================================================
def zoom_in(event=None):
    global user_zoom
    user_zoom = min(2.5, round(user_zoom + 0.1, 1))
    _apply_zoom()


def zoom_out(event=None):
    global user_zoom
    user_zoom = max(0.5, round(user_zoom - 0.1, 1))
    _apply_zoom()


def reset_zoom(event=None):
    global user_zoom
    user_zoom = 1.0
    _apply_zoom()


def _apply_zoom():
    log_message(
        f"  Zoom: {user_zoom:.1f}x  ·  DPI: {base_dpi_scale:.2f}x"
        f"  ·  Effective: {_scale_factor():.2f}x"
    )
    _walk_rescale(root)
    for w in _scalable_widgets:
        try:
            w.rescale()
        except Exception:
            pass


def _walk_rescale(widget):
    """Recursively update fonts on all child widgets."""
    try:
        if isinstance(widget, tk.Label) and hasattr(widget, "_font_tag"):
            widget.config(font=F(widget._font_tag))
        elif isinstance(widget, tk.Entry):
            widget.config(font=F("body"))
        elif isinstance(widget, tk.Text):
            widget.config(font=F("mono"))
        elif isinstance(widget, ttk.Combobox):
            widget.config(font=F("body"))
    except Exception:
        pass
    try:
        for child in widget.winfo_children():
            _walk_rescale(child)
    except Exception:
        pass


# ====================================================================
#  Dual theme system  (Dark / Light)
# ====================================================================
DARK_THEME = {
    "bg_primary":    "#10131a",
    "bg_secondary":  "#181c27",
    "bg_tertiary":   "#212636",
    "bg_input":      "#1a1e2a",
    "bg_log":        "#0c0e14",
    "border":        "#2e3446",
    "border_focus":  "#3b82f6",
    "border_hover":  "#3d4456",
    "border_input":  "#363c50",
    "text_primary":  "#edf0f7",
    "text_secondary":"#a0a8be",
    "text_tertiary": "#6b7280",
    "text_on_accent":"#ffffff",
    "accent":        "#06b6d4",
    "accent_hover":  "#0891b2",
    "accent_muted":  "#164e63",
    "success":       "#10b981",
    "success_hover": "#059669",
    "danger":        "#ef4444",
    "danger_hover":  "#dc2626",
    "toggle_on":     "#10b981",
    "toggle_off":    "#3d4456",
    "toggle_knob":   "#ffffff",
    "progress_bg":   "#252a38",
    "progress_fill": "#06b6d4",
    "scrollbar_bg":  "#181c27",
    "scrollbar_fg":  "#363c50",
    "scrollbar_act": "#4a5168",
}

LIGHT_THEME = {
    "bg_primary":    "#f0f2f5",
    "bg_secondary":  "#ffffff",
    "bg_tertiary":   "#e8ebf0",
    "bg_input":      "#f7f8fa",
    "bg_log":        "#fafbfc",
    "border":        "#d1d5db",
    "border_focus":  "#3b82f6",
    "border_hover":  "#b0b6c2",
    "border_input":  "#c8cdd6",
    "text_primary":  "#1a1d27",
    "text_secondary":"#4b5563",
    "text_tertiary": "#9ca3af",
    "text_on_accent":"#ffffff",
    "accent":        "#0891b2",
    "accent_hover":  "#0e7490",
    "accent_muted":  "#cffafe",
    "success":       "#059669",
    "success_hover": "#047857",
    "danger":        "#dc2626",
    "danger_hover":  "#b91c1c",
    "toggle_on":     "#10b981",
    "toggle_off":    "#d1d5db",
    "toggle_knob":   "#ffffff",
    "progress_bg":   "#e5e7eb",
    "progress_fill": "#0891b2",
    "scrollbar_bg":  "#f0f2f5",
    "scrollbar_fg":  "#c8cdd6",
    "scrollbar_act": "#a0a8be",
}

COLORS: dict = dict(DARK_THEME)
_is_dark: bool = True


def toggle_theme():
    """Switch between dark and light themes."""
    global _is_dark
    _is_dark = not _is_dark
    COLORS.update(DARK_THEME if _is_dark else LIGHT_THEME)
    _apply_theme()


def _apply_theme():
    """Propagate colour changes to every widget."""
    _walk_retheme(root)
    for w in _scalable_widgets:
        try:
            w.rescale()
        except Exception:
            pass
    _apply_ttk_styles()
    log_message(f"  Theme: {'Dark' if _is_dark else 'Light'}")


def _apply_ttk_styles():
    """Configure ttk styles for the current theme colours."""
    sty = ttk.Style()
    # Combo-box styles
    for name in ("Modern.TCombobox", "Search.TCombobox"):
        sty.configure(
            name,
            fieldbackground=COLORS["bg_input"],
            background=COLORS["bg_tertiary"],
            foreground=COLORS["text_primary"],
            arrowcolor=COLORS["text_secondary"],
            bordercolor=COLORS["border_input"],
            lightcolor=COLORS["border_input"],
            darkcolor=COLORS["border_input"],
            selectbackground=COLORS["accent_muted"],
            selectforeground=COLORS["text_primary"],
            padding=(S(8), S(5)),
        )
        sty.map(
            name,
            fieldbackground=[("readonly", COLORS["bg_input"])],
            foreground=[("readonly", COLORS["text_primary"])],
            bordercolor=[("focus", COLORS["border_focus"])],
        )
    # Scrollbar style
    sty.configure(
        "Dark.Vertical.TScrollbar",
        background=COLORS["scrollbar_fg"],
        troughcolor=COLORS["scrollbar_bg"],
        bordercolor=COLORS["scrollbar_bg"],
        arrowcolor=COLORS["text_secondary"],
        relief="flat",
        borderwidth=0,
    )
    sty.map(
        "Dark.Vertical.TScrollbar",
        background=[
            ("active", COLORS["scrollbar_act"]),
            ("!active", COLORS["scrollbar_fg"]),
        ],
    )


def _walk_retheme(widget):
    """Recursively update background / foreground on all children."""
    try:
        wtype = widget.winfo_class()
        if wtype == "Frame":
            try:
                old_bg = widget.cget("bg")
            except Exception:
                old_bg = ""
            if old_bg in (DARK_THEME["bg_secondary"], LIGHT_THEME["bg_secondary"]):
                widget.config(bg=COLORS["bg_secondary"])
            elif old_bg in (DARK_THEME["accent_muted"], LIGHT_THEME["accent_muted"]):
                widget.config(bg=COLORS["accent_muted"])
            else:
                widget.config(bg=COLORS["bg_primary"])
        elif wtype == "Label":
            parent_bg = COLORS["bg_primary"]
            try:
                parent_bg = widget.master.cget("bg")
            except Exception:
                pass
            widget.config(bg=parent_bg)
            fg = widget.cget("fg")
            for old_dark, old_light, new in [
                (DARK_THEME["text_primary"],   LIGHT_THEME["text_primary"],   COLORS["text_primary"]),
                (DARK_THEME["text_secondary"], LIGHT_THEME["text_secondary"], COLORS["text_secondary"]),
                (DARK_THEME["text_tertiary"],  LIGHT_THEME["text_tertiary"],  COLORS["text_tertiary"]),
                (DARK_THEME["accent"],         LIGHT_THEME["accent"],         COLORS["accent"]),
            ]:
                if fg in (old_dark, old_light):
                    widget.config(fg=new)
                    break
        elif wtype == "Entry":
            widget.config(
                bg=COLORS["bg_input"],
                fg=COLORS["text_primary"],
                insertbackground=COLORS["accent"],
                highlightbackground=COLORS["border_input"],
                highlightcolor=COLORS["border_focus"],
            )
        elif wtype == "Text":
            widget.config(
                bg=COLORS["bg_log"],
                fg=COLORS["text_secondary"],
                insertbackground=COLORS["accent"],
                highlightbackground=COLORS["border_input"],
            )
    except Exception:
        pass
    try:
        for child in widget.winfo_children():
            _walk_retheme(child)
    except Exception:
        pass


# ====================================================================
#  Custom widgets
# ====================================================================
class ModernCard(tk.Frame):
    """A bordered card container with an optional icon + title header."""

    def __init__(self, parent, title=None, icon=None, **kwargs):
        super().__init__(
            parent,
            bg=COLORS["bg_secondary"],
            highlightbackground=COLORS["border"],
            highlightthickness=1,
            **kwargs,
        )
        if title:
            header = tk.Frame(self, bg=COLORS["bg_secondary"])
            header.pack(fill=tk.X, padx=S(20), pady=(S(14), S(6)))
            text = f"{icon}  {title}" if icon else title
            _labeled(
                header, text, "heading_md",
                bg=COLORS["bg_secondary"], fg=COLORS["text_primary"],
            ).pack(side=tk.LEFT)


class ModernButton(tk.Canvas):
    """A rounded, hover-aware button drawn on a Canvas."""

    _STYLE_MAP = {
        "primary":   lambda C: (C["accent"],      C["accent_hover"],  "#ffffff", ""),
        "success":   lambda C: (C["success"],      C["success_hover"], "#ffffff", ""),
        "danger":    lambda C: (C["danger"],       C["danger_hover"],  "#ffffff", ""),
        "ghost":     lambda C: (C["bg_tertiary"],  C["border_hover"],  C["text_primary"], C["border"]),
        "outline":   lambda C: ("transparent",     C["bg_tertiary"],   C["accent"],       C["accent"]),
        "secondary": lambda C: (C["bg_tertiary"],  C["border_hover"],  C["text_primary"], C["border"]),
    }

    def __init__(
        self, parent, text, command=None, style="primary",
        width=140, height=38, icon=None, **kwargs,
    ):
        self._base_w, self._base_h = width, height
        w, h = S(width), S(height)
        super().__init__(
            parent, width=w, height=h,
            bg=parent.cget("bg"), highlightthickness=0, **kwargs,
        )
        self._command = command
        self._icon = icon
        self._label = text
        self._text = f"{icon} {text}" if icon else text
        self._style_name = style
        self._width, self._height = w, h
        self._hovered, self._pressed = False, False

        self._refresh_colors()
        self._draw()

        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)
        self.bind("<ButtonPress-1>", self._on_press)
        self.bind("<ButtonRelease-1>", self._on_release)

    # ── public API ──────────────────────────────────────────────────
    def update_button(self, text=None, style=None, icon=None, command=None):
        """Change label, style, icon, or command after creation."""
        if text is not None:
            self._label = text
        if icon is not None:
            self._icon = icon
        if text is not None or icon is not None:
            self._text = f"{self._icon} {self._label}" if self._icon else self._label
        if style is not None:
            self._style_name = style
        if command is not None:
            self._command = command
        self._refresh_colors()
        self._draw()

    def rescale(self):
        self._width, self._height = S(self._base_w), S(self._base_h)
        self.config(width=self._width, height=self._height)
        self._refresh_colors()
        try:
            self.config(bg=self.master.cget("bg"))
        except Exception:
            pass
        self._draw()

    # ── internals ───────────────────────────────────────────────────
    def _refresh_colors(self):
        resolver = self._STYLE_MAP.get(self._style_name, self._STYLE_MAP["primary"])
        self._bg, self._hover_bg, self._fg, self._outline = resolver(COLORS)

    def _draw(self):
        self.delete("all")
        r, w, h = S(6), self._width, self._height
        bg = self._hover_bg if self._hovered else self._bg
        if bg == "transparent":
            bg = self.master.cget("bg")
        outline = self._outline if (self._outline and not self._hovered) else ""
        self._rrect(1, 1, w - 1, h - 1, r, fill=bg, outline=outline, width=1)
        font = F("button") if self._base_w >= 120 else F("button_sm")
        self.create_text(w / 2, h / 2, text=self._text, font=font, fill=self._fg)

    def _rrect(self, x1, y1, x2, y2, r, **kw):
        pts = [
            x1 + r, y1, x2 - r, y1, x2, y1, x2, y1 + r,
            x2, y2 - r, x2, y2, x2 - r, y2, x1 + r, y2,
            x1, y2, x1, y2 - r, x1, y1 + r, x1, y1,
        ]
        return self.create_polygon(pts, smooth=True, **kw)

    def _on_enter(self, _):
        self._hovered = True
        self._draw()
        self.config(cursor="hand2")

    def _on_leave(self, _):
        self._hovered = False
        self._draw()

    def _on_press(self, _):
        self._pressed = True

    def _on_release(self, _):
        if self._pressed and self._hovered and self._command:
            self._command()
        self._pressed = False


class ModernEntry(tk.Frame):
    """An entry field with placeholder text support."""

    def __init__(self, parent, width=45, placeholder="", **kwargs):
        super().__init__(parent, bg=parent.cget("bg"))
        self.entry = tk.Entry(
            self, width=width,
            bg=COLORS["bg_input"], fg=COLORS["text_primary"],
            insertbackground=COLORS["accent"], font=F("body"),
            relief="flat", bd=0,
            highlightbackground=COLORS["border_input"],
            highlightcolor=COLORS["border_focus"],
            highlightthickness=1,
        )
        self.entry.pack(padx=0, pady=0, ipady=S(5), ipadx=S(6))

        self._placeholder = placeholder
        self._has_placeholder = False
        if placeholder:
            self._show_placeholder()
            self.entry.bind("<FocusIn>", self._on_focus_in)
            self.entry.bind("<FocusOut>", self._on_focus_out)

    # Forward common Entry methods
    def get(self):
        return "" if self._has_placeholder else self.entry.get()

    def delete(self, *a):
        self.entry.delete(*a)

    def insert(self, *a):
        if self._has_placeholder:
            self.entry.delete(0, tk.END)
            self.entry.config(fg=COLORS["text_primary"])
            self._has_placeholder = False
        self.entry.insert(*a)

    def rescale(self):
        self.entry.config(font=F("body"))

    # Placeholder logic
    def _show_placeholder(self):
        self.entry.insert(0, self._placeholder)
        self.entry.config(fg=COLORS["text_tertiary"])
        self._has_placeholder = True

    def _on_focus_in(self, _):
        if self._has_placeholder:
            self.entry.delete(0, tk.END)
            self.entry.config(fg=COLORS["text_primary"])
            self._has_placeholder = False

    def _on_focus_out(self, _):
        if not self.entry.get():
            self._show_placeholder()


class ModernCombobox(ttk.Combobox):
    """A themed ttk Combobox."""

    def __init__(self, parent, **kwargs):
        super().__init__(parent, style="Modern.TCombobox", **kwargs)


class SearchableCombobox(ttk.Combobox):
    """Combobox with type-to-filter search capability."""

    def __init__(self, parent, **kwargs):
        super().__init__(parent, style="Search.TCombobox", **kwargs)
        self._all_items: list[tuple[str, str]] = []
        self._display_to_key: dict[str, str] = {}
        self._key_to_display: dict[str, str] = {}
        self.bind("<KeyRelease>", self._on_key_release)

    def set_items(self, key_display_pairs):
        """Populate with (key, display_text) pairs."""
        self._all_items = list(key_display_pairs)
        self._display_to_key = {d: k for k, d in self._all_items}
        self._key_to_display = {k: d for k, d in self._all_items}
        self["values"] = [d for _, d in self._all_items]
        self.set("")

    def get_selected_key(self) -> str:
        return self._display_to_key.get(self.get().strip(), "")

    def set_by_key(self, key: str):
        self.set(self._key_to_display.get(key, ""))

    def clear(self):
        self["values"] = []
        self._all_items = []
        self._display_to_key = {}
        self._key_to_display = {}
        self.set("")

    def _on_key_release(self, event):
        if event.keysym in (
            "Up", "Down", "Left", "Right", "Return",
            "Tab", "Escape", "Shift_L", "Shift_R",
            "Control_L", "Control_R",
        ):
            return
        typed = self.get().strip().lower()
        if not typed:
            self["values"] = [d for _, d in self._all_items]
        else:
            filtered = [d for _, d in self._all_items if typed in d.lower()]
            self["values"] = filtered if filtered else [d for _, d in self._all_items]


class ModernProgressBar(tk.Canvas):
    """A slim, themed progress bar."""

    def __init__(self, parent, height=6, **kwargs):
        self._base_h = height
        h = S(height)
        super().__init__(
            parent, height=h, bg=parent.cget("bg"), highlightthickness=0, **kwargs,
        )
        self._height = h
        self._value = 0
        self.bind("<Configure>", lambda _: self._draw())

    def set_value(self, v: float):
        self._value = max(0, min(100, v))
        self._draw()

    def rescale(self):
        self._height = S(self._base_h)
        self.config(height=self._height)
        self._draw()

    def _draw(self):
        self.delete("all")
        w, h = self.winfo_width(), self._height
        if w < 10:
            return
        r = h // 2
        self._rrect(0, 0, w, h, r, fill=COLORS["progress_bg"])
        if self._value > 0:
            fill_w = max(h, (self._value / 100) * w)
            self._rrect(0, 0, fill_w, h, r, fill=COLORS["progress_fill"])

    def _rrect(self, x1, y1, x2, y2, r, **kw):
        pts = [
            x1 + r, y1, x2 - r, y1, x2, y1, x2, y1 + r,
            x2, y2 - r, x2, y2, x2 - r, y2, x1 + r, y2,
            x1, y2, x1, y2 - r, x1, y1 + r, x1, y1,
        ]
        return self.create_polygon(pts, smooth=True, **kw)


class ModernToggle(tk.Canvas):
    """A sliding on/off toggle switch with an optional text label."""

    def __init__(self, parent, text="", variable=None, **kwargs):
        self._frame = tk.Frame(parent, bg=parent.cget("bg"))
        tw, th = S(44), S(24)
        super().__init__(
            self._frame, width=tw, height=th,
            bg=parent.cget("bg"), highlightthickness=0,
        )
        self._var = variable or tk.BooleanVar(value=False)
        self._tw, self._th = tw, th
        self.pack(side=tk.LEFT)

        self._label = None
        if text:
            self._label = _labeled(
                self._frame, text, "body",
                bg=parent.cget("bg"), fg=COLORS["text_secondary"],
            )
            self._label.pack(side=tk.LEFT, padx=(S(8), 0))

        self._draw()
        self.bind("<Button-1>", self._toggle)

    @property
    def frame(self):
        return self._frame

    def get(self):
        return self._var.get()

    def set(self, value: bool):
        self._var.set(bool(value))
        self._draw()

    def rescale(self):
        self._tw, self._th = S(44), S(24)
        self.config(width=self._tw, height=self._th)
        self._draw()
        if self._label:
            self._label.config(font=F("body"))

    def _draw(self):
        self.delete("all")
        on = self._var.get()
        w, h = self._tw, self._th
        r = h // 2
        fill = COLORS["toggle_on"] if on else COLORS["toggle_off"]
        self._pill(1, 1, w - 1, h - 1, r, fill=fill, outline="")
        knob_d = int(h * 0.7)
        margin = (h - knob_d) // 2
        kx = w - margin - knob_d if on else margin
        self.create_oval(kx, margin, kx + knob_d, margin + knob_d,
                         fill=COLORS["toggle_knob"], outline="")

    def _pill(self, x1, y1, x2, y2, r, **kw):
        pts = [
            x1 + r, y1, x2 - r, y1, x2, y1, x2, y1 + r,
            x2, y2 - r, x2, y2, x2 - r, y2, x1 + r, y2,
            x1, y2, x1, y2 - r, x1, y1 + r, x1, y1,
        ]
        return self.create_polygon(pts, smooth=True, **kw)

    def _toggle(self, _=None):
        self._var.set(not self._var.get())
        self._draw()
        self.config(cursor="hand2")


class ScrollableFrame(tk.Frame):
    """A vertically-scrollable container; add children to ``.body``.

    Used by the Crop Parameters card (v4 Task E) so a long discovered-field
    list scrolls internally rather than growing the window unbounded.
    """

    def __init__(self, parent, height=220, **kwargs):
        super().__init__(parent, bg=parent.cget("bg"), **kwargs)
        self._base_h = height
        self._canvas = tk.Canvas(self, height=S(height), bg=COLORS["bg_secondary"],
                                 highlightthickness=0)
        self._vbar = ttk.Scrollbar(self, orient="vertical", command=self._canvas.yview,
                                   style="Dark.Vertical.TScrollbar")
        self.body = tk.Frame(self._canvas, bg=COLORS["bg_secondary"])
        self._window = self._canvas.create_window((0, 0), window=self.body, anchor="nw")
        self._canvas.configure(yscrollcommand=self._vbar.set)
        self._canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self._vbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.body.bind("<Configure>", lambda e: self._canvas.configure(
            scrollregion=self._canvas.bbox("all")))
        self._canvas.bind("<Configure>", lambda e: self._canvas.itemconfigure(
            self._window, width=e.width))

        # Mouse-wheel scroll: bound to the whole app only while the pointer is
        # over this canvas, so it doesn't hijack scrolling elsewhere on the page.
        self._canvas.bind("<Enter>", lambda e: self._canvas.bind_all(
            "<MouseWheel>", self._on_mousewheel))
        self._canvas.bind("<Leave>", lambda e: self._canvas.unbind_all("<MouseWheel>"))

    def _on_mousewheel(self, event):
        self._canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

    def clear(self):
        for w in self.body.winfo_children():
            w.destroy()

    def rescale(self):
        self._canvas.config(height=S(self._base_h), bg=COLORS["bg_secondary"])
        self.body.config(bg=COLORS["bg_secondary"])


class CropFieldRow(tk.Frame):
    """One continuous crop field: checkbox + range/discrete bounds + tie-count.

    Unchecked, only the current value and line count show. Checking it
    reveals two entries plus a mode toggle button between them that spells
    out its own meaning: "to" reads as "min TO max" — a continuous range the
    calibrated value can take (the default). Clicking it flips to "or",
    reading as "this OR that" — the field is calibrated as a binary choice
    between exactly the two entered values (e.g. a flag-like field such as
    Residue_left_in_field toggling 0/1), resolved to a skopt Categorical
    dimension instead of a Real range.
    """

    def __init__(self, parent, crop_id, crop_name, field_name, display_name,
                 current_value, line_numbers, default_min, default_max, **kw):
        super().__init__(parent, bg=COLORS["bg_secondary"], **kw)
        self.crop_id = crop_id
        self.crop_name = crop_name
        self.field_name = field_name
        self.default_min = default_min
        self.default_max = default_max
        self.mode = "range"
        self.var = tk.BooleanVar(value=False)

        self.cb = tk.Checkbutton(self, variable=self.var, command=self._sync_visibility,
                                 bg=COLORS["bg_secondary"], activebackground=COLORS["bg_secondary"],
                                 selectcolor=COLORS["bg_input"], bd=0, highlightthickness=0)
        self.cb.pack(side=tk.LEFT, padx=(S(4), S(4)))
        _labeled(self, display_name, "body_sm", bg=COLORS["bg_secondary"],
                fg=COLORS["text_primary"], width=26, anchor="w").pack(side=tk.LEFT, padx=(0, S(8)))

        self._range_frame = tk.Frame(self, bg=COLORS["bg_secondary"])
        self.min_entry = ModernEntry(self._range_frame, width=7)
        self.min_entry.insert(0, f"{default_min:g}")
        self.min_entry.pack(side=tk.LEFT, padx=(0, S(2)))
        # The button's own label names its mode — "to" = min-to-max range,
        # "or" = this-or-that discrete choice — so the mode is never a guess.
        self._mode_btn = ModernButton(self._range_frame, "to", self._toggle_mode,
                                      style="ghost", width=34, height=26)
        self._mode_btn.pack(side=tk.LEFT, padx=(S(2), S(2)))
        _register(self._mode_btn)
        self.max_entry = ModernEntry(self._range_frame, width=7)
        self.max_entry.insert(0, f"{default_max:g}")
        self.max_entry.pack(side=tk.LEFT, padx=(S(2), S(8)))

        self._cur_label = _labeled(
            self, f"cur {current_value:g}  ·  {len(line_numbers)} line(s)", "body_sm",
            bg=COLORS["bg_secondary"], fg=COLORS["text_tertiary"])
        self._cur_label.pack(side=tk.LEFT)

        self._sync_visibility()

    def _toggle_mode(self):
        self.mode = "discrete" if self.mode == "range" else "range"
        self._mode_btn.update_button(text="or" if self.mode == "discrete" else "to")

    def _sync_visibility(self):
        if self.var.get():
            self._range_frame.pack(side=tk.LEFT, padx=(0, S(8)), before=self._cur_label)
        else:
            self._range_frame.pack_forget()

    def get(self) -> dict | None:
        if not self.var.get():
            return None
        try:
            v1, v2 = float(self.min_entry.get()), float(self.max_entry.get())
        except Exception:
            return None
        entry = {"name": f"{self.crop_name}_{self.field_name}", "crop_id": self.crop_id,
                "field": self.field_name, "mode": self.mode}
        if self.mode == "discrete":
            entry["choices"] = [v1, v2]
        else:
            entry["min"], entry["max"] = min(v1, v2), max(v1, v2)
        return entry

    def set_selected(self, cfg_entry: dict):
        self.var.set(True)
        self.mode = cfg_entry.get("mode", "range")
        self._mode_btn.update_button(text="or" if self.mode == "discrete" else "to")
        if self.mode == "discrete":
            v1, v2 = (cfg_entry.get("choices") or [self.default_min, self.default_max])[:2]
        else:
            v1 = cfg_entry.get("min", self.default_min)
            v2 = cfg_entry.get("max", self.default_max)
        self.min_entry.delete(0, tk.END)
        self.min_entry.insert(0, str(v1))
        self.max_entry.delete(0, tk.END)
        self.max_entry.insert(0, str(v2))
        self._sync_visibility()


class CropGroupPanel(tk.Frame):
    """One crop's discovered fields, collapsed by default (v4 Task E).

    Continuous fields get a CropFieldRow; constrained (e.g. biomass fraction)
    and structural fields are both omitted entirely — the discovery/
    classification split from Tasks A/B.
    """

    def __init__(self, parent, crop_id, crop_label_text, blocks, crop_yaml, **kw):
        super().__init__(parent, bg=COLORS["bg_secondary"], **kw)
        self.rows: list[CropFieldRow] = []
        header = tk.Frame(self, bg=COLORS["bg_secondary"])
        header.pack(fill=tk.X)
        self._body = tk.Frame(self, bg=COLORS["bg_secondary"])
        self._open = False

        title = f"{crop_label_text} · {len(blocks)} occurrence(s)"

        def _toggle():
            if self._open:
                self._body.pack_forget()
                self._toggle_btn.update_button(text=f"▸ {title}")
            else:
                self._body.pack(fill=tk.X, padx=(S(20), 0), pady=(S(2), S(6)))
                self._toggle_btn.update_button(text=f"▾ {title}")
            self._open = not self._open

        self._toggle_btn = ModernButton(header, f"▸ {title}", _toggle, style="ghost",
                                        width=280, height=28)
        self._toggle_btn.pack(side=tk.LEFT)
        _register(self._toggle_btn)

        # Union of fields across this crop's blocks, first-appearance order.
        seen: "OrderedDict[str, dict]" = OrderedDict()
        for b in blocks:
            for fname, finfo in b.fields.items():
                seen.setdefault(fname, finfo)

        for fname in seen:
            rule = crop_yaml.get(fname) if crop_yaml else None
            cls = (rule or {}).get("class", "structural")   # unclassified → hide (safe default)
            # Structural fields are never offered; constrained fields (e.g. the
            # biomass fractions) aren't independently calibratable in v1 — both
            # are skipped entirely rather than shown disabled.
            if cls in ("structural", "constrained"):
                continue
            values = [b.fields[fname]["raw_value"] for b in blocks if fname in b.fields]
            values = [v for v in values if isinstance(v, (int, float))]
            line_numbers = [b.fields[fname]["line_number"] for b in blocks if fname in b.fields]
            display = (rule or {}).get("display", fname.replace("_", " "))
            median = statistics.median(values) if values else 0.0

            frac = float(((rule or {}).get("default_bounds") or {}).get("frac", 0.15))
            r = CropFieldRow(self._body, crop_id, crop_label_text.split(" (")[0], fname,
                             display, median, line_numbers,
                             median * (1 - frac), median * (1 + frac))
            r.pack(fill=tk.X, pady=S(1))
            self.rows.append(r)

    def get_selected(self) -> list[dict]:
        return [r.get() for r in self.rows if r.get() is not None]


# ====================================================================
#  Output parameter map  — externalised model adapter (Task 4)
# ====================================================================
# The declarative file→parameter→column→row-offset→timestamp map that used to
# live here now lives in `dndc_outputs.yaml` beside this script. That file is
# the DNDC-specific *model adapter*: the optimiser engine is model-agnostic, so
# targeting a different text-input + CLI + tabular-output simulator means
# replacing that YAML, not this code. It is loaded once at startup; a missing or
# malformed file aborts with a clear message rather than falling back to a
# silent hardcoded copy.
_OPTION_RESERVED = {"start_col", "labels", "block_starts", "offset", "label_prefix"}


def _expand_options(fk, pk, opts, errors):
    """Expand an `options` block into an ordered {label: col} map.

    Supports the three spellings documented in dndc_outputs.yaml:
    explicit, sequential (start_col + labels), and repeated blocks
    (block_starts + offset + label_prefix). Order is preserved so the depth /
    crop dropdown lists match the original Python constants.
    """
    try:
        if "start_col" in opts:                       # sequential depths
            start = int(opts["start_col"])
            labels = opts.get("labels") or []
            if not labels:
                errors.append(f"[{fk}.{pk}] sequential options need a non-empty 'labels'")
            return OrderedDict((str(l), start + i) for i, l in enumerate(labels))
        if "block_starts" in opts:                    # repeated crop blocks
            starts = opts["block_starts"]
            off = int(opts["offset"])
            prefix = opts.get("label_prefix", "Crop")
            return OrderedDict((f"{prefix} {i + 1}", int(s) + off)
                               for i, s in enumerate(starts))
        # explicit {label: col}
        return OrderedDict((str(k), int(v)) for k, v in opts.items())
    except Exception as e:
        errors.append(f"[{fk}.{pk}] malformed options: {e!r}")
        return OrderedDict()


def load_output_map(path):
    """Load and validate dndc_outputs.yaml into the OUTPUT_MAP structure.

    Every validation problem is collected and reported together (not just the
    first), naming the offending file and parameter, so a mis-edited adapter is
    fixed in one pass. Insertion order is preserved explicitly via OrderedDict.
    """
    if not os.path.exists(path):
        raise RuntimeError(
            f"Model adapter not found: {path}\n"
            f"dndc_outputs.yaml must sit beside the script (or be bundled by "
            f"PyInstaller). This file is required — there is no built-in fallback.")
    try:
        with open(path, encoding="utf-8") as f:
            raw = yaml.safe_load(f)
    except Exception as e:
        raise RuntimeError(f"Could not parse {path}: {e}")

    if not isinstance(raw, dict) or "files" not in raw:
        raise RuntimeError(f"{path}: missing top-level 'files' mapping.")

    errors: list = []
    out = OrderedDict()
    for fk, f in raw["files"].items():
        if not isinstance(f, dict):
            errors.append(f"[{fk}] is not a mapping")
            continue
        for req in ("filename", "data_start_row", "year_col", "timestamp"):
            if f.get(req) is None:
                errors.append(f"[{fk}] missing '{req}'")
        ts = f.get("timestamp")
        if ts not in ("daily", "annual"):
            errors.append(f"[{fk}] timestamp must be 'daily' or 'annual', got {ts!r}")
        if ts == "daily" and f.get("day_col") is None:
            errors.append(f"[{fk}] daily file requires a non-null 'day_col'")

        params = OrderedDict()
        for pk, p in (f.get("parameters") or {}).items():
            if not isinstance(p, dict):
                errors.append(f"[{fk}.{pk}] is not a mapping")
                continue
            if "col" in p:
                try:
                    params[pk] = {"display": p.get("display", pk), "col": int(p["col"])}
                except Exception:
                    errors.append(f"[{fk}.{pk}] 'col' is not an integer")
            elif "options" in p:
                params[pk] = {
                    "display": p.get("display", pk),
                    "stage3": p.get("stage3"),
                    "options": _expand_options(fk, pk, p["options"], errors),
                }
            else:
                errors.append(f"[{fk}.{pk}] has neither 'col' nor 'options'")

        out[fk] = {
            "display": f.get("display", fk), "filename": f.get("filename"),
            "timestamp": ts, "data_start_row": f.get("data_start_row"),
            "year_col": f.get("year_col"), "day_col": f.get("day_col"),
            "parameters": params,
        }

    if errors:
        raise RuntimeError(
            f"{os.path.basename(path)} failed validation ({len(errors)} problem(s)):\n  "
            + "\n  ".join(errors))
    return out


OUTPUT_MAP = load_output_map(resource_path("dndc_outputs.yaml"))



# ── Map accessor helpers ────────────────────────────────────────────
def get_file_list():
    """Return [(key, display), …] for all output files."""
    return [(k, v["display"]) for k, v in OUTPUT_MAP.items()]


def get_parameter_list(file_key: str):
    """Return [(key, display), …] for every parameter in *file_key*."""
    f = OUTPUT_MAP.get(file_key)
    return [(k, v["display"]) for k, v in f["parameters"].items()] if f else []


def get_stage3_options(file_key: str, param_key: str):
    """Return (stage3_type, [option_labels]) or (None, [])."""
    p = OUTPUT_MAP.get(file_key, {}).get("parameters", {}).get(param_key, {})
    s3 = p.get("stage3")
    return (s3, list(p["options"].keys())) if s3 else (None, [])


def resolve(file_key: str, param_key: str, stage3_choice: str | None = None):
    """
    Resolve a 3-stage selection into a dict with filename, column index,
    data_start_row, timestamp type, etc.  Returns *None* on failure.
    """
    f = OUTPUT_MAP.get(file_key)
    if not f:
        return None
    p = f["parameters"].get(param_key)
    if not p:
        return None

    if "col" in p:
        col = p["col"]
    elif "options" in p and stage3_choice:
        col = p["options"].get(stage3_choice)
        if col is None:
            return None
    else:
        return None

    return {
        "filename":       f["filename"],
        "data_start_row": f["data_start_row"],
        "year_col":       f["year_col"],
        "day_col":        f["day_col"],
        "target_col":     col,
        "timestamp":      f["timestamp"],
        "display":        p["display"],
    }


# ====================================================================
#  Dynamic path builder
# ====================================================================
def get_output_paths(root_folder: str, site_name: str) -> dict:
    """Build the standard output-directory tree from root + site."""
    output_dir = os.path.join(root_folder, "output_files")
    return {
        "output_dir":        output_dir,
        "batch_record_root": os.path.join(output_dir, "Record", "Batch"),
        "results_dir":       os.path.join(root_folder, "calibration_results", site_name),
    }


def _folder_content_mtime(folder: str) -> float:
    """
    Newest modification time among a folder's own node and the files directly
    inside it. DNDC reuses one record folder and overwrites the output CSVs in
    place; on Windows an in-place content overwrite does NOT bump the parent
    directory's mtime, so freshness must be judged from the files themselves.
    """
    latest = os.path.getmtime(folder)
    try:
        for entry in os.scandir(folder):
            if entry.is_file():
                latest = max(latest, entry.stat().st_mtime)
    except Exception:
        pass
    return latest


def detect_dndc_output_folder(batch_record_root: str,
                              newer_than: float | None = None) -> str | None:
    """
    Return the DNDC record subfolder whose contents were most recently written,
    or *None*.

    If *newer_than* (a ``time.time()`` timestamp) is supplied, the folder is
    only returned when its newest file was written at/after that time. This
    guards against a DNDC run that exits cleanly but fails to produce fresh
    output, which would otherwise cause a previous iteration's results to be
    silently read and attributed to the new parameters. A 2 s tolerance absorbs
    filesystem timestamp granularity.
    """
    if not os.path.exists(batch_record_root):
        return None
    subfolders = [
        os.path.join(batch_record_root, d)
        for d in os.listdir(batch_record_root)
        if os.path.isdir(os.path.join(batch_record_root, d))
    ]
    if not subfolders:
        return None
    latest = max(subfolders, key=_folder_content_mtime)
    if newer_than is not None and _folder_content_mtime(latest) < newer_than - 2:
        return None
    return latest


def get_modeled_csv_path(resolve_info: dict, dndc_record_dir: str) -> str:
    """Full path to the modelled CSV inside a DNDC record folder."""
    return os.path.join(dndc_record_dir, resolve_info["filename"])


def auto_detect_site_name(batch_file_path: str) -> str:
    """Guess the site name from the first .dnd reference in the batch file."""
    try:
        if not os.path.exists(batch_file_path):
            return ""
        with open(batch_file_path, "r") as f:
            content = f.read()
        for line in content.strip().split("\n"):
            line = line.strip()
            if not line or line.startswith("#"):
                continue
            if line.endswith(".dnd") or "-stc" in line:
                name = os.path.splitext(os.path.basename(line))[0]
                if name:
                    return name
        match = re.search(r"(\S+\.dnd)", content)
        if match:
            return os.path.splitext(os.path.basename(match.group(1)))[0]
    except Exception:
        pass
    return ""


# ====================================================================
#  Utility functions
# ====================================================================
def show_error(message: str):
    """Thread-safe error dialog; degrades to a log line when headless."""
    if HEADLESS or root is None:
        log_message(f"✗ {message}")
        return

    def _show():
        messagebox.showerror("Error", message)
    if threading.current_thread() is threading.main_thread():
        _show()
    else:
        root.after(0, _show)


def log_message(message: str):
    """Emit a log line through the active sink (thread-safe).

    The sink is a plain callable, so this never touches Tk directly — headless
    runs get stdout + run.log, and the GUI overrides the sink (in create_ui) to
    also append to the Text widget. This is the logging refactor of Task 5.
    """
    _log_sink(message)


def check_file_exists(file_path: str) -> bool:
    if not os.path.exists(file_path):
        log_message(f"✗ File not found: {file_path}")
        return False
    if not os.access(file_path, os.R_OK):
        log_message(f"✗ File not readable: {file_path}")
        return False
    return True


# ====================================================================
#  .dnd file I/O
# ====================================================================
def read_dnd_file(dnd_path: str) -> list[str]:
    try:
        with open(dnd_path, "r") as f:
            return f.readlines()
    except Exception as e:
        log_message(f"✗ Failed to read .dnd file: {e}")
        return []


def write_dnd_file(dnd_path: str, lines: list[str]):
    try:
        with open(dnd_path, "w") as f:
            f.writelines(lines)
    except Exception as e:
        log_message(f"✗ Failed to write .dnd file: {e}")


# ====================================================================
#  Crop-block discovery  (v4 Task A)
# ====================================================================
# A .dnd file repeats each year's crop definition as a separate block: a
# 17-year rotation of 3 crops holds 17 blocks. A crop's phenology/physiology
# constants (e.g. Accumulative_temperature) are cultivar properties that
# should carry ONE calibrated value, not one per year — calibrating them
# independently is a textbook overfitting pattern (see CHANGELOG.md). This
# section discovers the block structure so a later step can tie one
# calibration dimension to every occurrence of a (crop, field) pair.
_YEAR_RE = re.compile(r"^____Year\s+(-?\d+)\s*$")
_CROP_NUM_RE = re.compile(r"^______Crop#\s+(-?\d+)\s*$")
_CROP_ID_RE = re.compile(r"^______Crop_ID\s+(-?\d+)\s*$")
_SEPARATOR_RE = re.compile(r"^-{4,}\s*$")
_FIELD_RE = re.compile(r"^______(\S+)\s+(\S+)\s*$")


@dataclass
class CropBlock:
    """One crop's parameter region within one ____Year block (1-based lines)."""
    year: int
    crop_id: int
    crop_number: int
    block_start_line: int            # the ______Crop# line
    param_region_end_line: int       # 1-based, EXCLUSIVE: first line past this crop's fields
    fields: "OrderedDict[str, dict]" = field(default_factory=OrderedDict)


def discover_crop_blocks(dnd_lines: list[str]) -> list[CropBlock]:
    """Parse every crop block in a .dnd file.

    Handles ____Crops > 1 (several crops sharing one Year block) even though
    no known sample uses it: within a Year's parameter region, each
    ______Crop# line starts a new crop whose fields run until the next
    ______Crop# or the region's end. The scan never crosses a ----...----
    separator, so management sub-blocks (Till/Fertilizer/Irrigation/...) are
    never misread as crop fields.
    """
    n = len(dnd_lines)
    year_starts = [i for i, ln in enumerate(dnd_lines) if _YEAR_RE.match(ln)]
    blocks: list[CropBlock] = []

    for start in year_starts:
        year = int(_YEAR_RE.match(dnd_lines[start]).group(1))

        # Parameter region ends at the next separator or the next ____Year,
        # whichever comes first.
        end = n
        for j in range(start + 1, n):
            if _SEPARATOR_RE.match(dnd_lines[j]) or _YEAR_RE.match(dnd_lines[j]):
                end = j
                break

        crop_num_lines = [j for j in range(start, end) if _CROP_NUM_RE.match(dnd_lines[j])]
        for ci, cn_line in enumerate(crop_num_lines):
            crop_number = int(_CROP_NUM_RE.match(dnd_lines[cn_line]).group(1))
            id_line = cn_line + 1
            if id_line >= end or not _CROP_ID_RE.match(dnd_lines[id_line]):
                log_message(f"  ⚠ Crop block at line {cn_line + 1}: expected "
                            f"______Crop_ID on the following line — skipping.")
                continue
            crop_id = int(_CROP_ID_RE.match(dnd_lines[id_line]).group(1))

            fields_start = id_line + 1
            fields_end = crop_num_lines[ci + 1] if ci + 1 < len(crop_num_lines) else end

            fields: OrderedDict = OrderedDict()
            for j in range(fields_start, fields_end):
                fm = _FIELD_RE.match(dnd_lines[j])
                if not fm:
                    continue
                name, raw = fm.group(1), fm.group(2)
                try:
                    value: float | str = float(raw)
                except ValueError:
                    value = raw
                fields[name] = {"line_number": j + 1, "raw_value": value}

            blocks.append(CropBlock(
                year=year, crop_id=crop_id, crop_number=crop_number,
                block_start_line=cn_line + 1, param_region_end_line=fields_end + 1,
                fields=fields,
            ))

    return blocks


def group_crop_blocks(blocks: list[CropBlock]) -> "OrderedDict[int, list[CropBlock]]":
    """Group discovered blocks by crop_id, preserving first-appearance order."""
    grouped: OrderedDict = OrderedDict()
    for b in blocks:
        grouped.setdefault(b.crop_id, []).append(b)
    return grouped


def load_crop_id_map(path: str) -> dict:
    """Load the Crop_ID → name map (dndc_crop_ids.yaml).

    Missing/malformed is non-fatal — discovery still works, just with
    numeric-only labels — since this map is cosmetic (display only).
    """
    try:
        with open(path, encoding="utf-8") as f:
            raw = yaml.safe_load(f)
        return {int(k): str(v) for k, v in (raw or {}).get("crops", {}).items()}
    except Exception as e:
        log_message(f"⚠ Could not load {os.path.basename(path)}: {e} "
                    f"(crop labels will show numeric IDs only)")
        return {}


def crop_label(crop_id: int, crop_id_map: dict) -> str:
    name = crop_id_map.get(crop_id)
    return f"{name} (ID {crop_id})" if name else f"Crop_ID {crop_id}"


# ====================================================================
#  Crop-parameter classification & YAML adapter  (v4 Task B)
# ====================================================================
# dndc_crop_parameters.yaml is the input-side model adapter, symmetric with
# dndc_outputs.yaml: to adapt to another DNDC variant (different crop-block
# field set), edit that file, not this code.
_BIOMASS_FRACTION_FIELDS = {"Leaf_fraction", "Stem_fraction", "Root_fraction", "Grain_fraction"}
_BIOMASS_FRACTION_GROUP = "biomass_fraction"
_STRUCTURAL_EXACT_FIELDS = {"Crop_ID", "If_cover_crop", "If_perennial_crop",
                            "If_transplanted", "Root_Shape"}
_STRUCTURAL_PREFIXES = ("If_",)
_STRUCTURAL_DATE_RE = re.compile(r"^(Planting|Harvest)_(month|day|year)$")
_INACTIVE_TEMPLATE_PREFIXES = ("Tree_", "ALF_")

# Best-effort unit annotations for display only — never used by the engine.
# Verify against the DNDC manual before trusting them; left blank where unsure.
_FIELD_UNITS_HINTS = {
    "Accumulative_temperature": "°C·day (growing degree days)",
    "Optimum_temperature": "°C",
    "FrostKill_Temperature": "°C",
    "Water_requirement": "g water / g dry biomass",
    "Maximum_yield": "kg C/ha",
    "Root_Depth": "m",
    "LAI_Maximum": "m²/m² (leaf area index)",
    "Grain_Fill": "fraction",
    "N_fixation_index": "fraction",
    "Residue_left_in_field": "fraction",
    "Leaf_C/N": "C:N ratio", "Stem_C/N": "C:N ratio",
    "Root_C/N": "C:N ratio", "Grain_C/N": "C:N ratio",
    "RootResp1": "respiration coefficient", "RootResp2": "respiration coefficient",
    "AGResp1": "respiration coefficient", "AGResp2": "respiration coefficient",
}


def classify_crop_fields(blocks: list[CropBlock]) -> "OrderedDict[str, dict]":
    """Classify every field name observed across *blocks* (v4 Task B).

    Rules, in priority order, using both the field's name and its observed
    values across every block (never guessed from name alone):
      1. Non-numeric on any occurrence      → structural (nothing to calibrate).
      2. One of the 4 biomass fractions     → constrained, biomass_fraction group.
      3. Exact structural name / "If_*" /
         a Planting|Harvest month/day/year  → structural.
      4. "Tree_*" / "ALF_*" AND every
         observed value is exactly 0.0      → structural (inactive template field).
      5. Everything else                    → continuous.
    Returns an ordered {field_name: {class, constraint_group, values, crop_ids}}.
    """
    info: OrderedDict = OrderedDict()
    for b in blocks:
        for name, f in b.fields.items():
            rec = info.setdefault(name, {"values": [], "crop_ids": set()})
            rec["values"].append(f["raw_value"])
            rec["crop_ids"].add(b.crop_id)

    for name, rec in info.items():
        values = rec["values"]
        numeric = [v for v in values if isinstance(v, (int, float))]
        rec["constraint_group"] = None
        if len(numeric) < len(values):
            rec["class"] = "structural"
        elif name in _BIOMASS_FRACTION_FIELDS:
            rec["class"] = "constrained"
            rec["constraint_group"] = _BIOMASS_FRACTION_GROUP
        elif (name in _STRUCTURAL_EXACT_FIELDS or name.startswith(_STRUCTURAL_PREFIXES)
              or _STRUCTURAL_DATE_RE.match(name)):
            rec["class"] = "structural"
        elif name.startswith(_INACTIVE_TEMPLATE_PREFIXES) and all(v == 0.0 for v in numeric):
            rec["class"] = "structural"
        else:
            rec["class"] = "continuous"
    return info


def build_crop_parameter_yaml_data(field_info: "OrderedDict[str, dict]") -> dict:
    """Turn classify_crop_fields() output into the dndc_crop_parameters.yaml
    document structure (Task B)."""
    fields_out = OrderedDict()
    for name, rec in field_info.items():
        entry = {
            "class": rec["class"],
            "display": name.replace("_", " ").replace("/", "/"),
        }
        units = _FIELD_UNITS_HINTS.get(name)
        if units:
            entry["units"] = units
        if rec["class"] == "constrained":
            entry["constraint_group"] = rec["constraint_group"]
        if rec["class"] == "continuous":
            entry["default_bounds"] = {"mode": "relative", "frac": 0.15}
        fields_out[name] = entry
    return {"fields": fields_out}


def write_crop_parameter_yaml(path: str, field_info: "OrderedDict[str, dict]") -> None:
    data = build_crop_parameter_yaml_data(field_info)
    # yaml.safe_dump can't represent OrderedDict; plain dicts preserve
    # insertion order in modern Python, so this is order-preserving.
    data = {"fields": {k: dict(v) for k, v in data["fields"].items()}}
    header = (
        "# dndc_crop_parameters.yaml — input-side crop-field model adapter.\n"
        "#\n"
        "# Symmetric with dndc_outputs.yaml: to adapt crop-parameter calibration to\n"
        "# another DNDC variant (a different crop-block field set), edit THIS file,\n"
        "# not the Python code. Generated from a real .dnd via\n"
        "# `python dcal.py --gen-crop-yaml <path-to.dnd>` — review before trusting it.\n"
        "#\n"
        "# class: continuous  | offered for calibration.\n"
        "#        constrained | shown, disabled — part of a constraint_group that must\n"
        "#                      sum to a fixed total (v1 does not calibrate these).\n"
        "#        structural  | never offered (ids/switches/dates/inactive templates).\n"
        "# default_bounds (continuous only): a FRACTIONAL window around the file's own\n"
        "# current value, e.g. {mode: relative, frac: 0.15} = ±15%. No absolute bounds\n"
        "# are invented — the window adapts to whatever value the .dnd actually holds.\n"
        "# units are best-effort annotations for review, not engine inputs.\n\n"
    )
    with open(path, "w", encoding="utf-8") as f:
        f.write(header)
        yaml.safe_dump(data, f, sort_keys=False, default_flow_style=False, allow_unicode=True)


def load_crop_parameter_yaml(path: str) -> "OrderedDict[str, dict]":
    """Load + validate dndc_crop_parameters.yaml, mirroring load_output_map's
    contract: every problem is collected and reported together, no silent
    fallback to a hardcoded copy."""
    if not os.path.exists(path):
        raise RuntimeError(
            f"Crop parameter adapter not found: {path}\n"
            f"dndc_crop_parameters.yaml must sit beside the script. Generate it with "
            f"`python dcal.py --gen-crop-yaml <path-to.dnd>`.")
    try:
        with open(path, encoding="utf-8") as f:
            raw = yaml.safe_load(f)
    except Exception as e:
        raise RuntimeError(f"Could not parse {path}: {e}")

    if not isinstance(raw, dict) or "fields" not in raw:
        raise RuntimeError(f"{path}: missing top-level 'fields' mapping.")

    errors: list = []
    out: OrderedDict = OrderedDict()
    for name, entry in raw["fields"].items():
        if not isinstance(entry, dict):
            errors.append(f"[{name}] is not a mapping")
            continue
        cls = entry.get("class")
        if cls not in ("continuous", "constrained", "structural"):
            errors.append(f"[{name}] class must be one of "
                          f"continuous/constrained/structural, got {cls!r}")
            continue
        if cls == "continuous" and not entry.get("default_bounds"):
            errors.append(f"[{name}] class=continuous requires a 'default_bounds' rule")
        if cls == "constrained" and not entry.get("constraint_group"):
            errors.append(f"[{name}] class=constrained requires a 'constraint_group'")
        out[name] = entry

    if errors:
        raise RuntimeError(
            f"{os.path.basename(path)} failed validation ({len(errors)} problem(s)):\n  "
            + "\n  ".join(errors))
    return out


def write_crop_field_inventory_md(path: str, field_info: "OrderedDict[str, dict]",
                                  blocks: list[CropBlock], crop_id_map: dict) -> None:
    """Human-readable classification report for the user to review before the
    generated YAML is trusted (Task B)."""
    grouped = group_crop_blocks(blocks)
    counts = {"continuous": 0, "constrained": 0, "structural": 0}
    lines_out = [
        "# Crop field inventory\n\n",
        f"Discovered {len(blocks)} crop block(s) across {len(grouped)} crop(s).\n\n",
        "Occurrences per crop:\n\n",
    ]
    for cid, blks in grouped.items():
        lines_out.append(f"- {crop_label(cid, crop_id_map)}: {len(blks)} block(s) "
                         f"(years {', '.join(str(b.year) for b in blks)})\n")
    lines_out.append("\n| Field | Class | Group | # crops | Value range |\n")
    lines_out.append("|---|---|---|---|---|\n")
    for name, rec in field_info.items():
        counts[rec["class"]] += 1
        numeric = [v for v in rec["values"] if isinstance(v, (int, float))]
        if numeric:
            vrange = f"{min(numeric):g} – {max(numeric):g}"
        else:
            distinct = sorted(set(str(v) for v in rec["values"]))
            vrange = ", ".join(distinct[:5]) + (" …" if len(distinct) > 5 else "")
        group = rec["constraint_group"] or ""
        lines_out.append(f"| {name} | {rec['class']} | {group} | "
                         f"{len(rec['crop_ids'])} | {vrange} |\n")

    lines_out.append(
        f"\n**Summary: {counts['continuous']} continuous, "
        f"{counts['constrained']} constrained, {counts['structural']} structural.**\n")

    with open(path, "w", encoding="utf-8") as f:
        f.writelines(lines_out)

    log_message(f"  Crop field inventory: {counts['continuous']} continuous, "
               f"{counts['constrained']} constrained, {counts['structural']} structural.")


def generate_crop_yaml_and_report(dnd_path: str, yaml_out: str, md_out: str,
                                  crop_id_yaml: str) -> int:
    """Task A+B entry point: discover blocks in *dnd_path*, classify every
    field, and write both the calibratable-field YAML adapter and the
    human-readable review report. Returns a process exit code."""
    if not os.path.exists(dnd_path):
        print(f"✗ .dnd file not found: {dnd_path}")
        return 2
    lines = read_dnd_file(dnd_path)
    if not lines:
        print(f"✗ Could not read: {dnd_path}")
        return 2
    blocks = discover_crop_blocks(lines)
    if not blocks:
        print(f"✗ No crop blocks discovered in: {dnd_path}")
        return 2
    crop_id_map = load_crop_id_map(crop_id_yaml)
    field_info = classify_crop_fields(blocks)
    write_crop_parameter_yaml(yaml_out, field_info)
    write_crop_field_inventory_md(md_out, field_info, blocks, crop_id_map)
    # Round-trip validation — the file we just wrote must load cleanly.
    load_crop_parameter_yaml(yaml_out)
    print(f"✓ Discovered {len(blocks)} crop block(s), {len(field_info)} field(s)")
    print(f"✓ Wrote {yaml_out}")
    print(f"✓ Wrote {md_out}")
    return 0


# ====================================================================
#  Parameter CSV handling
# ====================================================================
_RESOLVED_PARAM_COLUMNS = ["parameter_name", "min", "max", "line_numbers",
                          "kind", "crop_id", "field", "mode", "choices"]


def _parse_line_numbers_cell(cell) -> tuple[list[int], str]:
    """Parse a param-CSV ``line_number`` cell into (line_numbers, kind).

    A plain integer is the original v3 single-line form (kind='single'). A
    semicolon list ("10;15;20") or a JSON array ("[10,15,20]") is an explicit
    tie (kind='lines', v4 Task C) — the escape hatch for bespoke ties outside
    the discovered crop-parameter panel.
    """
    s = str(cell).strip()
    if s.startswith("["):
        return [int(n) for n in json.loads(s)], "lines"
    if ";" in s:
        return [int(x) for x in s.split(";") if x.strip()], "lines"
    return [int(float(s))], "single"


def read_param_ranges(param_csv: str) -> pd.DataFrame:
    """
    Read and validate the parameter-range CSV.

    Expected columns: parameter_name, min, max, line_number
    ``line_number`` is 1-based — the same number a text editor, ``grep -n`` or
    Excel shows for the target line in the .dnd file. It may also hold an
    explicit tie (see _parse_line_numbers_cell).

    Returns a DataFrame with the columns in _RESOLVED_PARAM_COLUMNS. An empty
    *param_csv* (the v4 crop-parameters-only path — no CSV needed) returns a
    zero-row frame with those columns, distinguishable from a genuine parse
    failure, which returns a bare zero-column ``pd.DataFrame()`` exactly as
    v3 did (callers key off the column count, not row count, to tell the two
    apart — see build_resolved_parameters).
    """
    if not param_csv:
        return pd.DataFrame(columns=_RESOLVED_PARAM_COLUMNS)
    try:
        df = pd.read_csv(param_csv, comment="#", skipinitialspace=True)
        required = ["parameter_name", "min", "max", "line_number"]
        missing = [c for c in required if c not in df.columns]
        if missing:
            raise ValueError(f"Missing columns: {missing}")
        line_numbers_col, kind_col = [], []
        for _, row in df.iterrows():
            if row["min"] >= row["max"]:
                raise ValueError(f"'{row['parameter_name']}': min >= max")
            nums, kind = _parse_line_numbers_cell(row["line_number"])
            if any(n < 1 for n in nums):
                raise ValueError(f"'{row['parameter_name']}': line_number < 1 (must be 1-based)")
            line_numbers_col.append(nums)
            kind_col.append(kind)
        out = df[["parameter_name", "min", "max"]].copy()
        out["line_numbers"] = line_numbers_col
        out["kind"] = kind_col
        out["crop_id"] = None
        out["field"] = None
        out["mode"] = "range"
        out["choices"] = None
        return out
    except Exception as e:
        log_message(f"✗ Parameter CSV error: {e}")
        return pd.DataFrame()


def resolve_crop_parameters(crop_parameters_cfg, blocks_by_crop, crop_field_yaml,
                            crop_id_map) -> tuple[pd.DataFrame, list[str]]:
    """Resolve config ``crop_parameters`` entries into resolved rows (v4 Task C).

    Each entry is ``{name?, crop_id, field, mode?, min?, max?, choices?}``.
    Line numbers are resolved from the discovered blocks of that crop.

    ``mode`` (default ``"range"``): a continuous window a calibrated value
    can take, i.e. a skopt ``Real`` dimension. When min/max aren't given,
    bounds default to the crop-field YAML's relative-frac window around the
    MEDIAN current value across the crop's occurrences (a ±15% window centred
    on what the .dnd actually holds, not an invented absolute range).

    ``mode: "discrete"``: a binary "this OR that" choice between exactly two
    values (e.g. a flag-like field toggling 0/1) via ``choices: [v1, v2]`` —
    resolved to a skopt ``Categorical`` dimension instead of a range.

    Every resolution problem is collected as a warning string rather than
    raised, so one bad entry doesn't abort the others.
    """
    rows, warnings = [], []
    for entry in crop_parameters_cfg or []:
        crop_id = int(entry["crop_id"])
        fld = entry["field"]
        blocks = blocks_by_crop.get(crop_id, [])
        block_count = len(blocks)
        matched = sorted(
            ((b.fields[fld]["line_number"], b.fields[fld]["raw_value"])
             for b in blocks if fld in b.fields),
            key=lambda t: t[0])
        label = entry.get("name") or f"{crop_label(crop_id, crop_id_map)}.{fld}"
        if not matched:
            warnings.append(f"Crop parameter '{label}': field '{fld}' not found on any "
                            f"{crop_label(crop_id, crop_id_map)} block — skipped.")
            continue
        line_numbers = [ln for ln, _ in matched]
        values = [v for _, v in matched if isinstance(v, (int, float))]
        if len(line_numbers) != block_count:
            warnings.append(
                f"Crop parameter '{label}': field '{fld}' resolved to {len(line_numbers)} "
                f"line(s) but {crop_label(crop_id, crop_id_map)} has {block_count} block(s) "
                f"— a block is missing this field (malformed .dnd?).")

        name = entry.get("name") or f"{crop_id_map.get(crop_id, f'Crop{crop_id}')}_{fld}"
        mode = entry.get("mode", "range")

        if mode == "discrete":
            choices = entry.get("choices")
            if not choices or len(choices) != 2:
                warnings.append(f"Crop parameter '{name}': discrete mode requires exactly "
                                f"two 'choices' — skipped.")
                continue
            v1, v2 = float(choices[0]), float(choices[1])
            if v1 == v2:
                warnings.append(f"Crop parameter '{name}': discrete choices must differ "
                                f"— skipped.")
                continue
            rows.append({"parameter_name": name, "min": min(v1, v2), "max": max(v1, v2),
                         "mode": "discrete", "choices": [v1, v2],
                         "line_numbers": line_numbers, "kind": "crop",
                         "crop_id": crop_id, "field": fld})
            continue

        mn, mx = entry.get("min"), entry.get("max")
        if mn in (None, "") or mx in (None, ""):
            rule = (crop_field_yaml.get(fld) or {}).get(
                "default_bounds", {"mode": "relative", "frac": 0.15})
            frac = float(rule.get("frac", 0.15))
            median = float(statistics.median(values)) if values else 0.0
            mn = median * (1 - frac) if mn in (None, "") else float(mn)
            mx = median * (1 + frac) if mx in (None, "") else float(mx)
        else:
            mn, mx = float(mn), float(mx)
        if mn >= mx:
            warnings.append(f"Crop parameter '{name}': resolved min >= max "
                            f"({mn:g} >= {mx:g}) — skipped.")
            continue

        rows.append({"parameter_name": name, "min": mn, "max": mx,
                     "mode": "range", "choices": None,
                     "line_numbers": line_numbers, "kind": "crop",
                     "crop_id": crop_id, "field": fld})
    return pd.DataFrame(rows, columns=_RESOLVED_PARAM_COLUMNS), warnings


def build_optimizer_dimension(row):
    """One resolved-parameter row → one skopt search dimension.

    A plain ``(min, max)`` tuple becomes a continuous ``Real`` dimension (the
    v3 behaviour, unchanged). A ``mode == "discrete"`` row becomes a
    ``Categorical`` dimension over its exact two ``choices`` — the "this OR
    that" toggle from the Crop Parameters panel. ``gp_minimize``/``Space``
    accept a mixed list of tuples and explicit Dimension objects natively, so
    range and discrete parameters can be calibrated in the same run.
    """
    if row.get("mode") == "discrete" and row.get("choices"):
        return Categorical(list(row["choices"]))
    return (row["min"], row["max"])


def populate_preexisting_values(resolved_df: pd.DataFrame, lines: list[str]) -> pd.DataFrame:
    """Read each parameter's CURRENT .dnd value(s), before any mutation.

    This is the single source of truth for baseline θ (first occurrence) and,
    for tied parameters, the full set used to detect and warn on disagreement
    across occurrences (v4 Task C) — computed once, here, from the pristine
    .dnd, never re-derived after the optimiser starts mutating the file.
    """
    resolved_df = resolved_df.copy()
    vals_col = []
    for _, row in resolved_df.iterrows():
        vals = []
        for ln in row["line_numbers"]:
            idx = int(ln) - 1
            try:
                parts = lines[idx].strip().split()
                vals.append(float(parts[1]) if len(parts) >= 2 else 0.0)
            except Exception:
                vals.append(0.0)
        vals_col.append(vals)
    resolved_df["preexisting_values"] = vals_col
    return resolved_df


def build_resolved_parameters(param_csv, crop_parameters_cfg, dnd_lines,
                              crop_field_yaml_path, crop_id_yaml_path):
    """Merge CSV single/lines rows with config crop-parameter rows into one
    resolved parameter table (v4 Task F): CSV rows first, then crop rows in
    UI/config order, so ``random_state`` reproducibility holds regardless of
    source mix. Raises RuntimeError on a genuine CSV parse failure or when no
    parameter dimension resolves at all — both are today's "abort before any
    DNDC run" contract, just widened to cover the new source.

    Returns (resolved_df, warnings, blocks_by_crop) — *blocks_by_crop* is
    reused by the Task D transparency log so discovery only runs once.
    """
    csv_df = read_param_ranges(param_csv)
    if param_csv and csv_df.shape[1] == 0:
        raise RuntimeError("Parameter CSV invalid.")
    if csv_df.shape[1] == 0:
        csv_df = pd.DataFrame(columns=_RESOLVED_PARAM_COLUMNS)

    warnings: list[str] = []
    blocks = discover_crop_blocks(dnd_lines)
    blocks_by_crop = group_crop_blocks(blocks)

    crop_df = pd.DataFrame(columns=_RESOLVED_PARAM_COLUMNS)
    if crop_parameters_cfg:
        crop_field_yaml = {}
        try:
            crop_field_yaml = load_crop_parameter_yaml(crop_field_yaml_path)
        except Exception as e:
            warnings.append(f"Could not load dndc_crop_parameters.yaml: {e}")
        crop_id_map = load_crop_id_map(crop_id_yaml_path)
        crop_df, crop_warnings = resolve_crop_parameters(
            crop_parameters_cfg, blocks_by_crop, crop_field_yaml, crop_id_map)
        warnings += crop_warnings

    resolved = pd.concat([csv_df, crop_df], ignore_index=True)
    if resolved.empty:
        raise RuntimeError("No calibratable parameters resolved (empty parameter CSV "
                           "and no crop parameters configured).")
    resolved = populate_preexisting_values(resolved, dnd_lines)
    return resolved, warnings, blocks_by_crop


def check_parameter_line_mismatches(resolved_df: pd.DataFrame,
                                    lines: list[str]) -> tuple[int, list[str]]:
    """Confirm every resolved line still contains its parameter's field-name
    token (v4 Task F.3, extending v3's single-line check to every occurrence
    of a tied parameter). Returns (mismatch_count, preview log lines)."""
    mismatches = 0
    out = []
    for _, row in resolved_df.iterrows():
        check_token = (row["field"] if row["kind"] == "crop"
                      else str(row["parameter_name"]).strip().lstrip("_").strip())
        for li in row["line_numbers"]:
            idx = int(li) - 1
            if 0 <= idx < len(lines):
                preview = lines[idx].strip()[:60]
                if check_token and check_token.lower() not in preview.lower():
                    preview += "   ⚠ name not on this line"
                    mismatches += 1
            else:
                preview = "⚠ OUT OF RANGE"
                mismatches += 1
            out.append(f"    • {row['parameter_name']}  →  line {li}: {preview}")
    return mismatches, out


def log_tied_parameter_provenance(resolved_df: pd.DataFrame, blocks_by_crop,
                                  crop_id_map: dict) -> None:
    """Task D transparency log: for every tied parameter (kind != 'single'),
    log occurrence count, resolved lines, pre-existing values, a disagreement
    warning if they differ, and the resolved bounds — plus an occurrence-count
    sanity check against the crop's total block count (a data-integrity
    check: a mismatch means a field is missing from some block)."""
    tied = resolved_df[resolved_df["kind"] != "single"]
    if tied.empty:
        return
    log_message("\n  Tied parameters:")
    for _, row in tied.iterrows():
        vals, lns = row["preexisting_values"], row["line_numbers"]
        header = row["parameter_name"]
        if row["kind"] == "crop":
            header += f"  (Crop_ID {row['crop_id']}, field {row['field']})"
        log_message(f"    {header}")
        log_message(f"      occurrences found: {len(lns)}  →  lines "
                    f"{', '.join(str(n) for n in lns)}")
        log_message(f"      pre-existing values: {', '.join(f'{v:g}' for v in vals)}")
        if len(set(vals)) > 1:
            log_message("      ⚠ values differ across occurrences — all will be "
                        "tied to one calibrated value")
        median = statistics.median(vals) if vals else float("nan")
        if row.get("mode") == "discrete" and row.get("choices"):
            c1, c2 = row["choices"]
            log_message(f"      mode: discrete — this ({c1:g}) OR that ({c2:g})")
        else:
            log_message(f"      bounds: {row['min']:.2f} – {row['max']:.2f}   "
                        f"(±window around median {median:.2f})")
        if row["kind"] == "crop":
            block_count = len(blocks_by_crop.get(row["crop_id"], []))
            if block_count and len(lns) != block_count:
                log_message(f"      ⚠ {crop_label(row['crop_id'], crop_id_map)} has "
                            f"{block_count} block(s) but this field resolved to only "
                            f"{len(lns)} — a block is missing '{row['field']}' "
                            f"(malformed .dnd?).")


def update_parameters(lines, param_values, param_ranges_df):
    """
    Return a copy of *lines* with parameter values replaced in place.

    Only the numeric value token (the field after the parameter name) is
    rewritten; each line's original leading token and surrounding whitespace
    are preserved, so fixed-width / tab-delimited .dnd formatting is not
    collapsed. A tied parameter (line_numbers with more than one entry, v4
    Task C) writes the SAME proposed value to every one of its lines — to the
    optimiser this is still one dimension; only the write fans out.
    """
    updated = copy.deepcopy(lines)
    for i, (_, row) in enumerate(param_ranges_df.iterrows()):
        if i >= len(param_values):
            break
        value = param_values[i]
        for line_no in row["line_numbers"]:
            line_no = int(line_no)   # 1-based, as the user reads it
            line_idx = line_no - 1
            if not (0 <= line_idx < len(updated)):
                log_message(f"⚠ Line {line_no} out of range for '{row['parameter_name']}'")
                continue
            original = updated[line_idx]
            had_newline = original.endswith("\n")
            # Group 1: leading whitespace + name token + following whitespace.
            # Group 2: the value token to replace.  Group 3: remainder (kept as-is).
            m = re.match(r"^(\s*\S+\s+)(\S+)(.*)$", original.rstrip("\n"))
            if m:
                new_line = f"{m.group(1)}{value:.6f}{m.group(3)}"
                updated[line_idx] = new_line + ("\n" if had_newline else "")
            else:
                log_message(f"⚠ Could not parse line {line_no} for '{row['parameter_name']}'")
    return updated


# ====================================================================
#  DNDC runner
# ====================================================================
def run_dndc(output_dir: str, root_folder: str, batch_file: str):
    """Execute DNDC95.exe with the given parameters."""
    dndc_exe = os.path.join(root_folder, "DNDC95.exe")
    if not os.path.exists(dndc_exe):
        raise FileNotFoundError(f"DNDC executable not found: {dndc_exe}")
    try:
        subprocess.run(
            [dndc_exe, "-root", root_folder, "-output", output_dir,
             "-s", batch_file, "-daily", "1"],
            check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
            text=True, timeout=600,
        )
        log_message("  ✓ DNDC run completed")
    except subprocess.TimeoutExpired:
        log_message("✗ DNDC timed out (600 s)")
        raise
    except subprocess.CalledProcessError as e:
        log_message(f"✗ DNDC failed: {e.stderr}")
        raise


# ====================================================================
#  Data readers & metrics
# ====================================================================
def read_modeled(resolve_info: dict, modeled_csv_path: str) -> pd.DataFrame:
    """Read the modelled output CSV, returning (Year, [Day], Value_MOD)."""
    if not check_file_exists(modeled_csv_path):
        return pd.DataFrame()
    try:
        yr   = resolve_info["year_col"]
        day  = resolve_info["day_col"]
        tgt  = resolve_info["target_col"]
        skip = resolve_info["data_start_row"]
        is_daily = resolve_info["timestamp"] == "daily"

        use_cols = [yr, day, tgt] if is_daily else [yr, tgt]
        names    = ["Year", "Day", "Value_MOD"] if is_daily else ["Year", "Value_MOD"]

        df = pd.read_csv(modeled_csv_path, skiprows=skip, header=None, usecols=use_cols)
        df.rename(columns=dict(zip(use_cols, names)), inplace=True)
        df["Year"] = pd.to_numeric(df["Year"], errors="coerce").fillna(0).astype(int)
        if is_daily:
            df["Day"] = pd.to_numeric(df["Day"], errors="coerce").fillna(0).astype(int)
        df["Value_MOD"] = pd.to_numeric(df["Value_MOD"], errors="coerce")
        return df.dropna(subset=["Value_MOD"])
    except Exception as e:
        log_message(f"✗ Read error ({os.path.basename(modeled_csv_path)}): {e}")
        return pd.DataFrame()


def read_observed(resolve_info: dict, observed_csv_path: str) -> pd.DataFrame:
    """Read the user-supplied observed-data CSV."""
    if not check_file_exists(observed_csv_path):
        return pd.DataFrame()
    try:
        is_daily = resolve_info["timestamp"] == "daily"
        if is_daily:
            df = pd.read_csv(
                observed_csv_path, skiprows=2, header=None,
                usecols=[0, 1, 2], names=["Year", "Day", "Value_OBS"],
            )
            df["Day"] = pd.to_numeric(df["Day"], errors="coerce").fillna(0).astype(int)
        else:
            df = pd.read_csv(
                observed_csv_path, skiprows=2, header=None,
                usecols=[0, 1], names=["Year", "Value_OBS"],
            )
        df["Year"]      = pd.to_numeric(df["Year"],      errors="coerce").fillna(0).astype(int)
        df["Value_OBS"] = pd.to_numeric(df["Value_OBS"], errors="coerce")
        return df.dropna(subset=["Value_OBS"])
    except Exception as e:
        log_message(f"✗ Observed read error: {e}")
        return pd.DataFrame()


# Tolerance below which a mean is treated as zero (KGE β / nRMSE guards) and
# below which observed variance is treated as degenerate (NSE / KGE α guards).
_ZERO_TOL = 1e-9

# The metrics recorded for every target on every iteration, in report order.
METRIC_KEYS = ["R2", "LR_R2", "RMSE", "nRMSE", "MAE", "MBE", "NSE", "KGE"]

# Metrics selectable as the optimiser objective (Task 7 dropdown / Task 1 loss).
OBJECTIVE_METRICS = ["RMSE", "nRMSE", "MAE", "NSE", "KGE"]


def calculate_metrics(y_true, y_pred) -> dict:
    """Compute R², LR-R², RMSE, nRMSE, MAE, MBE, NSE, KGE.

    NSE and KGE are added for the multi-target objective (Task 1). Both can be
    genuinely undefined for the data seen here — daily NEE means sit near zero,
    which makes KGE's β = μ_sim/μ_obs and any mean-normalised term blow up — so
    they return np.nan (not a silent wrong number) when the observed series is
    degenerate. The startup guards in build_target_specs() refuse to *optimise*
    on an undefined metric; here we simply record nan so the results table is
    honest rather than fabricated.
    """
    y_true = np.asarray(y_true, float)
    y_pred = np.asarray(y_pred, float)

    rmse = np.sqrt(mean_squared_error(y_true, y_pred))
    mae  = mean_absolute_error(y_true, y_pred)
    mbe  = float(np.mean(y_pred - y_true))

    # R² is undefined for fewer than two matched points.
    r2 = r2_score(y_true, y_pred) if len(y_true) >= 2 else np.nan

    # Normalise RMSE by the observed mean; use |mean| so signed variables
    # (fluxes such as NEE/MBE) yield a positive percentage, and fall back to
    # the observed range when the mean is ~0.
    mean_obs = float(np.mean(y_true))
    if abs(mean_obs) <= _ZERO_TOL:
        rng = float(np.max(y_true) - np.min(y_true))
        nrmse = (rmse / rng * 100) if rng != 0 else np.nan
    else:
        nrmse = rmse / abs(mean_obs) * 100

    try:
        lr_r2 = (
            LinearRegression()
            .fit(y_pred.reshape(-1, 1), y_true)
            .score(y_pred.reshape(-1, 1), y_true)
        )
    except Exception:
        lr_r2 = np.nan

    # NSE = 1 − Σ(obs−sim)² / Σ(obs−mean_obs)². Undefined when observed variance
    # is ~0 (denominator → 0): return nan rather than ±inf.
    denom = float(np.sum((y_true - mean_obs) ** 2))
    if denom <= _ZERO_TOL or len(y_true) < 2:
        nse = np.nan
    else:
        nse = 1.0 - float(np.sum((y_true - y_pred) ** 2)) / denom

    # KGE = 1 − sqrt((r−1)² + (α−1)² + (β−1)²), r = Pearson corr,
    # α = σ_sim/σ_obs, β = μ_sim/μ_obs. β is undefined when |μ_obs| ~ 0
    # (the real daily-NEE case), and α when σ_obs ~ 0 → nan.
    std_obs = float(np.std(y_true))
    std_sim = float(np.std(y_pred))
    if abs(mean_obs) <= _ZERO_TOL or std_obs <= _ZERO_TOL or len(y_true) < 2:
        kge = np.nan
    else:
        if std_sim <= _ZERO_TOL:
            r = np.nan
        else:
            with np.errstate(invalid="ignore"):
                r = float(np.corrcoef(y_true, y_pred)[0, 1])
        if not np.isfinite(r):
            kge = np.nan
        else:
            alpha = std_sim / std_obs
            beta  = float(np.mean(y_pred)) / mean_obs
            kge = 1.0 - math.sqrt((r - 1) ** 2 + (alpha - 1) ** 2 + (beta - 1) ** 2)

    return {"R2": r2, "LR_R2": lr_r2, "RMSE": rmse, "nRMSE": nrmse,
            "MAE": mae, "MBE": mbe, "NSE": nse, "KGE": kge}


def target_loss(metric: str, metrics: dict, sigma_obs: float) -> float:
    """Per-target loss the composite objective sums, by selected metric.

    RMSE / MAE are divided by σ_obs so targets in different units (kgC/ha/d,
    °C, kg/ha) become dimensionless and comparable — without this the
    largest-magnitude target silently dominates regardless of its weight, which
    is the specific objection a reviewer raised. nRMSE is already a percentage
    and NSE/KGE are already dimensionless skill scores mapped so that 0 is
    perfect and larger is worse (1 − score). σ_obs is fixed at startup, never
    recomputed per iteration (see build_target_specs).
    """
    if metric == "RMSE":
        return metrics["RMSE"] / sigma_obs
    if metric == "MAE":
        return metrics["MAE"] / sigma_obs
    if metric == "nRMSE":
        return metrics["nRMSE"] / 100.0
    if metric == "NSE":
        return 1.0 - metrics["NSE"]
    if metric == "KGE":
        return 1.0 - metrics["KGE"]
    raise ValueError(f"Unknown objective metric: {metric!r}")


def read_and_match(resolve_info, modeled_csv_path, observed_csv_path,
                   conversion_factor=None):
    """Read both CSVs, merge, and compute goodness-of-fit metrics."""
    mod_df = read_modeled(resolve_info, modeled_csv_path)
    obs_df = read_observed(resolve_info, observed_csv_path)
    if mod_df.empty or obs_df.empty:
        return None, pd.DataFrame()

    if conversion_factor and conversion_factor != 0 and conversion_factor != 1.0:
        mod_df["Value_MOD"] = mod_df["Value_MOD"] / conversion_factor

    is_daily = resolve_info["timestamp"] == "daily"
    keys = ["Year", "Day"] if is_daily else ["Year"]
    for c in keys:
        mod_df[c] = mod_df[c].astype(int)
        obs_df[c] = obs_df[c].astype(int)

    merged = pd.merge(mod_df, obs_df, on=keys, how="inner")
    merged.dropna(subset=["Value_OBS"], inplace=True)
    if merged.empty:
        return None, pd.DataFrame()
    return calculate_metrics(merged["Value_OBS"], merged["Value_MOD"]), merged


# ====================================================================
#  Failure taxonomy  (Task 2)
# ====================================================================
# A reviewer asked how the tool distinguishes a simulation that fails because a
# parameter combination is genuinely infeasible (informative — the penalty is
# appropriate and the optimiser should avoid that region) from one that fails
# for an unrelated computational reason (which biases the calibration). The tool
# cannot decide this, but it records enough for the user to judge:
#   • failures CLUSTERED in parameter space  → likely genuine model refusal.
#   • failures SCATTERED across unrelated regions → likely environmental /
#     computational causes; the penalty may bias results and the run is suspect.
# The classifier tags every failed evaluation; the user reads the pattern.
FAIL_EXE_NONZERO   = "EXE_NONZERO_EXIT"   # DNDC returned a non-zero exit code
FAIL_EXE_TIMEOUT   = "EXE_TIMEOUT"        # DNDC exceeded the run timeout
FAIL_NO_FRESH      = "NO_FRESH_OUTPUT"    # clean exit but no record folder newer than run start
FAIL_MISSING_CSV   = "MISSING_CSV"        # expected output CSV absent
FAIL_PARSE         = "PARSE_ERROR"        # CSV present but unreadable / column out of range
FAIL_NO_MATCH      = "NO_MATCHED_DATA"    # parsed, but zero rows survived the observed/modelled merge
FAIL_UNKNOWN       = "UNKNOWN"            # anything else (exception repr captured in message)

FAILURE_CLASSES = [
    FAIL_EXE_NONZERO, FAIL_EXE_TIMEOUT, FAIL_NO_FRESH, FAIL_MISSING_CSV,
    FAIL_PARSE, FAIL_NO_MATCH, FAIL_UNKNOWN,
]


class TargetReadError(Exception):
    """A per-target read/match failure carrying its taxonomy class (Task 2)."""

    def __init__(self, failure_class: str, message: str):
        super().__init__(message)
        self.failure_class = failure_class
        self.message = message


def read_and_match_classified(resolve_info, modeled_csv_path, observed_csv_path,
                              conversion_factor=None):
    """Like read_and_match but raises TargetReadError classifying *why* it failed.

    Distinguishes MISSING_CSV / PARSE_ERROR / NO_MATCHED_DATA so the failure
    taxonomy (Task 2) can be recorded. The observed CSV is the user's and is
    validated once at startup, so read problems here are attributed to the
    modelled side.
    """
    if not os.path.exists(modeled_csv_path):
        raise TargetReadError(FAIL_MISSING_CSV,
                              f"Modelled CSV not found: {os.path.basename(modeled_csv_path)}")

    try:
        mod_df = read_modeled(resolve_info, modeled_csv_path)
        obs_df = read_observed(resolve_info, observed_csv_path)
    except Exception as e:  # column out of range, malformed rows, etc.
        raise TargetReadError(FAIL_PARSE, f"Parse error: {e!r}")

    if mod_df.empty:
        # File exists but produced no usable numeric rows in the target column.
        raise TargetReadError(FAIL_PARSE,
                              f"No parseable rows in {os.path.basename(modeled_csv_path)}")
    if obs_df.empty:
        raise TargetReadError(FAIL_NO_MATCH, "Observed CSV produced no usable rows")

    if conversion_factor and conversion_factor != 0 and conversion_factor != 1.0:
        mod_df["Value_MOD"] = mod_df["Value_MOD"] / conversion_factor

    is_daily = resolve_info["timestamp"] == "daily"
    keys = ["Year", "Day"] if is_daily else ["Year"]
    for c in keys:
        mod_df[c] = mod_df[c].astype(int)
        obs_df[c] = obs_df[c].astype(int)

    merged = pd.merge(mod_df, obs_df, on=keys, how="inner")
    merged.dropna(subset=["Value_OBS"], inplace=True)
    if merged.empty:
        raise TargetReadError(FAIL_NO_MATCH,
                              "Zero rows survived the observed/modelled merge")
    return calculate_metrics(merged["Value_OBS"], merged["Value_MOD"]), merged


# ====================================================================
#  Checkpoint saving
# ====================================================================
def save_iteration_outputs(results_dir: str, iteration: int, dndc_record_dir: str):
    """Copy the DNDC record folder into iteration_outputs/iter_NNNN/."""
    iter_dir = os.path.join(results_dir, "iteration_outputs", f"iter_{iteration:04d}")
    try:
        if os.path.exists(dndc_record_dir):
            shutil.copytree(dndc_record_dir, iter_dir, dirs_exist_ok=True)
    except Exception as e:
        log_message(f"⚠ Failed to save iteration {iteration} outputs: {e}")


# ====================================================================
#  Optimization core
# ====================================================================
def _slugify(text: str) -> str:
    """Filesystem/column-safe short slug from an arbitrary label."""
    s = re.sub(r"[^0-9A-Za-z]+", "_", str(text)).strip("_").lower()
    return s or "target"


def build_target_specs(target_configs, objective_metric):
    """Turn raw target configs into fully resolved target specs (Task 1).

    Returns (specs, errors). *specs* is an ordered list of dicts as described in
    the spec; *errors* aggregates every startup problem (all reported at once,
    not just the first) so a mis-specified run fails cleanly before any DNDC
    call. σ_obs and μ_obs are computed once here from the full observed CSV and
    held fixed for the whole run — recomputing per iteration over the varying
    matched subset would make f(θ) non-stationary and the GP surrogate
    meaningless.
    """
    specs: list[dict] = []
    errors: list[str] = []
    used_ids: set[str] = set()

    for i, tc in enumerate(target_configs):
        label_hint = tc.get("param_key") or f"target{i + 1}"
        info = resolve(tc.get("file_key"), tc.get("param_key"), tc.get("stage3"))
        if not info:
            errors.append(f"Target #{i + 1} ({label_hint}): could not resolve "
                          f"file/parameter/stage selection.")
            continue

        # Unique slug for filenames/columns: prefer an explicit id, else derive.
        base_id = _slugify(tc.get("id") or tc.get("param_key")
                           or info.get("display", label_hint))
        tid = base_id
        n = 2
        while tid in used_ids:
            tid = f"{base_id}_{n}"
            n += 1
        used_ids.add(tid)

        observed_csv = tc.get("observed_csv", "")
        stage3 = tc.get("stage3")
        label = info["display"] + (f" @ {stage3}" if stage3 else "")

        try:
            weight = float(tc.get("weight", 1.0))
        except Exception:
            weight = 1.0
            errors.append(f"Target '{tid}': weight not numeric — defaulting to 1.0.")
        if weight < 0:
            errors.append(f"Target '{tid}': negative weight ({weight}).")

        conv = tc.get("conversion_factor")
        try:
            conv = float(conv) if conv not in (None, "", 0) else None
        except Exception:
            conv = None
        if conv == 1.0:
            conv = None

        # σ_obs / μ_obs from the FULL observed series (fixed for the run).
        sigma_obs = np.nan
        mean_obs = np.nan
        if not observed_csv or not os.path.exists(observed_csv):
            errors.append(f"Target '{tid}': observed CSV not found: {observed_csv!r}")
        else:
            obs_df = read_observed(info, observed_csv)
            if obs_df.empty:
                errors.append(f"Target '{tid}': observed CSV has no usable rows.")
            else:
                vals = obs_df["Value_OBS"].to_numpy(dtype=float)
                sigma_obs = float(np.std(vals))    # population σ, ddof=0
                mean_obs = float(np.mean(vals))

        specs.append({
            "id": tid,
            "label": label,
            "file_key": tc.get("file_key"),
            "param_key": tc.get("param_key"),
            "stage3": stage3,
            "observed_csv": observed_csv,
            "weight": weight,
            "conversion_factor": conv,
            "resolve_info": info,
            "sigma_obs": sigma_obs,
            "mean_obs": mean_obs,
        })

    active = [s for s in specs if s["weight"] > 0]
    if not active:
        errors.append("At least one target must have weight > 0 "
                      "(the objective needs something to minimise).")

    # σ normalisation guard: RMSE/MAE divide by σ_obs, so a zero or non-finite
    # σ would blow up the objective. Only enforce for targets whose loss uses σ.
    for s in active:
        if objective_metric in ("RMSE", "MAE"):
            if not np.isfinite(s["sigma_obs"]) or s["sigma_obs"] <= _ZERO_TOL:
                errors.append(
                    f"Target '{s['id']}': observed σ is zero/undefined "
                    f"({s['sigma_obs']}) — cannot normalise {objective_metric}. "
                    f"Its observations have no spread.")
        if objective_metric == "NSE":
            if not np.isfinite(s["sigma_obs"]) or s["sigma_obs"] <= _ZERO_TOL:
                errors.append(
                    f"Target '{s['id']}': observed variance ~0 — NSE is undefined "
                    f"(denominator → 0). Choose another objective metric.")
        if objective_metric == "KGE":
            if not np.isfinite(s["mean_obs"]) or abs(s["mean_obs"]) <= _ZERO_TOL:
                errors.append(
                    f"Target '{s['id']}': observed mean ~0 — KGE's β = μ_sim/μ_obs "
                    f"is undefined (the daily-NEE case). Choose another objective "
                    f"metric for this target.")
            if not np.isfinite(s["sigma_obs"]) or s["sigma_obs"] <= _ZERO_TOL:
                errors.append(
                    f"Target '{s['id']}': observed σ ~0 — KGE's α = σ_sim/σ_obs "
                    f"is undefined.")

    # Normalise weights of active targets to sum to 1 so f(θ) is O(1) and
    # comparable across runs. Diagnostic (weight 0) targets keep weight 0.
    total_w = sum(s["weight"] for s in active)
    for s in specs:
        s["norm_weight"] = (s["weight"] / total_w) if (s["weight"] > 0 and total_w > 0) else 0.0

    return specs, errors


def evaluate_all_targets(specs, dndc_dir, objective_metric):
    """Read every target from one fresh DNDC record folder and score it.

    One DNDC invocation writes all output CSVs, so evaluating N targets costs N
    pandas reads and zero extra simulation time — this is what makes the
    multi-target objective cheap. Returns
    ``(target_metrics, target_merged, composite, failure)`` where *composite* is
    the weighted σ-normalised loss over weight>0 targets (None if the evaluation
    is penalised) and *failure* is ``(failure_class, target_id, message)`` or
    None. Diagnostic (weight 0) targets are read and scored but never penalise.
    """
    target_metrics: dict = {}
    target_merged: dict = {}
    failure = None
    nan_metrics = {k: np.nan for k in METRIC_KEYS}

    for s in specs:
        csv_path = get_modeled_csv_path(s["resolve_info"], dndc_dir)
        try:
            m, merged = read_and_match_classified(
                s["resolve_info"], csv_path, s["observed_csv"], s["conversion_factor"])
            target_metrics[s["id"]] = m
            target_merged[s["id"]] = merged
        except TargetReadError as e:
            target_metrics[s["id"]] = dict(nan_metrics)
            target_merged[s["id"]] = pd.DataFrame()
            # Only a weight>0 target failing makes the evaluation infeasible.
            if s["weight"] > 0 and failure is None:
                failure = (e.failure_class, s["id"], e.message)

    if failure is not None:
        return target_metrics, target_merged, None, failure

    # Composite = Σ (w_k · loss_k) / Σ w_k over weight>0 targets. Weights are
    # pre-normalised to sum to 1, so the denominator is 1; we divide anyway to
    # stay correct if that ever changes.
    num = 0.0
    den = 0.0
    for s in specs:
        w = s["norm_weight"]
        if w <= 0:
            continue
        loss = target_loss(objective_metric, target_metrics[s["id"]], s["sigma_obs"])
        if not np.isfinite(loss):
            # Selected metric undefined on the matched subset despite startup
            # guards (e.g. a degenerate matched window). Penalise rather than
            # feed nan to the GP.
            return target_metrics, target_merged, None, (
                FAIL_UNKNOWN, s["id"],
                f"{objective_metric} loss non-finite on matched data")
        num += w * loss
        den += w
    composite = num / den if den > 0 else None
    return target_metrics, target_merged, composite, failure


def objective_function(params, ctx):
    """One evaluation: update .dnd → run DNDC once → score all targets.

    Returns the weighted composite loss, or ``ctx['penalty_value']`` — a large
    *finite* number (np.inf would break the GP surrogate) — when the evaluation
    fails, so one bad parameter combination penalises that point rather than
    aborting the run. Every target's full metrics, the composite, and any
    failure are stashed in ``ctx['eval_cache']`` for the callback, so the output
    CSVs are read once per iteration, not twice. Runs on the worker thread, so
    *root_folder* is passed in rather than read from a Tk widget.
    """
    cache = ctx["eval_cache"]
    cache.update({"target_metrics": None, "target_merged": None, "dndc_dir": None,
                  "composite": None, "failure": None, "params": list(params)})

    dnd_file = ctx["dnd_file"]
    penalty = ctx["penalty_value"]
    try:
        updated_lines = update_parameters(ctx["lines"], params, ctx["param_ranges_df"])
        write_dnd_file(dnd_file, updated_lines)

        # Snapshot the .dnd BEFORE run_dndc — DNDC overwrites parameters
        # (e.g. Accumulative_temperature) in the file during simulation.
        if ctx.get("dnd_backup_dir"):
            try:
                shutil.copy(dnd_file, os.path.join(ctx["dnd_backup_dir"], "_pending.dnd"))
            except Exception:
                pass

        run_start = time.time()
        try:
            run_dndc(ctx["paths"]["output_dir"], ctx["root_folder"], ctx["batch_file"])
        except subprocess.TimeoutExpired as e:
            cache["failure"] = (FAIL_EXE_TIMEOUT, "", f"DNDC timed out: {e}")
            return penalty
        except subprocess.CalledProcessError as e:
            stderr = (e.stderr or "")[:500]
            cache["failure"] = (FAIL_EXE_NONZERO, "",
                                f"DNDC exit {e.returncode}: {stderr}")
            return penalty

        dndc_dir = detect_dndc_output_folder(ctx["paths"]["batch_record_root"],
                                             newer_than=run_start)
        if not dndc_dir:
            cache["failure"] = (FAIL_NO_FRESH, "",
                                "Clean exit but no record folder newer than run start")
            log_message("  ✗ No fresh DNDC output — applying penalty")
            return penalty

        target_metrics, target_merged, composite, failure = evaluate_all_targets(
            ctx["specs"], dndc_dir, ctx["objective_metric"])
        cache.update({"target_metrics": target_metrics, "target_merged": target_merged,
                      "dndc_dir": dndc_dir, "composite": composite, "failure": failure})
        if composite is None:
            return penalty
        return composite

    except Exception as e:
        cache["failure"] = (FAIL_UNKNOWN, "", repr(e))
        log_message(f"  ✗ Evaluation failed, applying penalty: {e}")
        return penalty


def _extract_original_params(param_ranges_df):
    """Baseline θ for every parameter: the first-occurrence value from
    ``preexisting_values`` (populated once, pre-mutation, by
    populate_preexisting_values — see v4 Task C)."""
    return [row["preexisting_values"][0] if row["preexisting_values"] else 0.0
            for _, row in param_ranges_df.iterrows()]


def _fmt_breakdown(specs, target_metrics, objective_metric):
    """Compact per-target log fragment, e.g. 'nee RMSE=3.81 | soilT RMSE=1.22 (diag)'."""
    parts = []
    for s in specs:
        m = target_metrics.get(s["id"], {})
        val = m.get(objective_metric, np.nan)
        tag = " (diag)" if s["weight"] <= 0 else ""
        parts.append(f"{s['id']} {objective_metric}={val:.3g}{tag}")
    return " | ".join(parts)


class ScipySobol(InitialPointGenerator):
    """Sobol' initial-point generator backed by scipy.stats.qmc.Sobol.

    scikit-optimize (through 0.10.2) vendors a Sobol' implementation hard-capped
    at 40 search dimensions — it raises "I4_SOBOL ... 1 <= DIM_NUM <= 40" for
    larger parameter sets. scipy's QMC Sobol' has no such limit, so this keeps
    the manuscript's Sobol' initialisation valid when calibrating >40 parameters
    (e.g. crop-response parameters replicated across many .dnd lines). Points are
    drawn in the unit cube and mapped onto the (normalised) search space exactly
    as skopt's own generator does, so downstream behaviour is unchanged; the seed
    is derived from *random_state* so runs stay reproducible.
    """

    def __init__(self, randomize: bool = True):
        self.randomize = randomize

    def generate(self, dimensions, n_samples, random_state=None):
        space = Space(dimensions)
        n_dim = space.n_dims
        transformer = space.get_transformer()
        space.set_transformer("normalize")

        seed = int(check_random_state(random_state).randint(0, 2 ** 31 - 1))
        sampler = qmc.Sobol(d=n_dim, scramble=self.randomize, seed=seed)
        # A non-power-of-2 sample count only weakens the balance property; the
        # points are still a valid Sobol' set. Suppress the noisy warning.
        with np.errstate(all="ignore"):
            import warnings
            with warnings.catch_warnings():
                warnings.simplefilter("ignore")
                unit = sampler.random(n_samples)

        points = space.inverse_transform(unit)
        space.set_transformer(transformer)
        return points


def _resolve_initial_point_generator(name):
    """Map the configured generator name to what gp_minimize should receive.

    "sobol" is routed through scipy (see ScipySobol) to lift skopt's 40-dim cap;
    every other name is passed through unchanged as a skopt string.
    """
    if str(name).lower() == "sobol":
        return ScipySobol(), "sobol (scipy.qmc, >40-dim safe)"
    return name, str(name)


def bayesian_optimization(
    param_ranges, param_ranges_df, lines, specs, paths, batch_file, dnd_file,
    root_folder, total_iterations, objective_metric, n_initial_points,
    acq_func, initial_point_generator, random_state,
    save_dnd_backups, save_iter_results, failures,
):
    """Run gp_minimize over the multi-target composite objective.

    Returns ``(all_results, best, opt_result)`` where *best* is a dict with
    keys ``iteration/params/f/target_metrics/target_merged`` and *opt_result*
    is the skopt OptimizeResult (needed for the GP diagnostics export, Task 3;
    None if the run stopped before the optimizer produced a result).
    """
    log_message(f"\n{'━' * 50}\n  Bayesian Optimization ({len(specs)} target(s))\n{'━' * 50}")

    all_results: list[dict] = []
    best = {"iteration": 0, "params": None, "f": np.inf,
            "target_metrics": None, "target_merged": None}
    iteration_counter = 0

    results_dir = paths["results_dir"]
    os.makedirs(results_dir, exist_ok=True)

    dnd_backup_dir = os.path.join(results_dir, "dnd_backups")
    if save_dnd_backups:
        os.makedirs(dnd_backup_dir, exist_ok=True)

    # ── Baseline run ────────────────────────────────────────────────
    log_message("\n  ⓪ Baseline: running with original parameters...")
    write_dnd_file(dnd_file, lines)
    if save_dnd_backups:
        try:
            shutil.copy(dnd_file, os.path.join(dnd_backup_dir, "iter_0000_baseline.dnd"))
        except Exception:
            pass

    baseline_start = time.time()
    baseline_f = None
    original_params = _extract_original_params(param_ranges_df)
    try:
        run_dndc(paths["output_dir"], root_folder, batch_file)
        dndc_dir = detect_dndc_output_folder(paths["batch_record_root"], newer_than=baseline_start)
        if not dndc_dir:
            log_message("    ⚠ Baseline produced no fresh output")
        else:
            b_metrics, b_merged, baseline_f, b_failure = evaluate_all_targets(
                specs, dndc_dir, objective_metric)
            if b_failure is not None:
                log_message(f"    ⚠ Baseline failed on target '{b_failure[1]}': "
                            f"{b_failure[0]}")
            else:
                all_results.append({
                    "Iteration": 0, "Parameters": original_params, "f": baseline_f,
                    "TargetMetrics": b_metrics, "TargetMerged": b_merged,
                })
                best.update({"iteration": 0, "params": original_params, "f": baseline_f,
                             "target_metrics": b_metrics, "target_merged": b_merged})
                log_message(f"    f={baseline_f:.4f} | "
                            f"{_fmt_breakdown(specs, b_metrics, objective_metric)}")
                if save_iter_results:
                    save_iteration_outputs(results_dir, 0, dndc_dir)
    except Exception as e:
        log_message(f"    ⚠ Baseline error: {e}")

    # Penalty for failed evaluations derives from the baseline composite: finite
    # (np.inf breaks the GP surrogate) but far worse than any plausible loss.
    penalty_value = (baseline_f * 100.0
                     if baseline_f is not None and np.isfinite(baseline_f) and baseline_f > 0
                     else 1e6)

    eval_cache: dict = {}
    ctx = {
        "param_ranges_df": param_ranges_df, "lines": lines, "specs": specs,
        "paths": paths, "batch_file": batch_file, "dnd_file": dnd_file,
        "root_folder": root_folder, "penalty_value": penalty_value,
        "objective_metric": objective_metric, "eval_cache": eval_cache,
        "dnd_backup_dir": dnd_backup_dir if save_dnd_backups else None,
    }

    # ── Iteration callback ──────────────────────────────────────────
    def callback(res):
        nonlocal iteration_counter
        iteration_counter += 1

        global stop_calibration_flag
        if stop_calibration_flag:
            raise StopIteration("Stopped by user.")

        try:
            current_f = res.func_vals[-1]
            params = list(res.x_iters[-1])
            target_metrics = eval_cache.get("target_metrics")
            target_merged  = eval_cache.get("target_merged")
            dndc_dir       = eval_cache.get("dndc_dir")
            failure        = eval_cache.get("failure")

            pct = (iteration_counter / total_iterations) * 100
            _set_progress(pct)

            if target_metrics is None or eval_cache.get("composite") is None:
                # Penalised evaluation — record the classified failure (Task 2).
                fclass, ftid, fmsg = failure or (FAIL_UNKNOWN, "", "unknown")
                failures.append({
                    "iteration": iteration_counter,
                    "timestamp": datetime.now().isoformat(timespec="seconds"),
                    "failure_class": fclass, "target_id": ftid, "message": fmsg,
                    "params": eval_cache.get("params", params),
                })
                log_message(f"\n  · Iter {iteration_counter}/{total_iterations} "
                            f"— penalised [{fclass}"
                            f"{(' ' + ftid) if ftid else ''}]")
                return

            all_results.append({
                "Iteration": iteration_counter, "Parameters": params, "f": current_f,
                "TargetMetrics": target_metrics, "TargetMerged": target_merged,
            })

            is_new_best = current_f < best["f"]
            if is_new_best:
                best.update({"iteration": iteration_counter, "params": params,
                             "f": current_f, "target_metrics": target_metrics,
                             "target_merged": target_merged})

            marker = "★" if is_new_best else "·"
            log_message(f"\n  {marker} Iter {iteration_counter}/{total_iterations}  "
                        f"f={current_f:.4f} | "
                        f"{_fmt_breakdown(specs, target_metrics, objective_metric)}")

            if save_dnd_backups:
                pending = os.path.join(dnd_backup_dir, "_pending.dnd")
                final   = os.path.join(dnd_backup_dir, f"iter_{iteration_counter:04d}.dnd")
                try:
                    if os.path.exists(pending):
                        shutil.move(pending, final)
                except Exception:
                    pass
            if save_iter_results and dndc_dir:
                save_iteration_outputs(results_dir, iteration_counter, dndc_dir)

        except StopIteration:
            raise
        except Exception as e:
            log_message(f"  ✗ Iteration {iteration_counter} error: {e}")

    # ── Resolve optimiser configuration ─────────────────────────────
    # Reserve a few random exploration points but leave budget for GP-guided
    # steps. n_initial_points None → the existing auto heuristic; a small budget
    # is clamped so skopt does not raise. (Historically the default equalled
    # n_calls, so every evaluation was random and the surrogate never ran.)
    if n_initial_points is not None:
        n_initial = max(1, min(int(n_initial_points), total_iterations))
    elif total_iterations <= 5:
        n_initial = total_iterations
    else:
        n_initial = min(total_iterations - 1, max(5, total_iterations // 5))

    # scikit-optimize's bundled Sobol' caps at 40 search dimensions; route
    # "sobol" through scipy's QMC Sobol' so >40-parameter calibrations still get
    # a genuine Sobol' initialisation (see ScipySobol).
    ipg, ipg_desc = _resolve_initial_point_generator(initial_point_generator)

    # Surface the resolved optimiser config so what actually ran is never in
    # doubt (Task 0.3). The manuscript specifies pure EI + a Sobol sequence;
    # both were previously left to skopt defaults (gp_hedge + random).
    log_message(
        f"\n  Optimiser configuration:"
        f"\n    acq_func                = {acq_func}"
        f"\n    initial_point_generator = {ipg_desc}"
        f"\n    n_calls                 = {total_iterations}"
        f"\n    n_initial_points        = {n_initial}"
        f"\n    n_parameters            = {len(param_ranges)}"
        f"\n    random_state            = {random_state}"
        f"\n    objective_metric        = {objective_metric}"
    )

    opt_result = None
    try:
        opt_result = gp_minimize(
            lambda p: objective_function(p, ctx),
            param_ranges,
            n_calls=total_iterations,
            n_initial_points=n_initial,
            acq_func=acq_func,
            initial_point_generator=ipg,
            callback=callback,
            random_state=random_state,
            n_jobs=1,
        )
        log_message("\n  ✓ Optimization complete.")
    except StopIteration:
        log_message("\n  ⏹ Stopped by user. Saving results...")

    return all_results, best, opt_result


# ====================================================================
#  Provenance + machine-readable outputs  (Tasks 2, 5, 6)
# ====================================================================
def _jsonable(v):
    """Coerce numpy / NaN values into plain JSON-serialisable Python."""
    if isinstance(v, (np.floating, float)):
        f = float(v)
        return f if math.isfinite(f) else None
    if isinstance(v, (np.integer,)):
        return int(v)
    if isinstance(v, dict):
        return {k: _jsonable(x) for k, x in v.items()}
    if isinstance(v, (list, tuple)):
        return [_jsonable(x) for x in v]
    return v


def build_resolved_config(cfg, specs, param_ranges_df=None):
    """Assemble the run's provenance record (written as run_config.json).

    Captures every setting plus the computed σ_obs per target, the tool version
    and an ISO timestamp, so any run is exactly reproducible from this artefact.
    When *param_ranges_df* is given, also records — per tied parameter (v4
    Task C) — the resolved line numbers and pre-existing values, so a tied
    run's exact provenance is complete without re-running discovery.
    """
    resolved = {
        "tool_version": TOOL_VERSION,
        "timestamp": datetime.now(timezone.utc).isoformat(timespec="seconds"),
        "root_folder": cfg.get("root_folder"),
        "site_name": cfg.get("site_name"),
        "batch_file": cfg.get("batch_file"),
        "dnd_file": cfg.get("dnd_file"),
        "param_csv": cfg.get("param_csv"),
        "objective_metric": cfg.get("objective_metric"),
        "iterations": cfg.get("iterations"),
        "n_initial_points": cfg.get("n_initial_points"),
        "acq_func": cfg.get("acq_func"),
        "initial_point_generator": cfg.get("initial_point_generator"),
        "random_state": cfg.get("random_state"),
        "save_dnd_backups": cfg.get("save_dnd_backups"),
        "save_iter_results": cfg.get("save_iter_results"),
        "targets": [
            {
                "id": s["id"], "label": s["label"], "file_key": s["file_key"],
                "param_key": s["param_key"], "stage3": s["stage3"],
                "observed_csv": s["observed_csv"], "weight": s["weight"],
                "norm_weight": s.get("norm_weight", 0.0),
                "conversion_factor": s["conversion_factor"],
                "sigma_obs": _jsonable(s["sigma_obs"]),
                "diagnostic": s["weight"] <= 0,
            }
            for s in specs
        ],
    }
    if param_ranges_df is not None:
        resolved["tied_parameters"] = [
            {
                "name": row["parameter_name"], "kind": row["kind"],
                "mode": row.get("mode", "range"),
                "choices": _jsonable(row.get("choices")),
                "crop_id": _jsonable(row.get("crop_id")), "field": row.get("field"),
                "line_numbers": [int(n) for n in row["line_numbers"]],
                "preexisting_values": _jsonable(list(row["preexisting_values"])),
            }
            for _, row in param_ranges_df.iterrows() if row["kind"] != "single"
        ]
    return resolved


def write_run_config(results_dir, resolved_config):
    """Always-written provenance record: results_dir/run_config.json."""
    try:
        os.makedirs(results_dir, exist_ok=True)
        path = os.path.join(results_dir, "run_config.json")
        with open(path, "w", encoding="utf-8") as f:
            json.dump(_jsonable(resolved_config), f, indent=2)
        log_message(f"  ✓ Run config written: {path}")
    except Exception as e:
        log_message(f"  ⚠ Could not write run_config.json: {e}")


def write_failures(results_dir, failures, param_names):
    """Write results_dir/failures.csv (Task 2). Always written, even if empty,
    so its absence never has to be interpreted."""
    try:
        os.makedirs(results_dir, exist_ok=True)
        path = os.path.join(results_dir, "failures.csv")
        cols = ["iteration", "timestamp", "failure_class", "target_id", "message"] + list(param_names)
        rows = []
        for fr in failures:
            base = {c: fr.get(c, "") for c in cols[:5]}
            for i, pn in enumerate(param_names):
                pv = fr.get("params", [])
                base[pn] = pv[i] if i < len(pv) else ""
            rows.append(base)
        pd.DataFrame(rows, columns=cols).to_csv(path, index=False)
        log_message(f"  ✓ Failures log written ({len(failures)} row(s)): {path}")
    except Exception as e:
        log_message(f"  ⚠ Could not write failures.csv: {e}")


def _failure_counts(failures):
    counts = {c: 0 for c in FAILURE_CLASSES}
    for fr in failures:
        counts[fr.get("failure_class", FAIL_UNKNOWN)] = \
            counts.get(fr.get("failure_class", FAIL_UNKNOWN), 0) + 1
    return {k: v for k, v in counts.items() if v}


def write_run_summary(results_dir, resolved_config, specs, best, all_results, failures):
    """Write results_dir/run_summary.json (Task 6) — the machine-readable digest
    that build_matrix.py consumes."""
    baseline = next((r for r in all_results if r["Iteration"] == 0), None)

    def _target_block(tm):
        out = {}
        for s in specs:
            m = (tm or {}).get(s["id"], {})
            out[s["id"]] = {
                "weight": s["weight"],
                **{k: _jsonable(m.get(k, np.nan)) for k in METRIC_KEYS},
            }
        return out

    summary = {
        "run_id": resolved_config.get("site_name"),
        "site": resolved_config.get("site_name"),
        "timestamp": resolved_config.get("timestamp"),
        "config_path": os.path.join(results_dir, "run_config.json"),
        "objective_metric": resolved_config.get("objective_metric"),
        "best_iteration": best.get("iteration"),
        "best_params": dict(zip(
            resolved_config.get("_param_names", []),
            [_jsonable(p) for p in (best.get("params") or [])])),
        "f_composite": _jsonable(best.get("f")),
        "targets": _target_block(best.get("target_metrics")),
        "baseline": _target_block(baseline.get("TargetMetrics") if baseline else None),
        "failures": _failure_counts(failures),
    }
    try:
        path = os.path.join(results_dir, "run_summary.json")
        with open(path, "w", encoding="utf-8") as f:
            json.dump(_jsonable(summary), f, indent=2)
        log_message(f"  ✓ Run summary written: {path}")
    except Exception as e:
        log_message(f"  ⚠ Could not write run_summary.json: {e}")


# ====================================================================
#  GP diagnostics export  (Task 3)
# ====================================================================
def _expected_improvement(mu, sigma, f_star):
    """EI for a *minimisation* problem, matching the manuscript formula:
    EI = (f* − μ)Φ(Z) + σφ(Z), Z = (f* − μ)/σ, and EI = 0 where σ = 0."""
    mu = np.asarray(mu, float)
    sigma = np.asarray(sigma, float)
    ei = np.zeros_like(mu)
    mask = sigma > 0
    z = np.zeros_like(mu)
    z[mask] = (f_star - mu[mask]) / sigma[mask]
    ei[mask] = ((f_star - mu[mask]) * norm.cdf(z[mask])
                + sigma[mask] * norm.pdf(z[mask]))
    return ei


def export_gp_diagnostics(results_dir, opt_result, param_ranges_df, param_ranges):
    """Write convergence / evaluations / per-parameter GP slices (Task 3).

    Real replacements for two hand-drawn manuscript figures. The GP slices MUST
    query the surrogate through res.space.transform: skopt fits in an internally
    transformed space, and predicting on raw parameter values silently returns
    garbage. Guarded so an early-stopped run (no fitted model) skips cleanly.
    """
    gp_dir = os.path.join(results_dir, "gp_diagnostics")
    try:
        os.makedirs(gp_dir, exist_ok=True)
    except Exception as e:
        log_message(f"  ⚠ Could not create gp_diagnostics dir: {e}")
        return

    param_names = param_ranges_df["parameter_name"].tolist()

    if opt_result is None:
        log_message("  ⚠ GP diagnostics skipped: no optimizer result.")
        return

    # 1. convergence.csv — iteration, f, best_so_far
    try:
        fvals = list(opt_result.func_vals)
        best_so_far, running = [], np.inf
        for v in fvals:
            running = min(running, v)
            best_so_far.append(running)
        pd.DataFrame({
            "iteration": list(range(1, len(fvals) + 1)),
            "f": fvals, "best_so_far": best_so_far,
        }).to_csv(os.path.join(gp_dir, "convergence.csv"), index=False)
    except Exception as e:
        log_message(f"  ⚠ convergence.csv failed: {e}")

    # 2. evaluations.csv — iteration, <params...>, f
    try:
        rows = []
        for i, (x, f) in enumerate(zip(opt_result.x_iters, opt_result.func_vals), start=1):
            rows.append([i, *list(x), f])
        pd.DataFrame(rows, columns=["iteration", *param_names, "f"]).to_csv(
            os.path.join(gp_dir, "evaluations.csv"), index=False)
    except Exception as e:
        log_message(f"  ⚠ evaluations.csv failed: {e}")

    # 3. gp_slice_<param>.csv — 1-D posterior slice through θ*, EI computed here.
    models = getattr(opt_result, "models", None)
    if not models:
        log_message("  ⚠ GP slice export skipped: res.models is empty "
                    "(run stopped before a surrogate was fitted).")
        return
    model = models[-1]
    space = opt_result.space
    theta_star = list(opt_result.x)
    f_star = float(np.min(opt_result.func_vals))

    for j, name in enumerate(param_names):
        try:
            dim = param_ranges[j]
            if isinstance(dim, tuple):
                lo, hi = dim
                grid = np.linspace(lo, hi, 200)
            else:
                # Categorical ("this OR that") dimension — slice over its
                # exact two choices rather than a continuous grid.
                grid = np.array(list(dim.categories), dtype=float)
            points = []
            for g in grid:
                pt = list(theta_star)
                pt[j] = float(g)
                points.append(pt)
            # CRITICAL: transform raw points into skopt's internal space.
            X_t = space.transform(points)
            mu, sigma = model.predict(X_t, return_std=True)
            ei = _expected_improvement(mu, sigma, f_star)
            pd.DataFrame({
                "value": grid, "mu": mu, "sigma": sigma, "ei": ei,
            }).to_csv(os.path.join(gp_dir, f"gp_slice_{_slugify(name)}.csv"), index=False)
        except Exception as e:
            log_message(f"  ⚠ gp_slice for '{name}' failed: {e}")

    log_message(f"  ✓ GP diagnostics written: {gp_dir}")


# ====================================================================
#  Results saving  (Excel)
# ====================================================================
def _metric_row(metrics):
    return [_jsonable(metrics.get(k, np.nan)) for k in METRIC_KEYS]


def save_results(all_results, best, specs, param_ranges_df, resolved_config,
                 failures, results_dir, site_name):
    """Write the multi-target calibration workbook (Task 6).

    Sheets: Run Config, All Iterations, Best Iteration, Cross Evaluation,
    Data Comparison — <id> (one per target), Obs vs Iterations — <id> (one
    per target), and Failures. Diagnostic (weight 0) targets are included
    and marked.
    """
    if not all_results:
        log_message("No results to save.")

    os.makedirs(results_dir, exist_ok=True)
    safe_site = _slugify(site_name) or "site"
    output_file = os.path.join(results_dir, f"{safe_site}_calibration_results.xlsx")

    param_names = param_ranges_df["parameter_name"].tolist()
    best_iteration = best.get("iteration")
    best_fill = PatternFill(start_color="90EE90", end_color="90EE90", fill_type="solid")

    wb = Workbook()

    # ── Sheet: Run Config (first) ───────────────────────────────────
    wsc = wb.active
    wsc.title = "Run Config"
    wsc.append(["Setting", "Value"])
    for k, v in resolved_config.items():
        if k in ("targets", "_param_names"):
            continue
        wsc.append([k, json.dumps(_jsonable(v)) if isinstance(v, (list, dict)) else v])
    wsc.append([])
    wsc.append(["Target", "Weight", "Norm Weight", "sigma_obs", "Diagnostic"])
    for s in specs:
        wsc.append([s["id"], s["weight"], round(s.get("norm_weight", 0.0), 6),
                    _jsonable(s["sigma_obs"]), "yes" if s["weight"] <= 0 else ""])

    # ── Sheet: All Iterations ───────────────────────────────────────
    ws1 = wb.create_sheet("All Iterations")
    metric_block = []
    for s in specs:
        tag = "*diag" if s["weight"] <= 0 else ""
        metric_block += [f"{s['id']}_{k}{tag}" for k in METRIC_KEYS]
    ws1.append(["Iteration", *param_names, "f_composite", *metric_block])
    for result in all_results:
        row = [result["Iteration"], *list(result["Parameters"]), _jsonable(result["f"])]
        for s in specs:
            row += _metric_row(result["TargetMetrics"].get(s["id"], {}))
        ws1.append(row)
        if result["Iteration"] == best_iteration:
            for cell in ws1[ws1.max_row]:
                cell.fill = best_fill

    # ── Sheet: Best Iteration ───────────────────────────────────────
    ws2 = wb.create_sheet("Best Iteration")
    ws2.append(["Best Iter #", *param_names, "f_composite", *metric_block])
    if best.get("params") is not None:
        row = [best_iteration, *list(best["params"]), _jsonable(best["f"])]
        for s in specs:
            row += _metric_row((best.get("target_metrics") or {}).get(s["id"], {}))
        ws2.append(row)

    # ── Sheet: Cross Evaluation ─────────────────────────────────────
    # Targets as rows; the best-θ metrics of this run, with a baseline row for
    # comparison. This is the per-run slice of the manuscript's headline table.
    ws_cross = wb.create_sheet("Cross Evaluation")
    ws_cross.append(["Target", "weight", *METRIC_KEYS])
    baseline_res = next((r for r in all_results if r["Iteration"] == 0), None)
    best_tm = best.get("target_metrics") or {}
    for s in specs:
        ws_cross.append([f"{s['id']} (best)", s["weight"],
                         *_metric_row(best_tm.get(s["id"], {}))])
    if baseline_res:
        for s in specs:
            ws_cross.append([f"{s['id']} (baseline)", s["weight"],
                             *_metric_row(baseline_res["TargetMetrics"].get(s["id"], {}))])

    # ── Sheet(s): Data Comparison — <id> ────────────────────────────
    for s in specs:
        merged = (best.get("target_merged") or {}).get(s["id"])
        title = f"Data Comparison — {s['id']}"[:31]
        ws = wb.create_sheet(title)
        if merged is None or merged.empty:
            ws.append(["(no matched data at best θ)"])
            continue
        has_day = "Day" in merged.columns
        header = (["Year", "Day", "Observed", "Modeled"] if has_day
                  else ["Year", "Observed", "Modeled"])
        ws.append(header)
        for _, r in merged.iterrows():
            ws.append([r["Year"], r["Day"], r["Value_OBS"], r["Value_MOD"]] if has_day
                      else [r["Year"], r["Value_OBS"], r["Value_MOD"]])

        ChartClass = LineChart if has_day else BarChart
        chart = ChartClass()
        chart.title = f"{s['label']} — Best Calibration"
        chart.style, chart.width, chart.height = 2, 28, 14
        data_col_start = 3 if has_day else 2
        data = Reference(ws, min_col=data_col_start, max_col=data_col_start + 1,
                         min_row=1, max_row=len(merged) + 1)
        cats = Reference(ws, min_col=1, min_row=2, max_row=len(merged) + 1)
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        if len(chart.series) >= 2:
            chart.series[0].graphicalProperties.solidFill = "4DC4E3"
            chart.series[1].graphicalProperties.solidFill = "FF6F61"
        chart.legend = Legend()
        chart.legend.position = "b"
        ws.add_chart(chart, "F2")

    # ── Sheet(s): Obs vs Iterations — <id> ───────────────────────────
    # Full observed-vs-modeled series per target: Year[, Day], Observed, then
    # one column per iteration.
    for s in specs:
        title = f"Obs vs Iterations — {s['id']}"[:31]
        ws = wb.create_sheet(title)
        sample = next((r["TargetMerged"].get(s["id"]) for r in all_results
                       if not r["TargetMerged"].get(s["id"], pd.DataFrame()).empty), None)
        if sample is None:
            ws.append(["(no matched data)"])
            continue
        has_day = "Day" in sample.columns
        ws.append((["Year", "Day"] if has_day else ["Year"])
                  + ["Observed"] + [f"Iteration {r['Iteration']}" for r in all_results])
        all_keys, iter_data, obs_data = [], {}, {}
        for result in all_results:
            md = result["TargetMerged"].get(s["id"])
            if md is None or md.empty:
                continue
            it = result["Iteration"]
            iter_data[it] = {}
            for _, row in md.iterrows():
                key = (int(row["Year"]), int(row["Day"])) if has_day else (int(row["Year"]),)
                if key not in all_keys:
                    all_keys.append(key)
                iter_data[it][key] = row["Value_MOD"]
                obs_data.setdefault(key, row["Value_OBS"])
        all_keys.sort()
        for key in all_keys:
            ws.append(list(key) + [obs_data.get(key, "")]
                      + [iter_data.get(r["Iteration"], {}).get(key, "")
                         for r in all_results])

    # ── Sheet: Failures ─────────────────────────────────────────────
    wsf = wb.create_sheet("Failures")
    wsf.append(["iteration", "timestamp", "failure_class", "target_id", "message", *param_names])
    for fr in failures:
        pv = fr.get("params", [])
        wsf.append([fr.get("iteration"), fr.get("timestamp"), fr.get("failure_class"),
                    fr.get("target_id"), fr.get("message"),
                    *[pv[i] if i < len(pv) else "" for i in range(len(param_names))]])

    # ── Sheet: Tied Parameters  (v4 Task F) ─────────────────────────
    tied_rows = param_ranges_df[param_ranges_df["kind"] != "single"]
    if not tied_rows.empty:
        wst = wb.create_sheet("Tied Parameters")
        wst.append(["Parameter", "Kind", "Mode", "Crop_ID", "Field", "Line Numbers",
                    "Bounds / Choices", "Pre-existing Values"])
        for _, row in tied_rows.iterrows():
            bounds = ("; ".join(f"{v:g}" for v in row["choices"])
                      if row.get("mode") == "discrete" and row.get("choices")
                      else f"{row['min']:g} – {row['max']:g}")
            wst.append([
                row["parameter_name"], row["kind"], row.get("mode", "range"),
                row["crop_id"] if row["crop_id"] not in (None, "") else "",
                row["field"] or "",
                "; ".join(str(n) for n in row["line_numbers"]),
                bounds,
                "; ".join(f"{v:g}" for v in row["preexisting_values"]),
            ])

    # ── Save with collision avoidance ───────────────────────────────
    for attempt in range(10):
        try:
            wb.save(output_file)
            log_message(f"  ✓ Results saved: {output_file}")
            break
        except PermissionError:
            if attempt == 0:
                log_message(f"  ⚠ Cannot write to {os.path.basename(output_file)} — file may be open.")
            base, ext = os.path.splitext(output_file)
            base_clean = re.sub(r"_\d+$", "", base)
            output_file = f"{base_clean}_{attempt + 1}{ext}"
            if attempt == 9:
                log_message("  ✗ Could not save after 10 attempts.")


# ====================================================================
#  Calibration workflow
# ====================================================================
def _set_running_state(running: bool):
    """Toggle the Start/Stop button between its two states."""
    if running:
        start_stop_btn.update_button(
            text="Stop Calibration", style="danger", icon="■",
            command=stop_calibration,
        )
    else:
        start_stop_btn.update_button(
            text="Start Calibration", style="success", icon="▶",
            command=start_calibration,
        )


def start_calibration():
    """Gather the UI config, validate it, and launch the calibration thread."""
    global calibration_thread, stop_calibration_flag
    stop_calibration_flag = False

    if calibration_thread and calibration_thread.is_alive():
        log_message("⚠ A calibration is already running.")
        return

    cfg = collect_ui_config()
    if cfg is None:
        return  # collect_ui_config already logged the reason

    ok, msg = validate_config(cfg)
    if not ok:
        log_message(f"✗ {msg}")
        show_error(msg)
        return

    _set_progress(0)
    _set_running_state(True)

    calibration_thread = threading.Thread(
        target=run_calibration, args=(cfg,), daemon=True,
    )
    calibration_thread.start()


def validate_config(cfg) -> tuple[bool, str]:
    """Shared validation for both UI and headless runs. Returns (ok, message).

    v4: param_csv is no longer unconditionally required — a run may supply
    only crop_parameters (resolved straight from the config against the
    discovered .dnd blocks, no CSV needed), only param_csv (v3 behaviour,
    unchanged), or both.
    """
    for key, label in [("root_folder", "Root folder"), ("batch_file", "Batch file"),
                       ("dnd_file", ".dnd file")]:
        if not cfg.get(key):
            return False, f"{label} is required."
    for key, label in [("batch_file", "Batch"), ("dnd_file", ".dnd")]:
        if not os.path.exists(cfg[key]):
            return False, f"{label} not found: {cfg[key]}"
    if cfg.get("param_csv"):
        if not os.path.exists(cfg["param_csv"]):
            return False, f"Param CSV not found: {cfg['param_csv']}"
    elif not cfg.get("crop_parameters"):
        return False, "Provide a Parameter CSV or at least one crop parameter."
    if not os.path.exists(os.path.join(cfg["root_folder"], "DNDC95.exe")):
        return False, f"DNDC95.exe not found in: {cfg['root_folder']}"
    if not cfg.get("targets"):
        return False, "At least one target is required."
    for i, t in enumerate(cfg["targets"], start=1):
        if not t.get("file_key") or not t.get("param_key"):
            return False, f"Target #{i}: file and parameter must be selected."
        if not t.get("observed_csv"):
            return False, f"Target #{i}: observed CSV is required."
    try:
        if int(cfg.get("iterations", 0)) < 1:
            return False, "Iterations must be a positive integer."
    except Exception:
        return False, "Iterations must be a positive integer."
    if cfg.get("objective_metric") not in OBJECTIVE_METRICS:
        return False, f"Objective metric must be one of {OBJECTIVE_METRICS}."
    return True, ""


def run_calibration(cfg) -> bool:
    """Worker core shared by the GUI thread and headless mode (Task 5).

    Builds target specs, writes the provenance record, runs the optimiser,
    exports diagnostics, and writes every artefact. Returns True on success.
    Touches no Tk directly — progress/button updates go through headless-safe
    helpers — so the same function drives both the window and ``--config`` runs.
    """
    global stop_calibration_flag, last_results_dir
    stop_calibration_flag = False

    root_folder = cfg["root_folder"]
    site_name = cfg.get("site_name") or auto_detect_site_name(cfg["batch_file"])
    cfg["site_name"] = site_name
    dnd_file = cfg["dnd_file"]
    backup_path = dnd_file + ".backup"
    backed_up = False
    success = False

    paths = get_output_paths(root_folder, site_name)
    results_dir = paths["results_dir"]
    os.makedirs(results_dir, exist_ok=True)
    last_results_dir = results_dir
    _open_run_log(results_dir)

    log_message(
        f"\n{'═' * 50}\n  CALIBRATION START"
        f"\n  Site: {site_name}  |  Targets: {len(cfg['targets'])}"
        f"  |  Iterations: {cfg['iterations']}  |  Metric: {cfg['objective_metric']}"
        f"\n{'═' * 50}")

    try:
        # Back up inside the try so a failure here still runs the finally.
        try:
            shutil.copy(dnd_file, backup_path)
            backed_up = True
            log_message("  ✓ .dnd backed up")
        except Exception as e:
            raise RuntimeError(f"Could not back up .dnd file: {e}")

        lines = read_dnd_file(dnd_file)
        if not lines:
            raise RuntimeError(".dnd file empty or unreadable.")

        param_ranges_df, resolve_warnings, blocks_by_crop = build_resolved_parameters(
            cfg.get("param_csv"), cfg.get("crop_parameters"), lines,
            resource_path("dndc_crop_parameters.yaml"), resource_path("dndc_crop_ids.yaml"))
        for w in resolve_warnings:
            log_message(f"  ⚠ {w}")
        param_names = param_ranges_df["parameter_name"].tolist()

        # Confirm exactly which .dnd line(s) each parameter will edit (1-based),
        # flagging lines whose text doesn't contain the parameter's field name.
        log_message("  Parameter → target line(s) (1-based):")
        mismatches, preview_lines = check_parameter_line_mismatches(param_ranges_df, lines)
        for pl in preview_lines:
            log_message(pl)
        if mismatches:
            log_message(f"  ⚠ {mismatches} parameter/line mismatch(es) — check line "
                        f"numbers (1-based) before trusting results.")

        crop_id_map = load_crop_id_map(resource_path("dndc_crop_ids.yaml"))
        log_tied_parameter_provenance(param_ranges_df, blocks_by_crop, crop_id_map)

        # ── Build target specs (σ_obs computed once, guards enforced) ──
        specs, spec_errors = build_target_specs(cfg["targets"], cfg["objective_metric"])
        if spec_errors:
            for msg in spec_errors:
                log_message(f"  ✗ {msg}")
            raise RuntimeError(f"{len(spec_errors)} target configuration error(s); "
                               f"see log. Aborting before any DNDC run.")

        norm_w = ", ".join(f"{s['id']}={s['norm_weight']:.3f}"
                           + (" (diag)" if s['weight'] <= 0 else "") for s in specs)
        log_message(f"  Normalised weights: {norm_w}")

        # ── Provenance record (always written) ─────────────────────────
        resolved_config = build_resolved_config(cfg, specs, param_ranges_df)
        resolved_config["_param_names"] = param_names
        write_run_config(results_dir, resolved_config)

        param_ranges = [build_optimizer_dimension(row) for _, row in param_ranges_df.iterrows()]
        failures: list[dict] = []

        all_results, best, opt_result = bayesian_optimization(
            param_ranges, param_ranges_df, lines, specs, paths,
            cfg["batch_file"], dnd_file, root_folder,
            int(cfg["iterations"]), cfg["objective_metric"],
            cfg.get("n_initial_points"), cfg.get("acq_func", "EI"),
            cfg.get("initial_point_generator", "sobol"),
            cfg.get("random_state", 42),
            cfg.get("save_dnd_backups", False), cfg.get("save_iter_results", True),
            failures,
        )

        # ── Persist everything (Tasks 2, 3, 6) ─────────────────────────
        save_results(all_results, best, specs, param_ranges_df, resolved_config,
                     failures, results_dir, site_name)
        export_gp_diagnostics(results_dir, opt_result, param_ranges_df, param_ranges)
        write_failures(results_dir, failures, param_names)
        write_run_summary(results_dir, resolved_config, specs, best, all_results, failures)

        fc = _failure_counts(failures)
        if fc:
            log_message("  Failure summary: "
                        + ", ".join(f"{k}={v}" for k, v in fc.items()))
        else:
            log_message("  Failure summary: none")

        if best.get("params") is not None:
            log_message(f"\n  ✓ Best: Iteration #{best['iteration']}  "
                        f"f_composite={best['f']:.6f}")
            success = True
        else:
            log_message("⚠ No valid results found (every evaluation was penalised).")

    except Exception as e:
        log_message(f"✗ Calibration error: {e}")
        show_error(str(e))

    finally:
        if backed_up:
            try:
                shutil.copy(backup_path, dnd_file)
                log_message("  ✓ .dnd restored from backup")
            except Exception as e:
                log_message(f"✗ Could not restore .dnd from backup: {e}")
            try:
                os.remove(backup_path)
            except Exception:
                pass
        _ui_call(_set_running_state, False)
        global _run_log_file
        if _run_log_file is not None:
            try:
                _run_log_file.close()
            except Exception:
                pass
            _run_log_file = None

    return success


def stop_calibration():
    """Request a graceful stop after the current iteration."""
    global stop_calibration_flag
    if calibration_thread and calibration_thread.is_alive():
        def _confirm():
            global stop_calibration_flag
            if messagebox.askyesno(
                "Stop", "Stop calibration? Results saved up to current iteration.",
            ):
                stop_calibration_flag = True
                log_message("  ⏹ Stopping after current iteration...")
        root.after(0, _confirm)
    else:
        log_message("No active calibration.")


# ====================================================================
#  UI event handlers
# ====================================================================
# ====================================================================
#  Targets table  (Task 7)
# ====================================================================
class TargetRow(tk.Frame):
    """One calibration target: File → Parameter → Depth/Crop, observed CSV,
    conversion factor, weight, and a remove button. A weight of exactly 0
    renders as a `diagnostic` tag (the target is scored but never drives the
    objective)."""

    def __init__(self, parent, panel, **kw):
        super().__init__(parent, bg=COLORS["bg_secondary"], **kw)
        self._panel = panel
        self._stage3_visible = False

        self.file_combo = SearchableCombobox(self, width=18, font=F("body"))
        self.file_combo.set_items(get_file_list())
        self.file_combo.pack(side=tk.LEFT, padx=(0, S(6)))
        self.file_combo.bind("<<ComboboxSelected>>", self._on_file)

        self.param_combo = SearchableCombobox(self, width=22, font=F("body"))
        self.param_combo.pack(side=tk.LEFT, padx=(0, S(6)))
        self.param_combo.bind("<<ComboboxSelected>>", self._on_param)

        self.stage3_combo = ModernCombobox(self, width=9, state="readonly", font=F("body"))
        # packed/unpacked dynamically between param_combo and observed entry

        self.observed_entry = ModernEntry(self, width=22, placeholder="observed.csv")
        self.observed_entry.pack(side=tk.LEFT, padx=(0, S(4)))
        ob = ModernButton(self, "…", lambda: browse_file(self.observed_entry, "*.csv",
                          "Select Observed CSV"), style="ghost", width=34, height=30)
        ob.pack(side=tk.LEFT, padx=(0, S(6)))
        _register(ob)

        self.conv_entry = ModernEntry(self, width=5, placeholder="1.0")
        self.conv_entry.pack(side=tk.LEFT, padx=(0, S(6)))

        self.weight_entry = ModernEntry(self, width=4)
        self.weight_entry.insert(0, "1.0")
        self.weight_entry.pack(side=tk.LEFT, padx=(0, S(4)))
        self.weight_entry.entry.bind("<KeyRelease>", lambda _: self._panel.refresh_weights())

        self.weight_info = _labeled(self, "100%", "body_sm",
                                    bg=COLORS["bg_secondary"], fg=COLORS["accent"])
        self.weight_info.pack(side=tk.LEFT, padx=(0, S(6)))

        rm = ModernButton(self, "✕", lambda: self._panel.remove_row(self),
                          style="danger", width=34, height=30)
        rm.pack(side=tk.RIGHT)
        _register(rm)

    # ── stage-3 selector show/hide ──────────────────────────────────
    def _on_file(self, event=None):
        fk = self.file_combo.get_selected_key()
        if not fk:
            self.param_combo.clear()
            self._hide_stage3()
            return
        self.param_combo.set_items(get_parameter_list(fk))
        self.param_combo.configure(state="normal")
        self._hide_stage3()

    def _on_param(self, event=None):
        fk = self.file_combo.get_selected_key()
        pk = self.param_combo.get_selected_key()
        if not fk or not pk:
            self._hide_stage3()
            return
        s3_type, s3_opts = get_stage3_options(fk, pk)
        if s3_type:
            self.stage3_combo["values"] = s3_opts
            if s3_opts:
                self.stage3_combo.current(0)
            self.stage3_combo.pack(side=tk.LEFT, padx=(0, S(6)),
                                   after=self.param_combo)
            self._stage3_visible = True
        else:
            self._hide_stage3()

    def _hide_stage3(self):
        self.stage3_combo.pack_forget()
        self._stage3_visible = False

    # ── data in / out ───────────────────────────────────────────────
    def get(self) -> dict:
        try:
            weight = float(self.weight_entry.get())
        except Exception:
            weight = 0.0
        conv_txt = self.conv_entry.get().strip()
        try:
            conv = float(conv_txt) if conv_txt else None
        except Exception:
            conv = None
        return {
            "file_key": self.file_combo.get_selected_key(),
            "param_key": self.param_combo.get_selected_key(),
            "stage3": self.stage3_combo.get() if self._stage3_visible else None,
            "observed_csv": self.observed_entry.get().strip(),
            "conversion_factor": conv,
            "weight": weight,
        }

    def set(self, t: dict):
        self.file_combo.set_by_key(t.get("file_key", ""))
        self._on_file()
        self.param_combo.set_by_key(t.get("param_key", ""))
        self._on_param()
        if t.get("stage3"):
            self.stage3_combo.set(t["stage3"])
        self.observed_entry.delete(0, tk.END)
        self.observed_entry.insert(0, t.get("observed_csv", "") or "")
        self.conv_entry.delete(0, tk.END)
        cf = t.get("conversion_factor")
        if cf not in (None, "", 1.0):
            self.conv_entry.insert(0, str(cf))
        self.weight_entry.delete(0, tk.END)
        self.weight_entry.insert(0, str(t.get("weight", 1.0)))

    def set_weight_info(self, text: str, color: str):
        self.weight_info.config(text=text, fg=color)


class TargetsPanel:
    """Container managing the ordered list of TargetRow widgets."""

    def __init__(self, parent):
        self.parent = parent
        self.rows: list[TargetRow] = []

    def add_row(self, target: dict | None = None):
        row = TargetRow(self.parent, self)
        row.pack(fill=tk.X, pady=S(3))
        self.rows.append(row)
        if target:
            row.set(target)
        self.refresh_weights()
        return row

    def remove_row(self, row: TargetRow):
        if len(self.rows) <= 1:
            log_message("  ⚠ At least one target row is required.")
            return
        self.rows.remove(row)
        row.destroy()
        self.refresh_weights()

    def refresh_weights(self):
        """Live-update each row's normalised-weight label (Task 7)."""
        weights = []
        for r in self.rows:
            try:
                weights.append(float(r.weight_entry.get()))
            except Exception:
                weights.append(0.0)
        total = sum(w for w in weights if w > 0)
        for r, w in zip(self.rows, weights):
            if w <= 0:
                r.set_weight_info("diagnostic", COLORS["text_tertiary"])
            elif total > 0:
                r.set_weight_info(f"{w / total * 100:.1f}%", COLORS["accent"])
            else:
                r.set_weight_info("—", COLORS["text_tertiary"])

    def get_targets(self) -> list[dict]:
        return [r.get() for r in self.rows]

    def set_targets(self, targets: list[dict]):
        for r in list(self.rows):
            r.destroy()
        self.rows = []
        for t in (targets or [{}]):
            self.add_row(t)
        if not self.rows:
            self.add_row()


def collect_ui_config() -> dict:
    """Read every widget into a normalised run config (Task 5/7)."""
    ninit = adv_ninit_entry.get().strip()
    return normalize_config({
        "root_folder": root_folder_entry.get().strip(),
        "site_name": site_name_entry.get().strip(),
        "batch_file": batch_file_entry.get().strip(),
        "dnd_file": dnd_file_entry.get().strip(),
        "param_csv": param_csv_entry.get().strip(),
        "objective_metric": objective_combo.get().strip() or "RMSE",
        "iterations": iterations_entry.get().strip() or "30",
        "n_initial_points": ninit or None,
        "acq_func": adv_acq_combo.get().strip() or "EI",
        "initial_point_generator": adv_ipg_combo.get().strip() or "sobol",
        "random_state": adv_seed_entry.get().strip() or "42",
        "save_dnd_backups": save_dnd_toggle.get(),
        "save_iter_results": save_checkpoint_toggle.get(),
        "targets": targets_panel.get_targets(),
        "crop_parameters": [p for grp in crop_group_panels for p in grp.get_selected()],
    })


def apply_config_to_ui(cfg: dict):
    """Populate all widgets from a loaded config (Load Config)."""
    def _set(entry, val):
        entry.delete(0, tk.END)
        if val not in (None, ""):
            entry.insert(0, str(val))
    _set(root_folder_entry, cfg.get("root_folder"))
    _set(site_name_entry, cfg.get("site_name"))
    _set(batch_file_entry, cfg.get("batch_file"))
    _set(dnd_file_entry, cfg.get("dnd_file"))
    _set(param_csv_entry, cfg.get("param_csv"))
    _set(iterations_entry, cfg.get("iterations"))
    _set(adv_ninit_entry, cfg.get("n_initial_points"))
    _set(adv_seed_entry, cfg.get("random_state"))
    objective_combo.set(cfg.get("objective_metric", "RMSE"))
    adv_acq_combo.set(cfg.get("acq_func", "EI"))
    adv_ipg_combo.set(cfg.get("initial_point_generator", "sobol"))
    save_dnd_toggle.set(cfg.get("save_dnd_backups", False))
    save_checkpoint_toggle.set(cfg.get("save_iter_results", True))
    targets_panel.set_targets(cfg.get("targets", []))

    # Rebuild the crop-parameter panel against the (possibly new) .dnd, then
    # re-apply the saved selections onto the freshly discovered rows.
    refresh_crop_params_panel()
    for cp in cfg.get("crop_parameters", []):
        for grp in crop_group_panels:
            for r in grp.rows:
                if r.crop_id == cp.get("crop_id") and r.field_name == cp.get("field"):
                    r.set_selected(cp)


def ui_save_config():
    path = filedialog.asksaveasfilename(
        defaultextension=".json", filetypes=[("JSON", "*.json")],
        title="Save Run Config")
    if not path:
        return
    try:
        save_config_to_file(path, collect_ui_config())
        log_message(f"  ✓ Config saved: {path}")
    except Exception as e:
        log_message(f"✗ Save config error: {e}")


def ui_load_config():
    path = filedialog.askopenfilename(
        filetypes=[("JSON", "*.json")], title="Load Run Config")
    if not path:
        return
    try:
        apply_config_to_ui(load_config_from_file(path))
        log_message(f"  ✓ Config loaded: {path}")
    except Exception as e:
        log_message(f"✗ Load config error: {e}")


def browse_file(entry_widget, file_type, title):
    f = filedialog.askopenfilename(
        filetypes=[(f"{file_type[1:].upper()} files", file_type)], title=title,
    )
    if f:
        entry_widget.delete(0, tk.END)
        entry_widget.insert(0, f)


def browse_directory(entry_widget, title):
    d = filedialog.askdirectory(title=title)
    if d:
        entry_widget.delete(0, tk.END)
        entry_widget.insert(0, d)


def download_observed_template():
    try:
        save_dir = filedialog.askdirectory(title="Save Template To")
        if not save_dir:
            return
        # Use the timestamp of the first configured target's file, if any.
        ts = "daily"
        try:
            fk = targets_panel.rows[0].file_combo.get_selected_key()
            ts = OUTPUT_MAP.get(fk, {}).get("timestamp", "daily")
        except Exception:
            pass
        if ts == "annual":
            text = "Description: Observed annual data\nUnits: see variable\nYear,Value\n1,5000\n2,5200\n"
        else:
            text = "Description: Observed daily data\nUnits: see variable\nYear,Day,Value\n1,1,5.0\n1,2,5.2\n"
        with open(os.path.join(save_dir, "observed_template.csv"), "w") as f:
            f.write(text)
        log_message("  ✓ Template saved")
    except Exception as e:
        log_message(f"✗ Template error: {e}")


def download_param_template():
    try:
        save_dir = filedialog.askdirectory(title="Save Template To")
        if not save_dir:
            return
        with open(os.path.join(save_dir, "parameter_template.csv"), "w") as f:
            f.write(
                "# line_number is 1-based — the same number your text editor, "
                "grep -n or Excel shows for the target line in the .dnd file.\n"
                "# parameter_name should match the label on that line; the tool "
                "logs each target line at start and warns on any mismatch.\n"
                "# Lines starting with # are ignored.\n"
                "parameter_name,min,max,line_number\n"
                "______Optimum_temperature,20,30,122\n"
                "______Water_requirement,100,200,123\n"
            )
        log_message("  ✓ Param template saved")
    except Exception as e:
        log_message(f"✗ Template error: {e}")


def refresh_crop_params_panel():
    """Re-run crop-block discovery against the current .dnd path and rebuild
    the Crop Parameters card (v4 Task E). Non-fatal on any failure — the
    Parameter CSV path always remains available regardless of what happens
    here.
    """
    global crop_group_panels
    crop_params_container.clear()
    crop_group_panels = []

    dnd_path = dnd_file_entry.get().strip()
    if not dnd_path or not os.path.exists(dnd_path):
        crop_params_status.config(text="No .dnd loaded yet.")
        return
    lines = read_dnd_file(dnd_path)
    if not lines:
        crop_params_status.config(text="Could not read .dnd file.")
        return
    blocks = discover_crop_blocks(lines)
    if not blocks:
        crop_params_status.config(text="No crop blocks found in this .dnd — "
                                       "use the Parameter CSV instead.")
        return
    grouped = group_crop_blocks(blocks)

    crop_yaml = {}
    try:
        crop_yaml = load_crop_parameter_yaml(resource_path("dndc_crop_parameters.yaml"))
    except Exception as e:
        log_message(f"⚠ Crop parameter adapter unavailable: {e}")
    crop_id_map = load_crop_id_map(resource_path("dndc_crop_ids.yaml"))

    for cid, blks in grouped.items():
        grp = CropGroupPanel(crop_params_container.body, cid,
                             crop_label(cid, crop_id_map), blks, crop_yaml)
        grp.pack(fill=tk.X, pady=(0, S(2)))
        crop_group_panels.append(grp)
    crop_params_status.config(
        text=f"{len(grouped)} crop(s), {len(blocks)} block(s) discovered.")


def open_results_directory():
    """Open the results folder for the most recently run/started calibration.

    Falls back to root/site_name from the UI fields (covers the case where a
    site name was auto-detected from the batch file and never typed into the
    entry), then to the root folder itself if nothing better is known yet.
    """
    try:
        if last_results_dir and os.path.exists(last_results_dir):
            os.startfile(last_results_dir)
            return
        rf = root_folder_entry.get().strip()
        sn = site_name_entry.get().strip()
        if rf and sn:
            d = os.path.join(rf, "calibration_results", sn)
            if os.path.exists(d):
                os.startfile(d)
                return
        if rf:
            os.startfile(rf)
    except Exception as e:
        log_message(f"✗ Could not open results: {e}")


def exit_application():
    global calibration_thread, stop_calibration_flag
    if calibration_thread and calibration_thread.is_alive():
        if not messagebox.askyesno("Exit", "Calibration running. Exit anyway?"):
            return
        stop_calibration_flag = True
        calibration_thread.join(timeout=10)
    root.destroy()


# ====================================================================
#  Single-instance lock
# ====================================================================
def is_already_running() -> bool:
    """
    Acquire a process-wide lock so only one instance runs at a time.

    The file handle is stored in a module global for the process lifetime —
    otherwise it is garbage-collected the moment this function returns and the
    lock is released immediately (the original bug). If the preferred location
    is unwritable (e.g. ROOT_FOLDER does not exist), fall back to the temp
    directory rather than falsely reporting a running instance and refusing to
    start.
    """
    global _lock_file_handle
    candidates = [
        os.path.join(ROOT_FOLDER, "dnccalibration.lock"),
        os.path.join(tempfile.gettempdir(), "dnccalibration.lock"),
    ]
    for lock_path in candidates:
        try:
            handle = open(lock_path, "w")
        except Exception:
            continue  # location unwritable — try the next one
        try:
            portalocker.lock(handle, portalocker.LOCK_EX | portalocker.LOCK_NB)
        except Exception:
            handle.close()
            return True  # genuinely held by another instance
        _lock_file_handle = handle  # keep alive for the process lifetime
        return False
    # Could not open a lock file anywhere; allow startup rather than block it.
    return False


# ====================================================================
#  Build the UI
# ====================================================================
def create_ui():
    global root, log_display
    global batch_file_entry, dnd_file_entry, param_csv_entry
    global iterations_entry, progress_bar, progress_label
    global root_folder_entry, site_name_entry
    global save_dnd_toggle, save_checkpoint_toggle, start_stop_btn
    global targets_panel, objective_combo
    global adv_ninit_entry, adv_acq_combo, adv_ipg_combo, adv_seed_entry
    global crop_params_container, crop_params_status

    # ── Root window ─────────────────────────────────────────────────
    root = tk.Tk()
    root.title("DNDC Calibration Studio")
    root.geometry(f"{S(1180)}x{S(920)}")
    root.minsize(S(860), S(640))
    root.resizable(True, True)
    root.config(bg=COLORS["bg_primary"])

    root.bind("<Control-plus>",  lambda _: zoom_in())
    root.bind("<Control-equal>", lambda _: zoom_in())
    root.bind("<Control-minus>", lambda _: zoom_out())
    root.bind("<Control-0>",     lambda _: reset_zoom())
    root.bind("<F1>",            lambda _: start_calibration())
    root.bind("<Escape>",        lambda _: exit_application())
    root.bind("<Control-t>",     lambda _: toggle_theme())

    sty = ttk.Style()
    sty.theme_use("clam")
    _apply_ttk_styles()

    main = tk.Frame(root, bg=COLORS["bg_primary"])
    main.pack(fill=tk.BOTH, expand=True)
    pad = S(24)

    # ── Bottom bar ──────────────────────────────────────────────────
    # Packed FIRST, anchored to side=BOTTOM, before any of the cards below
    # claim space. Tk's pack allocates cavity space strictly in packing
    # order regardless of a slave's side, so packing this last (as it
    # visually reads) let a tall stack of cards above starve it down to a
    # 1px sliver on dense layouts (confirmed: on a 4K/150%-scaled display
    # with the Crop Parameters card added, start_stop_btn measured
    # width=1 height=1 — present but invisible). Reserving this bar's
    # space out of the FULL window height up front, before the header and
    # every card, guarantees Start/Results/Exit are always visible; any
    # card that doesn't fit in what's left (usually the Output Log, since
    # it's the one with expand=True) shrinks instead.
    bottom = tk.Frame(main, bg=COLORS["bg_primary"])
    bottom.pack(side=tk.BOTTOM, fill=tk.X, padx=pad, pady=(S(2), S(14)))
    prow = tk.Frame(bottom, bg=COLORS["bg_primary"])
    prow.pack(fill=tk.X, pady=(0, S(8)))
    progress_label = _labeled(prow, "0%", "heading_sm", bg=COLORS["bg_primary"],
                              fg=COLORS["accent"])
    progress_label.pack(side=tk.RIGHT, padx=(S(10), 0))
    progress_bar = ModernProgressBar(prow, height=6)
    progress_bar.pack(side=tk.LEFT, fill=tk.X, expand=True)
    _register(progress_bar)

    brow = tk.Frame(bottom, bg=COLORS["bg_primary"])
    brow.pack(fill=tk.X)
    start_stop_btn = ModernButton(brow, "Start Calibration", start_calibration,
                                  style="success", width=220, height=40, icon="▶")
    start_stop_btn.pack(side=tk.LEFT, padx=(0, S(10)))
    _register(start_stop_btn)
    results_btn = ModernButton(brow, "Results", open_results_directory,
                               style="secondary", width=110, height=40, icon="📂")
    results_btn.pack(side=tk.LEFT, padx=(0, S(10)))
    _register(results_btn)
    exit_btn = ModernButton(brow, "Exit", exit_application, style="danger",
                            width=80, height=40)
    exit_btn.pack(side=tk.RIGHT)
    _register(exit_btn)

    # ── Header bar ──────────────────────────────────────────────────
    hbar = tk.Frame(main, bg=COLORS["bg_primary"])
    hbar.pack(fill=tk.X, padx=pad, pady=(S(16), S(6)))
    _labeled(hbar, "DNDC", "heading_xl",
             bg=COLORS["bg_primary"], fg=COLORS["accent"]).pack(side=tk.LEFT)
    _labeled(hbar, "  Calibration Studio", "heading_xl",
             bg=COLORS["bg_primary"], fg=COLORS["text_primary"]).pack(side=tk.LEFT)

    right_bar = tk.Frame(hbar, bg=COLORS["bg_primary"])
    right_bar.pack(side=tk.RIGHT)
    theme_btn = ModernButton(right_bar, "◐ Theme", toggle_theme,
                             style="ghost", width=90, height=30)
    theme_btn.pack(side=tk.RIGHT, padx=(S(8), 0))
    _register(theme_btn)
    load_btn = ModernButton(right_bar, "Load Config", ui_load_config,
                            style="secondary", width=110, height=30)
    load_btn.pack(side=tk.RIGHT, padx=(S(8), 0))
    _register(load_btn)
    save_btn = ModernButton(right_bar, "Save Config", ui_save_config,
                            style="secondary", width=110, height=30)
    save_btn.pack(side=tk.RIGHT, padx=(S(8), 0))
    _register(save_btn)

    tk.Frame(main, bg=COLORS["border"], height=1).pack(
        fill=tk.X, padx=pad, pady=(S(4), S(8)))

    # ── Card 1: Project Configuration ───────────────────────────────
    c1 = ModernCard(main, title="Project Configuration", icon="⚙")
    c1.pack(fill=tk.X, padx=pad, pady=(0, S(8)))
    g1 = tk.Frame(c1, bg=COLORS["bg_secondary"])
    g1.pack(fill=tk.X, padx=S(20), pady=(S(2), S(12)))
    g1.columnconfigure(0, minsize=S(110))

    def _path_row(grid, r, label, default="", browse_dir=False, ftype="*.txt",
                  title="Select", template=None, placeholder="", on_change=None):
        _labeled(grid, label, "label", bg=COLORS["bg_secondary"],
                 fg=COLORS["text_secondary"]).grid(
            row=r, column=0, sticky="e", padx=(0, S(10)), pady=S(3))
        e = ModernEntry(grid, width=58, placeholder=placeholder)
        e.grid(row=r, column=1, sticky="w", pady=S(3), padx=(0, S(8)))
        if default:
            e.insert(0, default)

        def _browse_and_notify():
            before = e.get()
            if browse_dir:
                browse_directory(e, title)
            else:
                browse_file(e, ftype, title)
            if on_change and e.get() != before:
                on_change()

        b = ModernButton(grid, "Browse", _browse_and_notify, style="ghost", width=88, height=30)
        b.grid(row=r, column=2, pady=S(3), padx=(0, S(4)))
        _register(b)
        if template:
            tb = ModernButton(grid, "↓ Template", template, style="outline",
                              width=104, height=30)
            tb.grid(row=r, column=3, pady=S(3))
            _register(tb)
        return e

    root_folder_entry = _path_row(g1, 0, "Root Folder", default=ROOT_FOLDER,
                                  browse_dir=True, title="Select DNDC Root Folder")
    _labeled(g1, "Site Name", "label", bg=COLORS["bg_secondary"],
             fg=COLORS["text_secondary"]).grid(row=1, column=0, sticky="e",
             padx=(0, S(10)), pady=S(3))
    site_row = tk.Frame(g1, bg=COLORS["bg_secondary"])
    site_row.grid(row=1, column=1, columnspan=3, sticky="w", pady=S(3))
    site_name_entry = ModernEntry(site_row, width=25, placeholder="e.g. F14-2024WEST")
    site_name_entry.pack(side=tk.LEFT)
    _labeled(site_row, "auto-detected from batch file if blank", "body_sm",
             bg=COLORS["bg_secondary"], fg=COLORS["text_tertiary"]).pack(
        side=tk.LEFT, padx=(S(16), 0))
    batch_file_entry = _path_row(g1, 2, "Batch File", ftype="*.txt",
                                 title="Select Batch File")
    dnd_file_entry = _path_row(g1, 3, ".dnd File", ftype="*.dnd",
                               title="Select .dnd File",
                               on_change=lambda: refresh_crop_params_panel())
    param_csv_entry = _path_row(g1, 4, "Parameter CSV", ftype="*.csv",
                                title="Select Parameter CSV",
                                template=download_param_template)

    # ── Card 1b: Crop Parameters  (v4 Task E) ────────────────────────
    ccp = ModernCard(main, title="Crop Parameters", icon="🌾")
    ccp.pack(fill=tk.X, padx=pad, pady=(0, S(8)))
    ccp_inner = tk.Frame(ccp, bg=COLORS["bg_secondary"])
    ccp_inner.pack(fill=tk.X, padx=S(20), pady=(S(2), S(12)))
    ccp_bar = tk.Frame(ccp_inner, bg=COLORS["bg_secondary"])
    ccp_bar.pack(fill=tk.X, pady=(0, S(6)))
    crop_params_status = _labeled(ccp_bar, "No .dnd loaded yet.", "body_sm",
                                  bg=COLORS["bg_secondary"], fg=COLORS["text_tertiary"])
    crop_params_status.pack(side=tk.LEFT)
    refresh_crop_btn = ModernButton(ccp_bar, "⟳ Refresh", refresh_crop_params_panel,
                                    style="outline", width=100, height=28)
    refresh_crop_btn.pack(side=tk.RIGHT)
    _register(refresh_crop_btn)
    crop_params_container = ScrollableFrame(ccp_inner, height=220)
    crop_params_container.pack(fill=tk.X)
    _register(crop_params_container)

    # ── Card 2: Targets ─────────────────────────────────────────────
    c2 = ModernCard(main, title="Targets", icon="◎")
    c2.pack(fill=tk.X, padx=pad, pady=(0, S(8)))
    tcont = tk.Frame(c2, bg=COLORS["bg_secondary"])
    tcont.pack(fill=tk.X, padx=S(20), pady=(S(2), S(6)))

    hdr = tk.Frame(tcont, bg=COLORS["bg_secondary"])
    hdr.pack(fill=tk.X, pady=(0, S(2)))
    for txt in ["File", "Parameter", "Observed CSV  /  Depth·Crop", "Conv", "Weight"]:
        _labeled(hdr, txt, "body_sm", bg=COLORS["bg_secondary"],
                 fg=COLORS["text_tertiary"]).pack(side=tk.LEFT, padx=(0, S(24)))

    rows_frame = tk.Frame(tcont, bg=COLORS["bg_secondary"])
    rows_frame.pack(fill=tk.X)
    targets_panel = TargetsPanel(rows_frame)
    targets_panel.add_row()

    tbar = tk.Frame(c2, bg=COLORS["bg_secondary"])
    tbar.pack(fill=tk.X, padx=S(20), pady=(0, S(12)))
    add_btn = ModernButton(tbar, "+ Add Target", lambda: targets_panel.add_row(),
                           style="secondary", width=130, height=32)
    add_btn.pack(side=tk.LEFT)
    _register(add_btn)
    obs_tmpl_btn = ModernButton(tbar, "↓ Observed Template", download_observed_template,
                                style="outline", width=170, height=32)
    obs_tmpl_btn.pack(side=tk.LEFT, padx=(S(10), 0))
    _register(obs_tmpl_btn)
    _labeled(tbar, "weight 0 = diagnostic (scored, not optimised)", "body_sm",
             bg=COLORS["bg_secondary"], fg=COLORS["text_tertiary"]).pack(
        side=tk.LEFT, padx=(S(16), 0))

    # ── Card 3: Optimiser Settings ──────────────────────────────────
    c3 = ModernCard(main, title="Optimiser Settings", icon="⚡")
    c3.pack(fill=tk.X, padx=pad, pady=(0, S(8)))
    o = tk.Frame(c3, bg=COLORS["bg_secondary"])
    o.pack(fill=tk.X, padx=S(20), pady=(S(2), S(6)))

    _labeled(o, "Objective", "label", bg=COLORS["bg_secondary"],
             fg=COLORS["text_secondary"]).pack(side=tk.LEFT, padx=(0, S(4)))
    objective_combo = ModernCombobox(o, width=8, state="readonly", font=F("body"),
                                     values=OBJECTIVE_METRICS)
    objective_combo.set("RMSE")
    objective_combo.pack(side=tk.LEFT, padx=(0, S(16)))

    _labeled(o, "Iterations", "label", bg=COLORS["bg_secondary"],
             fg=COLORS["text_secondary"]).pack(side=tk.LEFT, padx=(0, S(4)))
    iterations_entry = ModernEntry(o, width=6)
    iterations_entry.insert(0, "30")
    iterations_entry.pack(side=tk.LEFT, padx=(0, S(16)))

    save_dnd_var = tk.BooleanVar(value=False)
    save_cp_var  = tk.BooleanVar(value=True)
    save_dnd_toggle = ModernToggle(o, text="Save .dnd backups", variable=save_dnd_var)
    save_dnd_toggle.frame.pack(side=tk.LEFT, padx=(0, S(16)))
    _register(save_dnd_toggle)
    save_checkpoint_toggle = ModernToggle(o, text="Save iteration output files",
                                          variable=save_cp_var)
    save_checkpoint_toggle.frame.pack(side=tk.LEFT, padx=(0, S(16)))
    _register(save_checkpoint_toggle)

    # Advanced (collapsible) — keeps the window height sane by default.
    adv_frame = tk.Frame(c3, bg=COLORS["bg_secondary"])
    adv_state = {"open": False}

    def _toggle_adv():
        if adv_state["open"]:
            adv_frame.pack_forget()
            adv_btn.update_button(text="▸ Advanced")
        else:
            adv_frame.pack(fill=tk.X, padx=S(20), pady=(0, S(12)))
            adv_btn.update_button(text="▾ Advanced")
        adv_state["open"] = not adv_state["open"]

    adv_btn = ModernButton(o, "▸ Advanced", _toggle_adv, style="ghost",
                           width=110, height=30)
    adv_btn.pack(side=tk.LEFT)
    _register(adv_btn)

    _labeled(adv_frame, "n_initial_points", "body_sm", bg=COLORS["bg_secondary"],
             fg=COLORS["text_secondary"]).pack(side=tk.LEFT, padx=(0, S(4)))
    adv_ninit_entry = ModernEntry(adv_frame, width=6, placeholder="auto")
    adv_ninit_entry.pack(side=tk.LEFT, padx=(0, S(14)))
    _labeled(adv_frame, "acq_func", "body_sm", bg=COLORS["bg_secondary"],
             fg=COLORS["text_secondary"]).pack(side=tk.LEFT, padx=(0, S(4)))
    adv_acq_combo = ModernCombobox(adv_frame, width=9, state="readonly", font=F("body"),
                                   values=["EI", "PI", "LCB", "gp_hedge"])
    adv_acq_combo.set("EI")
    adv_acq_combo.pack(side=tk.LEFT, padx=(0, S(14)))
    _labeled(adv_frame, "init_point_generator", "body_sm", bg=COLORS["bg_secondary"],
             fg=COLORS["text_secondary"]).pack(side=tk.LEFT, padx=(0, S(4)))
    adv_ipg_combo = ModernCombobox(adv_frame, width=10, state="readonly", font=F("body"),
                                   values=["sobol", "halton", "hammersly", "lhs", "random", "grid"])
    adv_ipg_combo.set("sobol")
    adv_ipg_combo.pack(side=tk.LEFT, padx=(0, S(14)))
    _labeled(adv_frame, "random_state", "body_sm", bg=COLORS["bg_secondary"],
             fg=COLORS["text_secondary"]).pack(side=tk.LEFT, padx=(0, S(4)))
    adv_seed_entry = ModernEntry(adv_frame, width=6)
    adv_seed_entry.insert(0, "42")
    adv_seed_entry.pack(side=tk.LEFT)

    # ── Card 4: Output Log ──────────────────────────────────────────
    c4 = ModernCard(main, title="Output Log", icon="▸")
    c4.pack(fill=tk.BOTH, expand=True, padx=pad, pady=(0, S(8)))
    lc = tk.Frame(c4, bg=COLORS["bg_secondary"])
    lc.pack(fill=tk.BOTH, expand=True, padx=S(20), pady=(S(2), S(12)))
    log_display = tk.Text(
        lc, height=8, bg=COLORS["bg_log"], fg=COLORS["text_secondary"],
        insertbackground=COLORS["accent"], font=F("mono"), wrap=tk.WORD,
        relief="flat", bd=0, highlightbackground=COLORS["border_input"],
        highlightthickness=1, padx=S(12), pady=S(8))
    log_scrollbar = ttk.Scrollbar(lc, orient="vertical", command=log_display.yview,
                                  style="Dark.Vertical.TScrollbar")
    log_display.configure(yscrollcommand=log_scrollbar.set)
    log_display.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
    log_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

    # Route the log sink to the Text widget (thread-safe), keeping stdout/file.
    def _widget_sink(message):
        _default_log_sink(message)
        def _ins():
            try:
                log_display.insert(tk.END, message + "\n")
                log_display.see(tk.END)
            except Exception:
                pass
        if threading.current_thread() is threading.main_thread():
            _ins()
        else:
            try:
                root.after(0, _ins)
            except Exception:
                pass
    globals()["_log_sink"] = _widget_sink

    # ── Welcome messages ────────────────────────────────────────────
    log_message("  DNDC Calibration Studio  ·  multi-target")
    log_message(f"  DPI: {base_dpi_scale:.2f}x ({int(base_dpi_scale * 96)} DPI)")
    log_message(f"  {datetime.now().strftime('%Y-%m-%d %H:%M')}")
    n_targets = sum(
        len(p["options"]) if "options" in p else 1
        for f in OUTPUT_MAP.values() for p in f["parameters"].values())
    log_message(
        f"  {len(OUTPUT_MAP)} output files"
        f"  ·  {sum(len(f['parameters']) for f in OUTPUT_MAP.values())} parameters"
        f"  ·  {n_targets} selectable targets")
    log_message("")
    log_message("  Add one or more targets; weight 0 = diagnostic-only.")
    log_message("  Ctrl+/- Zoom · Ctrl+0 Reset · Ctrl+T Theme · F1 Start · Esc Exit")
    log_message("  Output: <root>/calibration_results/<site>/")
    log_message("")

    # Auto-size the window to fit all content, capped to the screen. A fixed
    # constant here can't anticipate every DPI/monitor combination — the Crop
    # Parameters card alone made the old fixed 1180x920 default too short on
    # a 4K display at 150% Windows scaling, squeezing the bottom action bar
    # to a 1px sliver. The bottom bar is packed with priority (see above) so
    # it's never starved even if content still doesn't fully fit on a very
    # small screen; this just makes that fallback the exception, not the rule.
    root.update_idletasks()
    screen_w, screen_h = root.winfo_screenwidth(), root.winfo_screenheight()
    avail_w, avail_h = int(screen_w * 0.95), int(screen_h * 0.90)  # room for the taskbar
    win_w = max(S(860), min(main.winfo_reqwidth(), avail_w))
    win_h = max(S(640), min(main.winfo_reqheight(), avail_h))
    x, y = max(0, (screen_w - win_w) // 2), max(0, (screen_h - win_h) // 2)
    root.geometry(f"{win_w}x{win_h}+{x}+{y}")

    root.mainloop()


# ====================================================================
#  Run-config save / load  (Task 5)
# ====================================================================
CONFIG_KEYS = [
    "root_folder", "site_name", "batch_file", "dnd_file", "param_csv",
    "objective_metric", "iterations", "n_initial_points", "acq_func",
    "initial_point_generator", "random_state", "save_dnd_backups",
    "save_iter_results", "targets", "crop_parameters",
]

CONFIG_DEFAULTS = {
    "objective_metric": "RMSE",
    "iterations": 30,
    "n_initial_points": None,
    "acq_func": "EI",
    "initial_point_generator": "sobol",
    "random_state": 42,
    "save_dnd_backups": False,
    "save_iter_results": True,
    "site_name": "",
    "targets": [],
    "crop_parameters": [],   # v4: [{name, crop_id, field, min, max}, ...]
}


def normalize_config(cfg: dict) -> dict:
    """Fill defaults and coerce types on a loaded/collected config."""
    out = dict(CONFIG_DEFAULTS)
    out.update({k: cfg[k] for k in CONFIG_KEYS if k in cfg})
    # Coercions that JSON / UI text leave as strings.
    if out.get("n_initial_points") in ("", None):
        out["n_initial_points"] = None
    else:
        try:
            out["n_initial_points"] = int(out["n_initial_points"])
        except Exception:
            out["n_initial_points"] = None
    try:
        out["iterations"] = int(out["iterations"])
    except Exception:
        pass
    try:
        out["random_state"] = int(out["random_state"])
    except Exception:
        out["random_state"] = 42
    return out


def save_config_to_file(path: str, cfg: dict) -> None:
    with open(path, "w", encoding="utf-8") as f:
        json.dump({k: cfg.get(k) for k in CONFIG_KEYS}, f, indent=2)


def load_config_from_file(path: str) -> dict:
    with open(path, encoding="utf-8") as f:
        return normalize_config(json.load(f))


# ====================================================================
#  Headless mode  (Task 5)
# ====================================================================
def run_headless(config_path: str) -> int:
    """Run a calibration from a JSON config with no Tk window.

    Logs to stdout and results_dir/run.log; returns a process exit code
    (0 success, non-zero failure) so runs can be queued unattended.
    """
    global HEADLESS
    HEADLESS = True
    try:
        cfg = load_config_from_file(config_path)
    except Exception as e:
        print(f"✗ Could not load config {config_path}: {e}")
        return 2

    ok, msg = validate_config(cfg)
    if not ok:
        print(f"✗ Invalid config: {msg}")
        return 2

    log_message(f"  Headless run from {config_path}")
    success = run_calibration(cfg)
    return 0 if success else 1


# ====================================================================
#  Self-test  (Task 5) — exercises the whole engine without DNDC
# ====================================================================
def run_selftest() -> int:
    """Drive the engine end-to-end against a synthetic analytic model.

    Monkeypatches run_dndc / output detection / the CSV reader with a noisy
    multi-target quadratic bowl so multi-target weighting, σ normalisation,
    penalties, failure classification, Excel/JSON output and the GP export can
    all be checked in seconds. Verifies the acceptance criteria and returns a
    process exit code (0 = all passed).
    """
    global HEADLESS
    HEADLESS = True
    import tempfile as _tf

    workdir = _tf.mkdtemp(prefix="dndc_selftest_")
    fake_record = os.path.join(workdir, "record")
    os.makedirs(fake_record, exist_ok=True)

    # Synthetic observed data: 3 daily targets, 2 years × 60 days.
    years, days = [1, 2], list(range(1, 61))
    keys = [(y, d) for y in years for d in days]
    # Distinct magnitudes so σ normalisation actually matters.
    obs_base = {
        "t0": np.array([5.0 + 2.0 * math.sin(d / 9.0) for (_, d) in keys]),
        "t1": np.array([20.0 + 5.0 * math.cos(d / 7.0) for (_, d) in keys]),
        "t2": np.array([500.0 + 80.0 * math.sin(d / 5.0) for (_, d) in keys]),
    }
    obs_csvs = {}
    for tid, vals in obs_base.items():
        p = os.path.join(workdir, f"obs_{tid}.csv")
        with open(p, "w", encoding="utf-8") as f:
            f.write("Description\nUnits\n")
            for (y, d), v in zip(keys, vals):
                f.write(f"{y},{d},{v}\n")
        obs_csvs[tid] = p

    # A .dnd with two tunable parameter lines and a param CSV pointing at them.
    dnd_path = os.path.join(workdir, "site.dnd")
    dnd_original = "header\n______Param_A  10.0  tail\n______Param_B  10.0  tail\n"
    with open(dnd_path, "w", encoding="utf-8") as f:
        f.write(dnd_original)
    param_csv = os.path.join(workdir, "params.csv")
    with open(param_csv, "w", encoding="utf-8") as f:
        f.write("parameter_name,min,max,line_number\n")
        f.write("______Param_A,0,20,2\n")
        f.write("______Param_B,0,20,3\n")
    batch_file = os.path.join(workdir, "batch.txt")
    with open(batch_file, "w", encoding="utf-8") as f:
        f.write("site.dnd\n")
    root_folder = workdir
    open(os.path.join(root_folder, "DNDC95.exe"), "w").close()

    # Bowl centres per target: composite is minimised where sim ≈ obs. The model
    # adds a constant offset (bowl value) to every observed point, so RMSE/MAE
    # equal |offset| exactly and σ normalisation is clean to reason about.
    centres = {"t0": (5.0, 5.0), "t1": (15.0, 8.0), "t2": (10.0, 12.0)}

    def _current_params():
        lines = read_dnd_file(dnd_path)
        a = float(lines[1].split()[1])
        b = float(lines[2].split()[1])
        return a, b

    def _bowl(tid):
        a, b = _current_params()
        ca, cb = centres[tid]
        return 0.05 * ((a - ca) ** 2 + (b - cb) ** 2)

    # ── Monkeypatches ───────────────────────────────────────────────
    orig = {
        "run_dndc": run_dndc,
        "detect": detect_dndc_output_folder,
        "reader": read_and_match_classified,
    }
    fail_mode = {"mode": None}   # set per-scenario to force a failure class

    def fake_run_dndc(output_dir, root, batch):
        if fail_mode["mode"] == FAIL_EXE_TIMEOUT:
            raise subprocess.TimeoutExpired(cmd="DNDC95.exe", timeout=1)
        if fail_mode["mode"] == FAIL_EXE_NONZERO:
            raise subprocess.CalledProcessError(returncode=1, cmd="DNDC95.exe",
                                                stderr="synthetic failure")

    def fake_detect(batch_record_root, newer_than=None):
        if fail_mode["mode"] == FAIL_NO_FRESH:
            return None
        return fake_record

    def fake_reader(resolve_info, modeled_csv_path, observed_csv_path, conversion_factor=None):
        # Match the base target id even for scaled copies (obs_t0_x1000.csv → t0).
        base = os.path.basename(observed_csv_path)
        tid = next((k for k in centres if k in base), "t0")
        if fail_mode["mode"] == FAIL_MISSING_CSV:
            raise TargetReadError(FAIL_MISSING_CSV, "synthetic missing csv")
        if fail_mode["mode"] == FAIL_PARSE:
            raise TargetReadError(FAIL_PARSE, "synthetic parse error")
        if fail_mode["mode"] == FAIL_NO_MATCH:
            raise TargetReadError(FAIL_NO_MATCH, "synthetic no match")
        obs = read_observed(resolve_info, observed_csv_path)
        # Relative (multiplicative) error so that RMSE and σ_obs both scale with
        # the observed magnitude — this is what makes the criterion-4 σ-invariance
        # test meaningful: scaling the observed CSV ×1000 leaves loss/σ unchanged.
        rel = _bowl(tid)
        merged = obs.copy()
        merged["Value_OBS"] = obs["Value_OBS"]
        merged["Value_MOD"] = obs["Value_OBS"] * (1.0 + rel)
        metrics = calculate_metrics(merged["Value_OBS"], merged["Value_MOD"])
        return metrics, merged

    def _patch():
        globals()["run_dndc"] = fake_run_dndc
        globals()["detect_dndc_output_folder"] = fake_detect
        globals()["read_and_match_classified"] = fake_reader

    def _unpatch():
        globals()["run_dndc"] = orig["run_dndc"]
        globals()["detect_dndc_output_folder"] = orig["detect"]
        globals()["read_and_match_classified"] = orig["reader"]

    def _base_targets(weights):
        specs = []
        for tid, w in zip(["t0", "t1", "t2"], weights):
            specs.append({
                "file_key": "day_soilclimate", "param_key": "SoilTemp",
                "stage3": "1cm", "observed_csv": obs_csvs[tid], "weight": w,
                "conversion_factor": None, "id": tid,
            })
        return specs

    def _run(weights, metric="RMSE", iters=12, obs_override=None, seed=42):
        cfg = normalize_config({
            "root_folder": root_folder, "site_name": f"st_{metric}",
            "batch_file": batch_file, "dnd_file": dnd_path, "param_csv": param_csv,
            "objective_metric": metric, "iterations": iters, "random_state": seed,
            "acq_func": "EI", "initial_point_generator": "sobol",
            "save_dnd_backups": False, "save_iter_results": False,
            "targets": _base_targets(weights),
        })
        if obs_override:
            for t in cfg["targets"]:
                t["observed_csv"] = obs_override.get(t["id"], t["observed_csv"])
        return cfg

    def _trajectory(cfg):
        """Run bayesian_optimization directly and return the f-trajectory."""
        # Reset the .dnd to its original θ so the baseline iteration is
        # reproducible across runs (bayesian_optimization leaves it mutated).
        with open(dnd_path, "w", encoding="utf-8") as f:
            f.write(dnd_original)
        lines = read_dnd_file(dnd_path)
        pdf = populate_preexisting_values(read_param_ranges(param_csv), lines)
        specs, errs = build_target_specs(cfg["targets"], cfg["objective_metric"])
        assert not errs, f"spec errors: {errs}"
        paths = get_output_paths(root_folder, cfg["site_name"])
        os.makedirs(paths["results_dir"], exist_ok=True)
        pranges = [build_optimizer_dimension(r) for _, r in pdf.iterrows()]
        failures = []
        all_results, best, res = bayesian_optimization(
            pranges, pdf, lines, specs, paths, batch_file, dnd_path, root_folder,
            cfg["iterations"], cfg["objective_metric"], cfg["n_initial_points"],
            cfg["acq_func"], cfg["initial_point_generator"], cfg["random_state"],
            False, False, failures)
        traj = [r["f"] for r in sorted(all_results, key=lambda x: x["Iteration"])]
        return all_results, best, res, traj, failures

    results = []

    def check(name, passed, detail=""):
        results.append((name, passed, detail))
        print(f"  [{'PASS' if passed else 'FAIL'}] {name}"
              + (f" — {detail}" if detail and not passed else ""))

    _patch()
    try:
        # Criterion 2: single-target vs [1,0,0] identical trajectory.
        fail_mode["mode"] = None
        _, _, _, traj_single, _ = _trajectory(_run([1.0], iters=12))
        _, _, _, traj_diag, _ = _trajectory(_run([1.0, 0.0, 0.0], iters=12))
        check("C2 single-target == [1,0,0] trajectory",
              np.allclose(traj_single, traj_diag, atol=1e-9),
              f"{traj_single[:3]} vs {traj_diag[:3]}")

        # Criterion 3: diagnostic targets have metrics every iteration.
        all_r, _, _, _, _ = _trajectory(_run([1.0, 0.0, 0.0], iters=8))
        diag_ok = all(np.isfinite(r["TargetMetrics"]["t1"]["RMSE"])
                      and np.isfinite(r["TargetMetrics"]["t2"]["RMSE"])
                      for r in all_r)
        check("C3 diagnostic metrics recorded every iteration", diag_ok)

        # Criterion 4: scaling observed ×1000 leaves f unchanged (σ norm).
        scaled = {}
        for tid in ("t0", "t1", "t2"):
            sp = os.path.join(workdir, f"obs_{tid}_x1000.csv")
            with open(obs_csvs[tid], encoding="utf-8") as fi, open(sp, "w", encoding="utf-8") as fo:
                for i, ln in enumerate(fi):
                    if i < 2:
                        fo.write(ln); continue
                    y, d, v = ln.strip().split(",")
                    fo.write(f"{y},{d},{float(v) * 1000.0}\n")
            scaled[tid] = sp
        # NOTE the analytic bowl offset must also scale for a fair test; emulate
        # by scaling centres is unnecessary — RMSE scales with obs, σ scales with
        # obs, ratio invariant. Use equal weights across all three.
        _, _, _, traj_a, _ = _trajectory(_run([1, 1, 1], iters=12))
        _, _, _, traj_b, _ = _trajectory(_run([1, 1, 1], iters=12, obs_override=scaled))
        check("C4 σ-normalisation: obs ×1000 invariant f",
              np.allclose(traj_a, traj_b, rtol=1e-6, atol=1e-9),
              f"{traj_a[:2]} vs {traj_b[:2]}")

        # Criterion 5: weights [2,1,1] == [0.5,0.25,0.25] trajectory.
        _, _, _, traj_w1, _ = _trajectory(_run([2, 1, 1], iters=12))
        _, _, _, traj_w2, _ = _trajectory(_run([0.5, 0.25, 0.25], iters=12))
        check("C5 weight normalisation invariant",
              np.allclose(traj_w1, traj_w2, atol=1e-9))

        # Criterion 8: gp_slice mu ≈ recorded f at evaluated points.
        all_r, best, res, _, _ = _trajectory(_run([1, 1, 1], iters=15))
        c8 = False
        if res is not None and getattr(res, "models", None):
            X_t = res.space.transform(res.x_iters)
            mu, _ = res.models[-1].predict(X_t, return_std=True)
            c8 = np.corrcoef(mu, res.func_vals)[0, 1] > 0.9
        check("C8 GP surrogate queried via space.transform (mu≈f)", c8)

        # Criterion 7: each forced failure class appears; run completes.
        for fc in (FAIL_EXE_TIMEOUT, FAIL_EXE_NONZERO, FAIL_NO_FRESH,
                   FAIL_MISSING_CSV, FAIL_PARSE, FAIL_NO_MATCH):
            fail_mode["mode"] = fc
            _, _, _, _, failures = _trajectory(_run([1, 1, 1], iters=6))
            got = {f["failure_class"] for f in failures}
            check(f"C7 failure class {fc} recorded", fc in got,
                  f"got {got}")
        fail_mode["mode"] = None

        # Criteria 1, 9: headless run writes config + summary with EI/sobol.
        cfg_path = os.path.join(workdir, "run.json")
        save_config_to_file(cfg_path, _run([1, 0, 0], iters=8))
        dnd_before = open(dnd_path, encoding="utf-8").read()
        rc = run_headless(cfg_path)
        # Criterion 11: .dnd restored from backup after the run.
        check("C11 .dnd restored after run",
              open(dnd_path, encoding="utf-8").read() == dnd_before)
        rd = get_output_paths(root_folder, "st_RMSE")["results_dir"]
        rcfg = os.path.join(rd, "run_config.json")
        rsum = os.path.join(rd, "run_summary.json")
        cfg_ok = False
        if os.path.exists(rcfg):
            data = json.load(open(rcfg, encoding="utf-8"))
            cfg_ok = (data.get("acq_func") == "EI"
                      and data.get("initial_point_generator") == "sobol")
        check("C1 EI + sobol in run_config.json", cfg_ok)
        check("C9 headless writes run_summary.json (exit 0)",
              rc == 0 and os.path.exists(rsum), f"exit={rc}")

        # Criterion 8 (files): GP diagnostics CSVs written.
        check("C8b GP diagnostics CSVs written",
              os.path.exists(os.path.join(rd, "gp_diagnostics", "convergence.csv")))

        # Criterion 10: build_matrix over several run dirs emits a matrix.
        extra_dirs = [rd]
        for i, w in enumerate([[0, 1, 0], [0, 0, 1]]):
            c = _run(w, iters=8)
            c["site_name"] = f"st_matrix_{i}"
            cp = os.path.join(workdir, f"m{i}.json")
            save_config_to_file(cp, c)
            run_headless(cp)
            extra_dirs.append(get_output_paths(root_folder, f"st_matrix_{i}")["results_dir"])
        c10 = False
        try:
            import build_matrix as _bm
            tids, mrows, _ = _bm.build_matrix(extra_dirs, metric="RMSE")
            c10 = len(tids) >= 1 and len(mrows) >= len(extra_dirs)
        except Exception as e:
            print(f"    build_matrix error: {e}")
        check("C10 build_matrix emits a matrix over run dirs", c10)

        # ══════════════════════════════════════════════════════════
        #  v4 — Crop-block discovery & parameter tying
        # ══════════════════════════════════════════════════════════
        # A synthetic 4-block, 3-crop .dnd: crop 100 appears twice (years 1
        # and 3) with DELIBERATELY DIFFERING Accumulative_temperature values
        # (2000 vs 2500), so the tie/baseline/disagreement checks below have
        # something real to catch.
        def _crop_dnd_lines(include_y3_field=True):
            lines = [
                "header\n",
                "----------------------------------------\n",
                "____Year                                                              1\n",
                "____Crops                                                             1\n",
                "______Crop#                                                           1\n",
                "______Crop_ID                                                       100\n",
                "______Accumulative_temperature                                 2000.0000\n",
                "______Leaf_fraction                                              0.2000\n",
                "______Stem_fraction                                              0.2000\n",
                "______Root_fraction                                              0.2000\n",
                "______Grain_fraction                                             0.4000\n",
                "______Planting_month                                                  5\n",
                "----------------------------------------\n",
                "____Till_applications                                                 0\n",
                "----------------------------------------\n",
                "____Year                                                              2\n",
                "____Crops                                                             1\n",
                "______Crop#                                                           1\n",
                "______Crop_ID                                                       101\n",
                "______Accumulative_temperature                                 3000.0000\n",
                "______Leaf_fraction                                              0.2000\n",
                "______Stem_fraction                                              0.2000\n",
                "______Root_fraction                                              0.2000\n",
                "______Grain_fraction                                             0.4000\n",
                "______Planting_month                                                  6\n",
                "----------------------------------------\n",
                "____Till_applications                                                 0\n",
                "----------------------------------------\n",
                "____Year                                                              3\n",
                "____Crops                                                             1\n",
                "______Crop#                                                           1\n",
                "______Crop_ID                                                       100\n",
            ]
            if include_y3_field:
                lines.append("______Accumulative_temperature                                 2500.0000\n")
            lines += [
                "______Leaf_fraction                                              0.2000\n",
                "______Stem_fraction                                              0.2000\n",
                "______Root_fraction                                              0.2000\n",
                "______Grain_fraction                                             0.4000\n",
                "______Planting_month                                                  5\n",
                "----------------------------------------\n",
                "____Till_applications                                                 0\n",
                "----------------------------------------\n",
                "____Year                                                              4\n",
                "____Crops                                                             1\n",
                "______Crop#                                                           1\n",
                "______Crop_ID                                                       102\n",
                "______Accumulative_temperature                                 4000.0000\n",
                "______Leaf_fraction                                              0.2000\n",
                "______Stem_fraction                                              0.2000\n",
                "______Root_fraction                                              0.2000\n",
                "______Grain_fraction                                             0.4000\n",
                "______Planting_month                                                  7\n",
                "----------------------------------------\n",
                "____Till_applications                                                 0\n",
            ]
            return lines

        crop_yaml_test = {"Accumulative_temperature": {
            "class": "continuous", "default_bounds": {"mode": "relative", "frac": 0.15}}}
        crop_id_map_test = {100: "CropA", 101: "CropB", 102: "CropC"}

        full_lines = _crop_dnd_lines(include_y3_field=True)
        blocks = discover_crop_blocks(full_lines)
        check("C12 discover_crop_blocks: correct block count/crop_id/line",
              len(blocks) == 4 and [b.crop_id for b in blocks] == [100, 101, 100, 102]
              and blocks[0].fields["Accumulative_temperature"]["line_number"] == 7,
              f"{[(b.crop_id, b.year) for b in blocks]}")

        grouped = group_crop_blocks(blocks)
        check("C13a group_crop_blocks: correct occurrence counts",
              {cid: len(b) for cid, b in grouped.items()} == {100: 2, 101: 1, 102: 1})

        missing_grouped = group_crop_blocks(discover_crop_blocks(_crop_dnd_lines(False)))
        _, warn_missing = resolve_crop_parameters(
            [{"crop_id": 100, "field": "Accumulative_temperature"}],
            missing_grouped, crop_yaml_test, crop_id_map_test)
        check("C13b occurrence-count sanity check fires when a field is missing",
              any("block(s)" in w for w in warn_missing), f"{warn_missing}")

        df100, _ = resolve_crop_parameters(
            [{"crop_id": 100, "field": "Accumulative_temperature", "min": 1000, "max": 5000}],
            grouped, crop_yaml_test, crop_id_map_test)
        updated = update_parameters(full_lines, [9999.0], df100)
        c14_written = all(updated[ln - 1].split()[1] == "9999.000000"
                          for ln in df100.iloc[0]["line_numbers"])
        c14_others = (any("3000.0000" in ln for ln in updated)
                     and any("4000.0000" in ln for ln in updated))
        check("C14 tie write: value written to all crop-100 lines, other crops untouched",
              c14_written and c14_others)

        check("C15 dimensionality: N tied occurrences = 1 optimiser dimension",
              len(df100) == 1 and len(df100.iloc[0]["line_numbers"]) == 2,
              f"rows={len(df100)}")

        resolved100 = populate_preexisting_values(df100, full_lines)
        baseline100 = _extract_original_params(resolved100)
        disagree100 = len(set(resolved100.iloc[0]["preexisting_values"])) > 1
        check("C16 baseline θ = first occurrence; disagreement across ties detected",
              baseline100 == [2000.0] and disagree100,
              f"baseline={baseline100} vals={resolved100.iloc[0]['preexisting_values']}")

        field_info = classify_crop_fields(blocks)
        check("C17 classification: continuous / constrained-group / structural",
              field_info["Accumulative_temperature"]["class"] == "continuous"
              and all(field_info[f]["class"] == "constrained"
                      and field_info[f]["constraint_group"] == "biomass_fraction"
                      for f in ("Leaf_fraction", "Stem_fraction",
                               "Root_fraction", "Grain_fraction"))
              and field_info["Planting_month"]["class"] == "structural")

        pdf_bc = read_param_ranges(param_csv)
        check("C18 backward-compat: single-line CSV resolves to kind='single'",
              list(pdf_bc["kind"]) == ["single", "single"]
              and list(pdf_bc["line_numbers"]) == [[2], [3]])

        crop_dnd_path = os.path.join(workdir, "crop_site.dnd")
        with open(crop_dnd_path, "w", encoding="utf-8") as f:
            f.writelines(full_lines)
        crop_batch = os.path.join(workdir, "crop_batch.txt")
        with open(crop_batch, "w", encoding="utf-8") as f:
            f.write("crop_site.dnd\n")
        crop_run_cfg = normalize_config({
            "root_folder": root_folder, "site_name": "st_crop",
            "batch_file": crop_batch, "dnd_file": crop_dnd_path, "param_csv": "",
            "objective_metric": "RMSE", "iterations": 5, "random_state": 42,
            "acq_func": "EI", "initial_point_generator": "sobol",
            "save_dnd_backups": False, "save_iter_results": False,
            "targets": _base_targets([1, 0, 0]),
            "crop_parameters": [{"name": "CropA_Accumulative_temperature", "crop_id": 100,
                                 "field": "Accumulative_temperature", "min": 1000, "max": 5000}],
        })
        crop_cfg_path = os.path.join(workdir, "crop_run.json")
        save_config_to_file(crop_cfg_path, crop_run_cfg)
        c19_roundtrip = (load_config_from_file(crop_cfg_path).get("crop_parameters")
                         == crop_run_cfg["crop_parameters"])
        rc_crop = run_headless(crop_cfg_path)
        rcfg_crop_path = os.path.join(
            get_output_paths(root_folder, "st_crop")["results_dir"], "run_config.json")
        c19_resolved = False
        if os.path.exists(rcfg_crop_path):
            tied = json.load(open(rcfg_crop_path, encoding="utf-8")).get("tied_parameters", [])
            c19_resolved = (len(tied) == 1 and tied[0]["field"] == "Accumulative_temperature"
                            and sorted(tied[0]["line_numbers"])
                            == sorted(df100.iloc[0]["line_numbers"]))
        check("C19 config round-trip: crop_parameters saved/loaded, resolved into run_config.json",
              c19_roundtrip and rc_crop == 0 and c19_resolved,
              f"roundtrip={c19_roundtrip} rc={rc_crop} resolved={c19_resolved}")

        corrupted_lines = list(full_lines)
        ln0 = df100.iloc[0]["line_numbers"][0]
        corrupted_lines[ln0 - 1] = "______SomethingElse                                             2000.0000\n"
        mismatches_c20, _ = check_parameter_line_mismatches(df100, corrupted_lines)
        check("C20 mismatch warning: crop field absent from a resolved line is flagged",
              mismatches_c20 >= 1, f"mismatches={mismatches_c20}")

        # C21: discrete "this OR that" mode — a Categorical dimension over
        # exactly two values, not a continuous range.
        df_discrete, warn_discrete = resolve_crop_parameters(
            [{"crop_id": 100, "field": "Accumulative_temperature",
              "mode": "discrete", "choices": [1800, 2600]}],
            grouped, crop_yaml_test, crop_id_map_test)
        c21_resolved = (len(df_discrete) == 1 and not warn_discrete
                        and df_discrete.iloc[0]["mode"] == "discrete"
                        and df_discrete.iloc[0]["choices"] == [1800.0, 2600.0])
        dim = build_optimizer_dimension(df_discrete.iloc[0])
        c21_dim = isinstance(dim, Categorical) and set(dim.categories) == {1800.0, 2600.0}
        updated_discrete = update_parameters(full_lines, [2600.0], df_discrete)
        c21_write = all(updated_discrete[ln - 1].split()[1] == "2600.000000"
                        for ln in df_discrete.iloc[0]["line_numbers"])
        check("C21 discrete mode: resolves to a 2-choice Categorical dimension, writes exactly",
              c21_resolved and c21_dim and c21_write,
              f"resolved={c21_resolved} dim={c21_dim} write={c21_write}")

        # C22: CSV explicit-tie escape hatch — "10;15;20" and "[10,15,20]" in
        # the line_number cell both resolve to kind='lines' and write the
        # SAME value to every listed line, leaving other lines untouched.
        lines_dnd = [
            "header\n", "______FieldA   1.0000\n", "______FieldB   1.0000\n",
            "______FieldA   1.0000\n", "______FieldA   1.0000\n",
        ]
        lines_csv_path = os.path.join(workdir, "lines_tie.csv")
        with open(lines_csv_path, "w", encoding="utf-8") as f:
            f.write("parameter_name,min,max,line_number\n")
            f.write('______FieldA_tied,0,100,"2;4;5"\n')
            f.write('______FieldA_json,0,100,"[2,4,5]"\n')
            f.write("______FieldB,0,100,3\n")
        lines_df = read_param_ranges(lines_csv_path)
        c22_parsed = (list(lines_df["kind"]) == ["lines", "lines", "single"]
                     and list(lines_df["line_numbers"])
                     == [[2, 4, 5], [2, 4, 5], [3]])
        lines_updated = update_parameters(lines_dnd, [77.5, 88.5, 33.0], lines_df)
        c22_write = (lines_updated[1].split()[1] == "88.500000"
                    and lines_updated[3].split()[1] == "88.500000"
                    and lines_updated[4].split()[1] == "88.500000"
                    and lines_updated[2].split()[1] == "33.000000")
        check("C22 CSV explicit tie: semicolon and JSON line lists both write to all lines",
              c22_parsed and c22_write, f"parsed={c22_parsed} write={c22_write}")

    finally:
        _unpatch()

    n_pass = sum(1 for _, p, _ in results if p)
    print(f"\n  selftest: {n_pass}/{len(results)} checks passed")
    print(f"  workdir: {workdir}")
    return 0 if n_pass == len(results) else 1


# ====================================================================
#  Entry point
# ====================================================================
def main() -> int:
    # Console mode may default to a legacy code page (Windows cp1252); the log
    # uses non-ASCII glyphs, so make stdout/stderr tolerant before anything runs.
    for _stream in (sys.stdout, sys.stderr):
        try:
            _stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

    parser = argparse.ArgumentParser(
        description="DNDC Calibration Studio — multi-target Bayesian calibration.")
    parser.add_argument("--config", metavar="run.json",
                        help="Run headless from a JSON config (no Tk window).")
    parser.add_argument("--selftest", action="store_true",
                        help="Run the built-in analytic self-test (no DNDC needed).")
    parser.add_argument("--gen-crop-yaml", metavar="site.dnd",
                        help="Discover crop blocks in a .dnd, classify every field, and "
                             "(re)write dndc_crop_parameters.yaml + crop_field_inventory.md "
                             "beside the script.")
    args = parser.parse_args()

    if args.gen_crop_yaml:
        return generate_crop_yaml_and_report(
            args.gen_crop_yaml,
            resource_path("dndc_crop_parameters.yaml"),
            resource_path("crop_field_inventory.md"),
            resource_path("dndc_crop_ids.yaml"),
        )

    if args.selftest:
        return run_selftest()

    if args.config:
        return run_headless(args.config)

    # ── GUI mode ────────────────────────────────────────────────────
    if is_already_running():
        try:
            r = tk.Tk()
            r.withdraw()
            messagebox.showerror("Error", "Another instance running.")
            r.destroy()
        except Exception:
            print("Another instance running.")
        return 1
    create_ui()
    return 0


if __name__ == "__main__":
    sys.exit(main())