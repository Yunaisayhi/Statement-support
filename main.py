# -*- coding: utf-8 -*-
"""
App Hỗ Trợ Sao Kê — Windows Desktop (Pure Python + Tkinter)
-----------------------------------------------------------
Chỉ sử dụng thư viện chuẩn của Python (không cần pip install).

Ghi chú về hiệu ứng Liquid Glass:
Repo https://github.com/QWEA0/Liquid-Glass-Android.git là thư viện native Android
(Kotlin + AGSL shader API 33+ / C++ NEON blur API 24+), không thể chạy trực tiếp
trong Python/Tkinter trên Windows. File này tái tạo ngôn ngữ thị giác đặc trưng
của Liquid Glass từ repo đó hoàn toàn bằng Tkinter Canvas:
  - Lớp nền kính mờ bán trong suốt (blend màu thực với gradient bầu trời phía sau)
  - Vòng khúc xạ mép bo tròn kiểu SDF bevel (concentric rim compression)
  - Tán sắc màu nhẹ ở viền (chromatic dispersion fringes: cyan / rose)
  - Ánh sáng phản chiếu viền (directional specular) chạy theo vị trí con trỏ chuột
  - Phản hồi nhấn nút dạng giọt lỏng (liquid press) & thanh chuyển theme trượt droplet
"""

from __future__ import annotations

import calendar
import ctypes
import platform
import re
import sys
import tkinter as tk
from dataclasses import dataclass
from datetime import datetime
from tkinter import messagebox, simpledialog, ttk
from typing import Callable, List, Optional, Tuple


# ---------------------------------------------------------------------------
# Color & Geometry Helpers
# ---------------------------------------------------------------------------

def hex_to_rgb(hex_color: str) -> Tuple[int, int, int]:
    h = hex_color.lstrip("#")
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)


def rgb_to_hex(r: float, g: float, b: float) -> str:
    ri = max(0, min(255, int(round(r))))
    gi = max(0, min(255, int(round(g))))
    bi = max(0, min(255, int(round(b))))
    return f"#{ri:02x}{gi:02x}{bi:02x}"


def blend_color(bg_hex: str, fg_hex: str, alpha: float) -> str:
    """Alpha-composite fg_hex over bg_hex (alpha in [0, 1])."""
    br, bg, bb = hex_to_rgb(bg_hex)
    fr, fg, fb = hex_to_rgb(fg_hex)
    a = max(0.0, min(1.0, alpha))
    return rgb_to_hex(
        br * (1.0 - a) + fr * a,
        bg * (1.0 - a) + fg * a,
        bb * (1.0 - a) + fb * a,
    )


def lerp_hex(c1: str, c2: str, t: float) -> str:
    t = max(0.0, min(1.0, t))
    r1, g1, b1 = hex_to_rgb(c1)
    r2, g2, b2 = hex_to_rgb(c2)
    return rgb_to_hex(
        r1 + (r2 - r1) * t,
        g1 + (g2 - g1) * t,
        b1 + (b2 - b1) * t,
    )


def rounded_rect_points(
    x1: float, y1: float, x2: float, y2: float, r: float
) -> List[float]:
    """Return smooth polygon points for a rounded rectangle."""
    r = max(0.0, min(r, (x2 - x1) / 2.0, (y2 - y1) / 2.0))
    return [
        x1 + r, y1,
        x2 - r, y1,
        x2, y1,
        x2, y1 + r,
        x2, y2 - r,
        x2, y2,
        x2 - r, y2,
        x1 + r, y2,
        x1, y2,
        x1, y2 - r,
        x1, y1 + r,
        x1, y1,
    ]


def draw_rounded_rect(
    canvas: tk.Canvas,
    x1: float,
    y1: float,
    x2: float,
    y2: float,
    r: float,
    **kwargs,
) -> int:
    pts = rounded_rect_points(x1, y1, x2, y2, r)
    return canvas.create_polygon(pts, smooth=True, **kwargs)


# ---------------------------------------------------------------------------
# System Theme Detection (Windows Registry + safe fallbacks)
# ---------------------------------------------------------------------------

def detect_system_theme() -> str:
    """Return 'light' or 'dark' based on the host OS preference."""
    system_name = platform.system()
    if system_name == "Windows":
        try:
            import winreg  # Built-in on Windows

            key_path = (
                r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize"
            )
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key_path) as key:
                value, _ = winreg.QueryValueEx(key, "AppsUseLightTheme")
                return "light" if value == 1 else "dark"
        except Exception:
            return "light"
    if system_name == "Darwin":
        try:
            import subprocess

            out = subprocess.check_output(
                ["defaults", "read", "-g", "AppleInterfaceStyle"],
                stderr=subprocess.DEVNULL,
                text=True,
                timeout=2,
            )
            return "dark" if "Dark" in out else "light"
        except Exception:
            return "light"
    return "light"


def enable_windows_dpi_awareness() -> None:
    if platform.system() == "Windows":
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            try:
                ctypes.windll.user32.SetProcessDPIAware()
            except Exception:
                pass


# ---------------------------------------------------------------------------
# Theme Palettes (Light / Dark) with Liquid Glass tokens
# ---------------------------------------------------------------------------

THEMES = {
    "light": {
        "name": "light",
        "sky_top": "#4FA8F6",
        "sky_mid": "#9AD4FC",
        "sky_bottom": "#E4F3FF",
        "title_fg": "#0D243C",
        "subtitle_fg": "#294C6D",
        # Glass surface & SDF optical rim tokens
        "glass_tint": "#FFFFFF",
        "glass_alpha": 0.62,
        "glass_inner_alpha": 0.78,
        "glass_shadow": "#2B669E",
        "glass_rim_outer": "#FFFFFF",
        "glass_rim_bevel": "#CFE8FF",
        "glass_disp_a": "#67E8F9",  # cyan fringe
        "glass_disp_b": "#FBCFE8",  # soft rose fringe
        "glass_highlight": "#FFFFFF",
        "glass_stroke_dim": "#9AC4E8",
        # Inputs & text
        "text_fg": "#0F2640",
        "muted_fg": "#476988",
        "entry_bg": "#F4FAFF",
        "entry_fg": "#0F2640",
        "entry_border": "#88BCE7",
        "entry_focus": "#0A7EFF",
        # Accents & buttons
        "accent": "#007AFF",
        "accent_hover": "#2892FF",
        "accent_press": "#005EC4",
        "accent_fg": "#FFFFFF",
        "danger": "#E11D48",
        "danger_bg": "#FFE4E9",
        "positive": "#047857",
        "negative": "#BE123C",
        # Segmented control
        "seg_track": "#BBDDF8",
        "seg_droplet": "#FFFFFF",
        "seg_droplet_rim": "#E0F2FF",
        "seg_active_fg": "#0A2A4A",
        "seg_fg": "#2C5579",
        # Table
        "table_bg": "#F3F9FF",
        "table_alt": "#E5F2FC",
        "table_fg": "#0F2640",
        "table_head_bg": "#D4E9FC",
        "table_head_fg": "#0B2C4D",
        "table_sel_bg": "#0A7EFF",
        "table_sel_fg": "#FFFFFF",
        "table_border": "#B1D4F0",
        # Celestial
        "sun_core": "#FFF3B0",
        "sun_inner": "#FFD24C",
        "sun_outer": "#FFAE2B",
        "cloud_top": "#FFFFFF",
        "cloud_bottom": "#DCEEFF",
    },
    "dark": {
        "name": "dark",
        "sky_top": "#070E22",
        "sky_mid": "#111D3E",
        "sky_bottom": "#1C2F57",
        "title_fg": "#F1F5FF",
        "subtitle_fg": "#A8BBE0",
        # Glass surface & SDF optical rim tokens
        "glass_tint": "#1B2B4F",
        "glass_alpha": 0.56,
        "glass_inner_alpha": 0.42,
        "glass_shadow": "#030712",
        "glass_rim_outer": "#90B4FF",
        "glass_rim_bevel": "#3B5998",
        "glass_disp_a": "#22D3EE",  # cool cyan fringe
        "glass_disp_b": "#C084FC",  # violet dispersion fringe
        "glass_highlight": "#E2ECFF",
        "glass_stroke_dim": "#334E7D",
        # Inputs & text
        "text_fg": "#EEF3FF",
        "muted_fg": "#9AB0D6",
        "entry_bg": "#121E3A",
        "entry_fg": "#F1F5FF",
        "entry_border": "#3A5587",
        "entry_focus": "#60A5FA",
        # Accents & buttons
        "accent": "#3B82F6",
        "accent_hover": "#60A5FA",
        "accent_press": "#2563EB",
        "accent_fg": "#FFFFFF",
        "danger": "#FB7185",
        "danger_bg": "#3A1E33",
        "positive": "#34D399",
        "negative": "#FB7185",
        # Segmented control
        "seg_track": "#162447",
        "seg_droplet": "#2E4A80",
        "seg_droplet_rim": "#7FA8FF",
        "seg_active_fg": "#FFFFFF",
        "seg_fg": "#9AB0D6",
        # Table
        "table_bg": "#111D39",
        "table_alt": "#162547",
        "table_fg": "#E6EEFF",
        "table_head_bg": "#1E3159",
        "table_head_fg": "#D8E5FF",
        "table_sel_bg": "#3B82F6",
        "table_sel_fg": "#FFFFFF",
        "table_border": "#2A4170",
        # Celestial
        "moon_core": "#F8FAFC",
        "moon_crater": "#CBD5E1",
        "moon_glow": "#334A7A",
        "star_a": "#FFFFFF",
        "star_b": "#BFDBFE",
        "star_c": "#FDE68A",
    },
}


# ---------------------------------------------------------------------------
# Data Model & Formatting
# ---------------------------------------------------------------------------

@dataclass
class Transaction:
    tx_id: int
    date_part: datetime
    has_time: bool
    category: str
    amount: float
    note: str

    @property
    def sort_key(self) -> Tuple[datetime, int]:
        # Records without time sit at 00:00:00 of that date so ordering is deterministic
        if self.has_time:
            dt = self.date_part
        else:
            dt = datetime(self.date_part.year, self.date_part.month, self.date_part.day)
        return (dt, self.tx_id)

    def format_datetime(self) -> str:
        if self.has_time:
            return self.date_part.strftime("%d/%m/%Y %H:%M")
        return self.date_part.strftime("%d/%m/%Y")


def parse_amount(raw: str) -> float:
    """Parse signed numeric string allowing spaces, commas, or dots as thousands sep."""
    s = raw.strip().replace(" ", "").replace("₫", "").replace("đ", "").replace("VND", "")
    if not s:
        raise ValueError("Vui lòng nhập số tiền.")
    # Allow trailing/leading minus sign
    sign = -1.0 if s.startswith("-") else 1.0
    if s[0] in "+-":
        s = s[1:]
    if not s:
        raise ValueError("Số tiền không hợp lệ.")

    # Handle Vietnamese / English separators cleanly
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        parts = s.split(",")
        if all(len(p) == 3 for p in parts[1:]) and len(parts[0]) <= 3:
            s = "".join(parts)
        elif len(parts) == 2 and len(parts[1]) <= 2:
            s = s.replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "." in s:
        parts = s.split(".")
        if len(parts) > 2 and all(len(p) == 3 for p in parts[1:]):
            s = "".join(parts)
        elif len(parts) == 2 and len(parts[1]) == 3 and len(parts[0]) <= 3:
            # e.g., 100.000 -> 100000
            s = "".join(parts)

    if not re.fullmatch(r"\d+(\.\d+)?", s):
        raise ValueError("Số tiền không hợp lệ. Ví dụ: -50000 hoặc 1500000")
    return sign * float(s)


def format_amount(amount: float) -> str:
    """Format amount cleanly with thousands separator; omit .00 for integers."""
    if abs(amount - round(amount)) < 1e-9:
        return f"{int(round(amount)):,}"
    return f"{amount:,.2f}"


# ---------------------------------------------------------------------------
# Custom Liquid Glass Widgets (Pure Tkinter Canvas)
# ---------------------------------------------------------------------------

class LiquidGlassButton(tk.Canvas):
    """Pill-shaped glass button with specular rim, chromatic fringe, and press bulge."""

    def __init__(
        self,
        parent: tk.Widget,
        text: str,
        command: Callable[[], None],
        width: int = 120,
        height: int = 34,
        variant: str = "glass",  # "primary" | "glass" | "danger"
        font: Tuple[str, int, str] = ("Segoe UI", 9, "bold"),
        bg_sample: str = "#9AD4FC",
        theme: dict = None,
    ):
        self._bg_sample = bg_sample
        super().__init__(
            parent,
            width=width,
            height=height,
            highlightthickness=0,
            bd=0,
            bg=bg_sample,
            cursor="hand2",
        )
        self.text = text
        self.command = command
        self._box_w = width
        self._box_h = height
        self.variant = variant
        self.font = font
        self.theme = theme or THEMES["light"]
        self._hovered = False
        self._pressed = False
        self._enabled = True

        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)
        self.bind("<ButtonPress-1>", self._on_press)
        self.bind("<ButtonRelease-1>", self._on_release)
        self.redraw()

    def set_enabled(self, enabled: bool) -> None:
        self._enabled = enabled
        self.configure(cursor="hand2" if enabled else "arrow")
        self.redraw()

    def set_text(self, text: str) -> None:
        self.text = text
        self.redraw()

    def apply_theme(self, theme: dict, bg_sample: str) -> None:
        self.theme = theme
        self._bg_sample = bg_sample
        self.configure(bg=bg_sample)
        self.redraw()

    def _on_enter(self, _event=None) -> None:
        if self._enabled:
            self._hovered = True
            self.redraw()

    def _on_leave(self, _event=None) -> None:
        self._hovered = False
        self._pressed = False
        self.redraw()

    def _on_press(self, _event=None) -> None:
        if self._enabled:
            self._pressed = True
            self.redraw()

    def _on_release(self, event) -> None:
        was_pressed = self._pressed
        self._pressed = False
        self.redraw()
        if (
            self._enabled
            and was_pressed
            and 0 <= event.x <= self._box_w
            and 0 <= event.y <= self._box_h
        ):
            self.command()

    def redraw(self) -> None:
        self.delete("all")
        t = self.theme
        w, h = self._box_w, self._box_h
        # Liquid press subtle inset / bulge effect
        pad = 1 if self._pressed else 2
        y_off = 1 if self._pressed else 0
        r = (h - 2 * pad) / 2.0

        # Shadow underneath
        if not self._pressed and self._enabled:
            shadow_col = blend_color(self._bg_sample, t["glass_shadow"], 0.22)
            draw_rounded_rect(
                self, pad + 1, pad + 2, w - pad + 1, h - pad + 2, r,
                fill=shadow_col, outline=""
            )

        if self.variant == "primary":
            base = t["accent"]
            if self._pressed:
                base = t["accent_press"]
            elif self._hovered:
                base = t["accent_hover"]
            if not self._enabled:
                base = blend_color(self._bg_sample, t["muted_fg"], 0.35)
            fill = base
            fg = t["accent_fg"]
            rim_top = blend_color(base, "#FFFFFF", 0.55)
            rim_bot = blend_color(base, t["glass_disp_a"], 0.45)
        elif self.variant == "danger":
            base = blend_color(self._bg_sample, t["danger_bg"], 0.88)
            if self._pressed:
                base = blend_color(base, t["danger"], 0.22)
            elif self._hovered:
                base = blend_color(base, t["danger"], 0.12)
            fill = base
            fg = t["danger"] if self._enabled else t["muted_fg"]
            rim_top = blend_color(base, "#FFFFFF", 0.65)
            rim_bot = blend_color(base, t["danger"], 0.38)
        else:
            alpha = 0.84 if self._hovered else 0.72
            if self._pressed:
                alpha = 0.92
            fill = blend_color(self._bg_sample, t["glass_tint"], alpha)
            fg = t["text_fg"] if self._enabled else blend_color(fill, t["muted_fg"], 0.55)
            rim_top = t["glass_rim_outer"]
            rim_bot = t["glass_disp_a"] if self._hovered else t["glass_stroke_dim"]

        # Main pill body
        draw_rounded_rect(
            self, pad, pad + y_off, w - pad, h - pad + y_off, r,
            fill=fill, outline=rim_bot, width=1
        )
        # Inner SDF-like bevel ring
        draw_rounded_rect(
            self, pad + 1.5, pad + 1.5 + y_off, w - pad - 1.5, h - pad - 1.5 + y_off,
            max(2, r - 1.5), fill="", outline=rim_top, width=1
        )
        # Top specular sheen band
        sheen_col = blend_color(fill, "#FFFFFF", 0.32 if self.variant == "primary" else 0.45)
        self.create_line(
            pad + r * 0.6, pad + 2.5 + y_off,
            w - pad - r * 0.6, pad + 2.5 + y_off,
            fill=sheen_col, width=2, capstyle=tk.ROUND
        )
        self.create_text(
            w / 2.0, h / 2.0 + y_off,
            text=self.text,
            fill=fg,
            font=self.font,
        )


class LiquidThemeSegmented(tk.Canvas):
    """iOS-style sliding glass droplet segmented control for Light / Dark / System."""

    OPTIONS = [("light", "☀ Sáng"), ("dark", "☾ Tối"), ("system", "⚙ Hệ thống")]

    def __init__(
        self,
        parent: tk.Widget,
        on_change: Callable[[str], None],
        initial_mode: str = "system",
        bg_sample: str = "#4FA8F6",
        theme: dict = None,
    ):
        self._box_w = 276
        self._box_h = 36
        self._bg_sample = bg_sample
        super().__init__(
            parent,
            width=self._box_w,
            height=self._box_h,
            highlightthickness=0,
            bd=0,
            bg=bg_sample,
            cursor="hand2",
        )
        self.on_change = on_change
        self.theme = theme or THEMES["light"]
        self.mode = initial_mode
        self._target_idx = self._mode_to_idx(initial_mode)
        self._current_pos = float(self._target_idx)
        self._anim_job: Optional[str] = None

        self.bind("<Button-1>", self._on_click)
        self.redraw()

    def _mode_to_idx(self, mode: str) -> int:
        for i, (key, _) in enumerate(self.OPTIONS):
            if key == mode:
                return i
        return 2

    def apply_theme(self, theme: dict, bg_sample: str) -> None:
        self.theme = theme
        self._bg_sample = bg_sample
        self.configure(bg=bg_sample)
        self.redraw()

    def _on_click(self, event) -> None:
        seg_w = (self._box_w - 8) / len(self.OPTIONS)
        idx = int(max(0, min(len(self.OPTIONS) - 1, (event.x - 4) // seg_w)))
        new_mode = self.OPTIONS[idx][0]
        self._target_idx = idx
        self._animate_droplet()
        if new_mode != self.mode:
            self.mode = new_mode
            self.on_change(new_mode)

    def _animate_droplet(self) -> None:
        if self._anim_job is not None:
            self.after_cancel(self._anim_job)
            self._anim_job = None
        diff = self._target_idx - self._current_pos
        if abs(diff) < 0.02:
            self._current_pos = float(self._target_idx)
            self.redraw()
            return
        self._current_pos += diff * 0.34
        self.redraw()
        self._anim_job = self.after(16, self._animate_droplet)

    def redraw(self) -> None:
        self.delete("all")
        t = self.theme
        w, h = self._box_w, self._box_h
        r = h / 2.0

        track_fill = blend_color(self._bg_sample, t["seg_track"], 0.72)
        draw_rounded_rect(
            self, 1, 1, w - 1, h - 1, r,
            fill=track_fill, outline=t["glass_stroke_dim"], width=1
        )
        draw_rounded_rect(
            self, 2.5, 2.5, w - 2.5, h - 2.5, r - 1.5,
            fill="", outline=blend_color(track_fill, "#FFFFFF", 0.35), width=1
        )

        # Sliding glass droplet pill
        seg_w = (w - 8) / len(self.OPTIONS)
        dx1 = 4 + self._current_pos * seg_w
        dx2 = dx1 + seg_w
        draw_rounded_rect(
            self, dx1, 4, dx2, h - 4, (h - 8) / 2.0,
            fill=t["seg_droplet"], outline=t["seg_droplet_rim"], width=1
        )
        # Subtle specular line inside droplet
        self.create_line(
            dx1 + 14, 6.5, dx2 - 14, 6.5,
            fill=blend_color(t["seg_droplet"], "#FFFFFF", 0.65),
            width=1.5, capstyle=tk.ROUND
        )

        for i, (_, label) in enumerate(self.OPTIONS):
            cx = 4 + (i + 0.5) * seg_w
            is_active = i == self._target_idx
            self.create_text(
                cx, h / 2.0,
                text=label,
                fill=t["seg_active_fg"] if is_active else t["seg_fg"],
                font=("Segoe UI", 9, "bold" if is_active else "normal"),
            )


# ---------------------------------------------------------------------------
# Main Application
# ---------------------------------------------------------------------------

class StatementApp:
    APP_WIDTH = 1080
    APP_HEIGHT = 720
    MIN_WIDTH = 960
    MIN_HEIGHT = 640

    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Hỗ Trợ Sao Kê — Liquid Glass")
        self.root.geometry(f"{self.APP_WIDTH}x{self.APP_HEIGHT}")
        self.root.minsize(self.MIN_WIDTH, self.MIN_HEIGHT)

        # State
        self.theme_mode = "system"  # "light" | "dark" | "system"
        self.active_theme_name = detect_system_theme()
        self.theme = THEMES[self.active_theme_name]

        # Categories start EMPTY per user specification ("Mặc định là không có mục nào")
        self.categories: List[str] = []
        self.transactions: List[Transaction] = []
        self.deleted_stack: List[Transaction] = []
        self._next_tx_id = 1

        # Cursor position for dynamic specular rim highlight
        self._cursor_x = self.APP_WIDTH * 0.25
        self._cursor_y = self.APP_HEIGHT * 0.15

        # Animation state
        self._anim_tick = 0
        self._anim_job: Optional[str] = None
        self._sys_theme_job: Optional[str] = None
        self._closing = False

        # Clouds (light mode) & stars (dark mode)
        self.clouds = [
            {"x": 90.0, "y": 54.0, "scale": 1.0, "speed": 0.34},
            {"x": 380.0, "y": 92.0, "scale": 0.78, "speed": 0.22},
            {"x": 660.0, "y": 46.0, "scale": 0.92, "speed": 0.28},
            {"x": 890.0, "y": 116.0, "scale": 0.65, "speed": 0.19},
        ]
        self.stars = self._generate_stars()

        # Tk Variables (Date defaults to today; Time optional)
        now = datetime.now()
        self.var_day = tk.StringVar(value=f"{now.day:02d}")
        self.var_month = tk.StringVar(value=f"{now.month:02d}")
        self.var_year = tk.StringVar(value=f"{now.year}")
        self.var_use_time = tk.BooleanVar(value=False)
        self.var_hour = tk.StringVar(value=f"{now.hour:02d}")
        self.var_minute = tk.StringVar(value=f"{now.minute:02d}")
        self.var_category = tk.StringVar(value="")
        self.var_amount = tk.StringVar(value="")
        self.var_note = tk.StringVar(value="")
        self.var_summary = tk.StringVar(value="0 giao dịch  |  Tổng thu: 0  |  Tổng chi: 0  |  Số dư: 0")

        # Main backdrop canvas
        self.bg_canvas = tk.Canvas(self.root, highlightthickness=0, bd=0)
        self.bg_canvas.pack(fill=tk.BOTH, expand=True)

        # Layout rects (updated on resize)
        self.form_rect = (28, 92, self.APP_WIDTH - 28, 286)
        self.table_rect = (28, 306, self.APP_WIDTH - 28, self.APP_HEIGHT - 24)

        # Build foreground controls inside canvas windows
        self._build_style()
        self._build_widgets()
        self._apply_theme(self.active_theme_name)

        # Events
        self.bg_canvas.bind("<Configure>", self._on_resize)
        self.root.bind("<Motion>", self._on_mouse_move)
        self.root.bind("<Return>", self._on_enter_key)
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

        # Start smooth sky animation & system theme watcher
        self._animate_sky()
        self._box_watch_system_theme()

    # ------------------------------------------------------------------
    # Stars & Gradient Helpers
    # ------------------------------------------------------------------

    def _generate_stars(self) -> List[dict]:
        # Deterministic pseudo-random stars (no extra imports needed)
        stars = []
        seed = 42197
        for i in range(52):
            seed = (seed * 1103515245 + 12345) & 0x7FFFFFFF
            rx = (seed % 1000) / 1000.0
            seed = (seed * 1103515245 + 12345) & 0x7FFFFFFF
            ry = (seed % 1000) / 1000.0 * 0.62
            seed = (seed * 1103515245 + 12345) & 0x7FFFFFFF
            size = 1.0 + (seed % 3) * 0.75
            phase = i * 0.57
            color_key = ("star_a", "star_b", "star_c")[i % 3]
            stars.append({"rx": rx, "ry": ry, "r": size, "phase": phase, "ck": color_key})
        return stars

    def _sky_color_at(self, y: float, total_h: float) -> str:
        t = self.theme
        frac = max(0.0, min(1.0, y / max(1.0, total_h)))
        if frac < 0.52:
            return lerp_hex(t["sky_top"], t["sky_mid"], frac / 0.52)
        return lerp_hex(t["sky_mid"], t["sky_bottom"], (frac - 0.52) / 0.48)

    def _card_surface_color(self, rect: Tuple[float, float, float, float]) -> str:
        h = max(self.bg_canvas.winfo_height(), self.APP_HEIGHT)
        mid_y = (rect[1] + rect[3]) / 2.0
        sky_bg = self._sky_color_at(mid_y, h)
        return blend_color(sky_bg, self.theme["glass_tint"], self.theme["glass_alpha"])

    # ------------------------------------------------------------------
    # TTK Styles
    # ------------------------------------------------------------------

    def _build_style(self) -> None:
        self.style = ttk.Style(self.root)
        try:
            self.style.theme_use("clam")
        except tk.TclError:
            pass

    def _update_ttk_styles(self) -> None:
        t = self.theme
        self.style.configure(
            "Glass.Treeview",
            background=t["table_bg"],
            fieldbackground=t["table_bg"],
            foreground=t["table_fg"],
            bordercolor=t["table_border"],
            lightcolor=t["table_border"],
            darkcolor=t["table_border"],
            rowheight=30,
            font=("Segoe UI", 9),
        )
        self.style.map(
            "Glass.Treeview",
            background=[("selected", t["table_sel_bg"])],
            foreground=[("selected", t["table_sel_fg"])],
        )
        self.style.configure(
            "Glass.Treeview.Heading",
            background=t["table_head_bg"],
            foreground=t["table_head_fg"],
            bordercolor=t["table_border"],
            relief="flat",
            padding=(6, 6),
            font=("Segoe UI", 9, "bold"),
        )
        self.style.map(
            "Glass.Treeview.Heading",
            background=[("active", blend_color(t["table_head_bg"], t["accent"], 0.16))],
        )
        self.style.configure(
            "Glass.TCombobox",
            fieldbackground=t["entry_bg"],
            background=t["table_head_bg"],
            foreground=t["entry_fg"],
            arrowcolor=t["text_fg"],
            bordercolor=t["entry_border"],
            lightcolor=t["entry_border"],
            darkcolor=t["entry_border"],
            padding=4,
        )
        self.style.map(
            "Glass.TCombobox",
            fieldbackground=[("readonly", t["entry_bg"])],
            foreground=[("readonly", t["entry_fg"])],
            selectbackground=[("readonly", t["entry_bg"])],
            selectforeground=[("readonly", t["entry_fg"])],
        )
        self.style.configure(
            "Glass.Vertical.TScrollbar",
            background=t["table_head_bg"],
            troughcolor=t["table_bg"],
            bordercolor=t["table_bg"],
            arrowcolor=t["muted_fg"],
        )

    # ------------------------------------------------------------------
    # Build Widgets
    # ------------------------------------------------------------------

    def _build_widgets(self) -> None:
        # Theme Segmented Control (top header)
        self.theme_switch = LiquidThemeSegmented(
            self.bg_canvas,
            on_change=self._set_theme_mode,
            initial_mode=self.theme_mode,
            theme=self.theme,
        )
        self.win_theme_switch = self.bg_canvas.create_window(
            28, 32, window=self.theme_switch, anchor="w"
        )

        # ---- Form Card Inner Container (4 columns + Create button) ----
        self.form_frame = tk.Frame(self.bg_canvas, bd=0, highlightthickness=0)
        for col in range(4):
            self.form_frame.grid_columnconfigure(col, weight=1, uniform="cols", pad=12)

        # Header labels for 4 columns
        self.col_titles: List[tk.Label] = []
        headers = [
            "1. Ngày / Thời gian",
            "2. Phân loại giao dịch",
            "3. Số tiền (có thể âm)",
            "4. Nội dung giao dịch",
        ]
        for idx, text in enumerate(headers):
            lbl = tk.Label(self.form_frame, text=text, font=("Segoe UI", 10, "bold"), anchor="w")
            lbl.grid(row=0, column=idx, sticky="ew", padx=8, pady=(4, 6))
            self.col_titles.append(lbl)

        # Column 1: Date (DD/MM/YYYY) + Optional Time
        self.col1_frame = tk.Frame(self.form_frame, bd=0, highlightthickness=0)
        self.col1_frame.grid(row=1, column=0, sticky="new", padx=8, pady=2)

        date_row = tk.Frame(self.col1_frame, bd=0, highlightthickness=0)
        date_row.pack(fill=tk.X, anchor="w")

        self.lbl_d = tk.Label(date_row, text="Ngày", font=("Segoe UI", 8))
        self.lbl_d.grid(row=0, column=0, sticky="w")
        self.lbl_m = tk.Label(date_row, text="Tháng", font=("Segoe UI", 8))
        self.lbl_m.grid(row=0, column=1, sticky="w", padx=(6, 0))
        self.lbl_y = tk.Label(date_row, text="Năm", font=("Segoe UI", 8))
        self.lbl_y.grid(row=0, column=2, sticky="w", padx=(6, 0))

        self.spn_day = tk.Spinbox(
            date_row, from_=1, to=31, width=4, textvariable=self.var_day,
            font=("Segoe UI", 10), justify="center", relief="flat", bd=1,
            highlightthickness=1, format="%02.0f"
        )
        self.spn_day.grid(row=1, column=0, sticky="w", pady=(2, 0))

        self.spn_month = tk.Spinbox(
            date_row, from_=1, to=12, width=4, textvariable=self.var_month,
            font=("Segoe UI", 10), justify="center", relief="flat", bd=1,
            highlightthickness=1, format="%02.0f"
        )
        self.spn_month.grid(row=1, column=1, sticky="w", padx=(6, 0), pady=(2, 0))

        self.spn_year = tk.Spinbox(
            date_row, from_=1900, to=2100, width=6, textvariable=self.var_year,
            font=("Segoe UI", 10), justify="center", relief="flat", bd=1,
            highlightthickness=1
        )
        self.spn_year.grid(row=1, column=2, sticky="w", padx=(6, 0), pady=(2, 0))

        self.chk_time = tk.Checkbutton(
            self.col1_frame,
            text="Thêm thời gian (giờ:phút)",
            variable=self.var_use_time,
            command=self._toggle_time_inputs,
            font=("Segoe UI", 9),
            bd=0,
            highlightthickness=0,
            cursor="hand2",
        )
        self.chk_time.pack(anchor="w", pady=(8, 2))

        self.time_row = tk.Frame(self.col1_frame, bd=0, highlightthickness=0)
        self.lbl_h = tk.Label(self.time_row, text="Giờ:", font=("Segoe UI", 9))
        self.lbl_h.pack(side=tk.LEFT)
        self.spn_hour = tk.Spinbox(
            self.time_row, from_=0, to=23, width=4, textvariable=self.var_hour,
            font=("Segoe UI", 9), justify="center", relief="flat", bd=1,
            highlightthickness=1, format="%02.0f"
        )
        self.spn_hour.pack(side=tk.LEFT, padx=(4, 6))
        self.lbl_min = tk.Label(self.time_row, text="Phút:", font=("Segoe UI", 9))
        self.lbl_min.pack(side=tk.LEFT)
        self.spn_minute = tk.Spinbox(
            self.time_row, from_=0, to=59, width=4, textvariable=self.var_minute,
            font=("Segoe UI", 9), justify="center", relief="flat", bd=1,
            highlightthickness=1, format="%02.0f"
        )
        self.spn_minute.pack(side=tk.LEFT, padx=(4, 0))

        # Column 2: Category (starts EMPTY) + Add/Remove buttons
        self.col2_frame = tk.Frame(self.form_frame, bd=0, highlightthickness=0)
        self.col2_frame.grid(row=1, column=1, sticky="new", padx=8, pady=2)

        self.cmb_category = ttk.Combobox(
            self.col2_frame,
            textvariable=self.var_category,
            values=self.categories,
            state="readonly",
            style="Glass.TCombobox",
            font=("Segoe UI", 10),
        )
        self.cmb_category.pack(fill=tk.X, pady=(14, 6))

        cat_btns = tk.Frame(self.col2_frame, bd=0, highlightthickness=0)
        cat_btns.pack(fill=tk.X)

        self.btn_add_cat = LiquidGlassButton(
            cat_btns, text="+ Thêm mục", command=self._add_category,
            width=96, height=30, variant="glass", font=("Segoe UI", 9, "bold"),
            theme=self.theme
        )
        self.btn_add_cat.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_del_cat = LiquidGlassButton(
            cat_btns, text="− Xóa mục", command=self._remove_category,
            width=92, height=30, variant="danger", font=("Segoe UI", 9, "bold"),
            theme=self.theme
        )
        self.btn_del_cat.pack(side=tk.LEFT)

        self.lbl_cat_hint = tk.Label(
            self.col2_frame,
            text="Mặc định chưa có mục nào — bấm + Thêm mục",
            font=("Segoe UI", 8),
            anchor="w",
            wraplength=220,
            justify="left",
        )
        self.lbl_cat_hint.pack(fill=tk.X, pady=(4, 0))

        # Column 3: Amount (signed)
        self.col3_frame = tk.Frame(self.form_frame, bd=0, highlightthickness=0)
        self.col3_frame.grid(row=1, column=2, sticky="new", padx=8, pady=2)

        self.ent_amount = tk.Entry(
            self.col3_frame,
            textvariable=self.var_amount,
            font=("Segoe UI", 11, "bold"),
            relief="flat",
            bd=4,
            highlightthickness=1,
        )
        self.ent_amount.pack(fill=tk.X, pady=(14, 6))

        self.lbl_amt_hint = tk.Label(
            self.col3_frame,
            text="VD: 1500000 hoặc -50000 (chi tiêu)",
            font=("Segoe UI", 8),
            anchor="w",
        )
        self.lbl_amt_hint.pack(fill=tk.X)

        # Column 4: Content / Note
        self.col4_frame = tk.Frame(self.form_frame, bd=0, highlightthickness=0)
        self.col4_frame.grid(row=1, column=3, sticky="new", padx=8, pady=2)

        self.ent_note = tk.Entry(
            self.col4_frame,
            textvariable=self.var_note,
            font=("Segoe UI", 10),
            relief="flat",
            bd=4,
            highlightthickness=1,
        )
        self.ent_note.pack(fill=tk.X, pady=(14, 6))

        self.lbl_note_hint = tk.Label(
            self.col4_frame,
            text="Mô tả ngắn gọn giao dịch",
            font=("Segoe UI", 8),
            anchor="w",
        )
        self.lbl_note_hint.pack(fill=tk.X)

        # Bottom row of Form Card: Create Statement button
        self.action_row = tk.Frame(self.form_frame, bd=0, highlightthickness=0)
        self.action_row.grid(row=2, column=0, columnspan=4, sticky="ew", padx=8, pady=(10, 4))

        self.lbl_form_status = tk.Label(
            self.action_row,
            text="Sau khi tạo sao kê: chỉ xóa trắng cột 3 và 4, giữ nguyên cột 1 và 2.",
            font=("Segoe UI", 8, "italic"),
            anchor="w",
        )
        self.lbl_form_status.pack(side=tk.LEFT, fill=tk.X, expand=True)

        self.btn_create = LiquidGlassButton(
            self.action_row,
            text="✦ Tạo sao kê",
            command=self._create_statement,
            width=164,
            height=38,
            variant="primary",
            font=("Segoe UI", 10, "bold"),
            theme=self.theme,
        )
        self.btn_create.pack(side=tk.RIGHT)

        self.win_form = self.bg_canvas.create_window(
            44, 108, window=self.form_frame, anchor="nw", width=self.APP_WIDTH - 88
        )

        # ---- Table Card Inner Container ----
        self.table_frame = tk.Frame(self.bg_canvas, bd=0, highlightthickness=0)

        tbl_top = tk.Frame(self.table_frame, bd=0, highlightthickness=0)
        tbl_top.pack(fill=tk.X, pady=(2, 8))

        self.lbl_table_title = tk.Label(
            tbl_top,
            text="Danh sách sao kê (tự sắp xếp theo ngày giờ)",
            font=("Segoe UI", 10, "bold"),
            anchor="w",
        )
        self.lbl_table_title.pack(side=tk.LEFT)

        self.btn_restore = LiquidGlassButton(
            tbl_top,
            text="↺ Khôi phục (0)",
            command=self._restore_deleted,
            width=136,
            height=32,
            variant="glass",
            font=("Segoe UI", 9, "bold"),
            theme=self.theme,
        )
        self.btn_restore.pack(side=tk.RIGHT, padx=(8, 0))
        self.btn_restore.set_enabled(False)

        self.btn_delete = LiquidGlassButton(
            tbl_top,
            text="✕ Xóa mục chọn",
            command=self._delete_selected,
            width=136,
            height=32,
            variant="danger",
            font=("Segoe UI", 9, "bold"),
            theme=self.theme,
        )
        self.btn_delete.pack(side=tk.RIGHT)

        # Treeview + scrollbar
        tree_wrap = tk.Frame(self.table_frame, bd=0, highlightthickness=0)
        tree_wrap.pack(fill=tk.BOTH, expand=True)

        columns = ("stt", "datetime", "category", "amount", "note")
        self.tree = ttk.Treeview(
            tree_wrap,
            columns=columns,
            show="headings",
            style="Glass.Treeview",
            selectmode="extended",
        )
        self.tree.heading("stt", text="STT", anchor="center")
        self.tree.heading("datetime", text="Ngày giờ", anchor="center")
        self.tree.heading("category", text="Phân loại", anchor="w")
        self.tree.heading("amount", text="Số tiền", anchor="e")
        self.tree.heading("note", text="Nội dung", anchor="w")

        self.tree.column("stt", width=56, minwidth=46, anchor="center", stretch=False)
        self.tree.column("datetime", width=150, minwidth=130, anchor="center", stretch=False)
        self.tree.column("category", width=180, minwidth=130, anchor="w", stretch=False)
        self.tree.column("amount", width=160, minwidth=120, anchor="e", stretch=False)
        self.tree.column("note", width=400, minwidth=180, anchor="w", stretch=True)

        self.scrollbar = ttk.Scrollbar(
            tree_wrap,
            orient="vertical",
            command=self.tree.yview,
            style="Glass.Vertical.TScrollbar",
        )
        self.tree.configure(yscrollcommand=self.scrollbar.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # Summary bar below table
        self.lbl_summary = tk.Label(
            self.table_frame,
            textvariable=self.var_summary,
            font=("Segoe UI", 9, "bold"),
            anchor="e",
        )
        self.lbl_summary.pack(fill=tk.X, pady=(6, 0))

        self.win_table = self.bg_canvas.create_window(
            44, 322, window=self.table_frame, anchor="nw",
            width=self.APP_WIDTH - 88, height=self.APP_HEIGHT - 360
        )

        # Keep container references for clean theming
        self._form_bg_widgets = [
            self.form_frame, self.col1_frame, date_row, self.time_row,
            self.col2_frame, cat_btns, self.col3_frame, self.col4_frame,
            self.action_row, self.chk_time,
        ]
        self._table_bg_widgets = [
            self.table_frame, tbl_top, tree_wrap,
        ]
        self._spinboxes = [
            self.spn_day, self.spn_month, self.spn_year,
            self.spn_hour, self.spn_minute,
        ]
        self._entries = [self.ent_amount, self.ent_note]
        self._muted_labels = [
            self.lbl_d, self.lbl_m, self.lbl_y, self.lbl_h, self.lbl_min,
            self.lbl_cat_hint, self.lbl_amt_hint, self.lbl_note_hint,
            self.lbl_form_status,
        ]

    # ------------------------------------------------------------------
    # Theme Switching & System Auto-Detection
    # ------------------------------------------------------------------

    def _set_theme_mode(self, mode: str) -> None:
        self.theme_mode = mode
        resolved = detect_system_theme() if mode == "system" else mode
        if resolved != self.active_theme_name:
            self._apply_theme(resolved)
        else:
            # Refresh segmented control backdrop
            self.theme_switch.apply_theme(self.theme, self._sky_color_at(32, max(self.bg_canvas.winfo_height(), self.APP_HEIGHT)))
            self._render_backdrop()

    def _watch_system_theme(self) -> None:
        if self._closing:
            return
        if self.theme_mode == "system":
            detected = detect_system_theme()
            if detected != self.active_theme_name:
                self._apply_theme(detected)
        self._sys_theme_job = self.root.after(2000, self._box_watch_system_theme)

    def _apply_theme(self, theme_name: str) -> None:
        self.active_theme_name = theme_name
        self.theme = THEMES[theme_name]
        t = self.theme
        self._update_ttk_styles()

        form_bg = self._card_surface_color(self.form_rect)
        table_bg = self._card_surface_color(self.table_rect)
        top_sky = self._sky_color_at(32, max(self.bg_canvas.winfo_height(), self.APP_HEIGHT))

        self.theme_switch.apply_theme(t, top_sky)

        # Form widgets
        for w in self._form_bg_widgets:
            w.configure(bg=form_bg)
        self.chk_time.configure(
            fg=t["text_fg"],
            activebackground=form_bg,
            activeforeground=t["accent"],
            selectcolor=t["entry_bg"],
        )
        for lbl in self.col_titles:
            lbl.configure(bg=form_bg, fg=t["text_fg"])
        for lbl in self._muted_labels:
            lbl.configure(bg=form_bg, fg=t["muted_fg"])

        for spn in self._spinboxes:
            spn.configure(
                bg=t["entry_bg"],
                fg=t["entry_fg"],
                insertbackground=t["entry_fg"],
                buttonbackground=t["table_head_bg"],
                highlightbackground=t["entry_border"],
                highlightcolor=t["entry_focus"],
            )
        for ent in self._entries:
            ent.configure(
                bg=t["entry_bg"],
                fg=t["entry_fg"],
                insertbackground=t["entry_fg"],
                highlightbackground=t["entry_border"],
                highlightcolor=t["entry_focus"],
            )

        self.btn_add_cat.apply_theme(t, form_bg)
        self.btn_del_cat.apply_theme(t, form_bg)
        self.btn_create.apply_theme(t, form_bg)

        # Table widgets
        for w in self._table_bg_widgets:
            w.configure(bg=table_bg)
        self.lbl_table_title.configure(bg=table_bg, fg=t["text_fg"])
        self.lbl_summary.configure(bg=table_bg, fg=t["text_fg"])
        self.btn_delete.apply_theme(t, table_bg)
        self.btn_restore.apply_theme(t, table_bg)

        # Row tags
        self.tree.tag_configure("even", background=t["table_bg"], foreground=t["table_fg"])
        self.tree.tag_configure("odd", background=t["table_alt"], foreground=t["table_fg"])
        self.tree.tag_configure("pos_even", background=t["table_bg"], foreground=t["positive"])
        self.tree.tag_configure("pos_odd", background=t["table_alt"], foreground=t["positive"])
        self.tree.tag_configure("neg_even", background=t["table_bg"], foreground=t["negative"])
        self.tree.tag_configure("neg_odd", background=t["table_alt"], foreground=t["negative"])

        self._render_backdrop()

    # ------------------------------------------------------------------
    # Liquid Glass Backdrop Rendering (Sky + Sun/Clouds OR Moon/Stars)
    # ------------------------------------------------------------------

    def _draw_sky_gradient(self, w: int, h: int) -> None:
        step = 6
        for y in range(0, h, step):
            col = self._sky_color_at(y, h)
            self.bg_canvas.create_rectangle(
                0, y, w, y + step + 1, fill=col, outline="", tags="sky"
            )

    def _draw_sun_and_clouds(self, w: int, h: int) -> None:
        t = self.theme
        # Sun fixed at top-right corner
        sx = w - 82
        sy = 54
        pulse = 1.0 + 0.05 * (1 if (self._anim_tick // 20) % 2 == 0 else -1)
        sky_here = self._sky_color_at(sy, h)

        # Outer halo rings
        for rad, alpha in [(56 * pulse, 0.16), (42 * pulse, 0.28), (31, 0.45)]:
            col = blend_color(sky_here, t["sun_outer"], alpha)
            self.bg_canvas.create_oval(
                sx - rad, sy - rad, sx + rad, sy + rad,
                fill=col, outline="", tags="celestial"
            )
        # Main sun disc
        self.bg_canvas.create_oval(
            sx - 24, sy - 24, sx + 24, sy + 24,
            fill=t["sun_inner"], outline="", tags="celestial"
        )
        self.bg_canvas.create_oval(
            sx - 18, sy - 18, sx + 18, sy + 18,
            fill=t["sun_core"], outline="", tags="celestial"
        )

        # Floating clouds
        for c in self.clouds:
            cx, cy, s = c["x"], c["y"], c["scale"]
            # Shadow puff
            puffs = [
                (-30 * s, 4 * s, 20 * s, 14 * s),
                (-10 * s, -8 * s, 26 * s, 18 * s),
                (16 * s, -4 * s, 22 * s, 16 * s),
                (34 * s, 6 * s, 16 * s, 12 * s),
            ]
            for ox, oy, rx, ry in puffs:
                self.bg_canvas.create_oval(
                    cx + ox - rx, cy + oy - ry + 3 * s,
                    cx + ox + rx, cy + oy + ry + 3 * s,
                    fill=t["cloud_bottom"], outline="", tags="celestial"
                )
            for ox, oy, rx, ry in puffs:
                self.bg_canvas.create_oval(
                    cx + ox - rx, cy + oy - ry,
                    cx + ox + rx, cy + oy + ry,
                    fill=t["cloud_top"], outline="", tags="celestial"
                )

    def _draw_moon_and_stars(self, w: int, h: int) -> None:
        t = self.theme
        # Twinkling stars across the sky
        for st in self.stars:
            x = st["rx"] * w
            y = st["ry"] * h
            r = st["r"]
            twinkle = (self._anim_tick * 0.14 + st["phase"]) % 6.283
            bright = 0.45 + 0.55 * (0.5 + 0.5 * (1.0 if twinkle < 3.14 else -1.0) * abs((twinkle % 3.14) - 1.57) / 1.57)
            col = blend_color(self._sky_color_at(y, h), t[st["ck"]], bright)
            self.bg_canvas.create_oval(
                x - r, y - r, x + r, y + r,
                fill=col, outline="", tags="celestial"
            )

        # Moon replaces sun at top-right corner
        mx = w - 82
        my = 54
        sky_here = self._sky_color_at(my, h)
        for rad, alpha in [(52, 0.22), (38, 0.36)]:
            col = blend_color(sky_here, t["moon_glow"], alpha)
            self.bg_canvas.create_oval(
                mx - rad, my - rad, mx + rad, my + rad,
                fill=col, outline="", tags="celestial"
            )
        # Crescent moon body
        self.bg_canvas.create_oval(
            mx - 24, my - 24, mx + 24, my + 24,
            fill=t["moon_core"], outline="", tags="celestial"
        )
        # Subtle crater details
        self.bg_canvas.create_oval(
            mx - 12, my + 2, mx - 5, my + 9,
            fill=t["moon_crater"], outline="", tags="celestial"
        )
        self.bg_canvas.create_oval(
            mx + 2, my + 8, mx + 7, my + 13,
            fill=t["moon_crater"], outline="", tags="celestial"
        )
        # Cutout for crescent look
        self.bg_canvas.create_oval(
            mx - 10, my - 30, mx + 30, my + 10,
            fill=blend_color(sky_here, t["moon_glow"], 0.36),
            outline="", tags="celestial"
        )

    def _draw_liquid_glass_panel(
        self, rect: Tuple[float, float, float, float], h: int, radius: float = 22
    ) -> None:
        """
        Render a Liquid-Glass-inspired panel using layered Tkinter shapes:
        1. Soft elevation shadow
        2. Frosted translucent glass body blended against sky behind card
        3. Subtle SDF-like bevel compression rings
        4. Opposing chromatic dispersion edge fringes (cyan / rose-violet)
        5. Cursor-reactive directional specular highlight along the top rim
        """
        x1, y1, x2, y2 = rect
        t = self.theme
        sky_mid = self._sky_color_at((y1 + y2) / 2.0, h)
        fill_col = blend_color(sky_mid, t["glass_tint"], t["glass_alpha"])

        # 1. Soft shadow
        for offset, alpha in [(8, 0.08), (4, 0.14)]:
            s_col = blend_color(self._sky_color_at(y2, h), t["glass_shadow"], alpha)
            draw_rounded_rect(
                self.bg_canvas,
                x1 + offset * 0.4, y1 + offset,
                x2 + offset * 0.4, y2 + offset,
                radius, fill=s_col, outline="", tags="glass"
            )

        # 2. Chromatic dispersion micro-rims (inspired by QWEA0/Liquid-Glass-Android)
        disp_a = blend_color(fill_col, t["glass_disp_a"], 0.42)
        disp_b = blend_color(fill_col, t["glass_disp_b"], 0.36)
        draw_rounded_rect(
            self.bg_canvas, x1 - 1, y1 - 1, x2 - 0.5, y2 - 0.5, radius,
            fill="", outline=disp_a, width=1.5, tags="glass"
        )
        draw_rounded_rect(
            self.bg_canvas, x1 + 0.5, y1 + 0.5, x2 + 1, y2 + 1, radius,
            fill="", outline=disp_b, width=1.5, tags="glass"
        )

        # 3. Main glass surface
        draw_rounded_rect(
            self.bg_canvas, x1, y1, x2, y2, radius,
            fill=fill_col, outline=t["glass_rim_bevel"], width=1.5, tags="glass"
        )

        # 4. Inner SDF compression bevel ring
        inner_rim = blend_color(fill_col, t["glass_rim_outer"], 0.72)
        draw_rounded_rect(
            self.bg_canvas, x1 + 2.5, y1 + 2.5, x2 - 2.5, y2 - 2.5, radius - 2.5,
            fill="", outline=inner_rim, width=1, tags="glass"
        )

        # 5. Dynamic cursor-tracking specular sheen along top edge
        cx = max(x1 + 56, min(x2 - 56, self._cursor_x))
        spec_w = 110
        self.bg_canvas.create_line(
            cx - spec_w, y1 + 2, cx + spec_w, y1 + 2,
            fill=t["glass_highlight"], width=2.2, capstyle=tk.ROUND, tags="glass"
        )

    def _render_backdrop(self) -> None:
        w = max(self.bg_canvas.winfo_width(), self.APP_WIDTH)
        h = max(self.bg_canvas.winfo_height(), self.APP_HEIGHT)
        self.bg_canvas.delete("sky")
        self.bg_canvas.delete("celestial")
        self.bg_canvas.delete("header_text")
        self.bg_canvas.delete("glass")

        self._draw_sky_gradient(w, h)
        if self.active_theme_name == "light":
            self._draw_sun_and_clouds(w, h)
        else:
            self._draw_moon_and_stars(w, h)

        # Header Title beside Theme switcher
        self.bg_canvas.create_text(
            326, 29,
            text="Hỗ Trợ Sao Kê",
            fill=self.theme["title_fg"],
            font=("Segoe UI", 16, "bold"),
            anchor="w",
            tags="header_text",
        )
        self.bg_canvas.create_text(
            326, 51,
            text="Giao diện Liquid Glass  •  Tự sắp xếp theo ngày giờ",
            fill=self.theme["subtitle_fg"],
            font=("Segoe UI", 9),
            anchor="w",
            tags="header_text",
        )

        # Draw glass cards behind the Tk widget windows
        self._draw_liquid_glass_panel(self.form_rect, h, radius=22)
        self._draw_liquid_glass_panel(self.table_rect, h, radius=22)

        # Layer ordering: sky -> celestial -> header_text -> glass -> widget windows
        self.bg_canvas.tag_lower("glass")
        self.bg_canvas.tag_lower("header_text")
        self.bg_canvas.tag_lower("celestial")
        self.bg_canvas.tag_lower("sky")

    def _animate_sky(self) -> None:
        if self._closing:
            return
        w = max(self.bg_canvas.winfo_width(), self.APP_WIDTH)
        h = max(self.bg_canvas.winfo_height(), self.APP_HEIGHT)
        self._anim_tick += 1

        if self.active_theme_name == "light":
            for c in self.clouds:
                c["x"] += c["speed"]
                if c["x"] - 65 * c["scale"] > w:
                    c["x"] = -70 * c["scale"]

        self.bg_canvas.delete("celestial")
        if self.active_theme_name == "light":
            self._draw_sun_and_clouds(w, h)
        else:
            self._draw_moon_and_stars(w, h)
        self.bg_canvas.tag_lower("celestial")
        self.bg_canvas.tag_raise("celestial", "sky")

        self._anim_job = self.root.after(45, self._animate_sky)

    def _on_mouse_move(self, event) -> None:
        # Gently update specular highlight position when moving over window
        dx = abs(event.x_root - self.root.winfo_rootx() - self._cursor_x)
        if dx > 28:
            self._cursor_x = event.x_root - self.root.winfo_rootx()
            self._cursor_y = event.y_root - self.root.winfo_rooty()
            self.bg_canvas.delete("glass")
            h = max(self.bg_canvas.winfo_height(), self.APP_HEIGHT)
            self._draw_liquid_glass_panel(self.form_rect, h, radius=22)
            self._draw_liquid_glass_panel(self.table_rect, h, radius=22)
            self.bg_canvas.tag_lower("glass")
            self.bg_canvas.tag_raise("glass", "header_text")

    def _on_resize(self, event) -> None:
        w = max(event.width, self.MIN_WIDTH)
        h = max(event.height, self.MIN_HEIGHT)
        pad_x = 24
        form_top = 82
        form_h = 198 if self.var_use_time.get() else 182
        self.form_rect = (pad_x, form_top, w - pad_x, form_top + form_h)
        table_top = form_top + form_h + 18
        self.table_rect = (pad_x, table_top, w - pad_x, h - 20)

        self.bg_canvas.coords(self.win_form, pad_x + 16, form_top + 12)
        self.bg_canvas.itemconfigure(self.win_form, width=w - 2 * pad_x - 32)

        self.bg_canvas.coords(self.win_table, pad_x + 16, table_top + 12)
        self.bg_canvas.itemconfigure(
            self.win_table,
            width=w - 2 * pad_x - 32,
            height=max(160, h - 20 - table_top - 24),
        )
        self._apply_theme(self.active_theme_name)

    # ------------------------------------------------------------------
    # Core Actions (Categories, Time Toggle, Create, Delete, Restore)
    # ------------------------------------------------------------------

    def _toggle_time_inputs(self) -> None:
        if self.var_use_time.get():
            self.time_row.pack(anchor="w", pady=(2, 0))
        else:
            self.time_row.pack_forget()
        # Resize form card nicely
        w = max(self.bg_canvas.winfo_width(), self.MIN_WIDTH)
        h = max(self.bg_canvas.winfo_height(), self.MIN_HEIGHT)
        fake_evt = type("E", (), {"width": w, "height": h})()
        self._on_resize(fake_evt)

    def _add_category(self) -> None:
        new_cat = simpledialog.askstring(
            "Thêm phân loại",
            "Nhập tên mục phân loại giao dịch mới:",
            parent=self.root,
        )
        if not new_cat:
            return
        name = new_cat.strip()
        if not name:
            return
        if name in self.categories:
            messagebox.showinfo(
                "Đã tồn tại", f"Mục '{name}' đã có trong danh sách.", parent=self.root
            )
            self.var_category.set(name)
            return
        self.categories.append(name)
        self.cmb_category.configure(values=self.categories)
        self.var_category.set(name)
        self.lbl_cat_hint.configure(text=f"Hiện có {len(self.categories)} mục phân loại.")

    def _remove_category(self) -> None:
        selected = self.var_category.get().strip()
        if not self.categories:
            messagebox.showinfo(
                "Danh sách trống", "Hiện chưa có mục phân loại nào để xóa.", parent=self.root
            )
            return
        if not selected or selected not in self.categories:
            messagebox.showwarning(
                "Chưa chọn mục", "Vui lòng chọn mục cần xóa ở danh sách.", parent=self.root
            )
            return
        if not messagebox.askyesno(
            "Xác nhận xóa",
            f"Bạn có muốn xóa mục phân loại '{selected}' không?",
            parent=self.root,
        ):
            return
        self.categories.remove(selected)
        self.cmb_category.configure(values=self.categories)
        if self.categories:
            self.var_category.set(self.categories[0])
            self.lbl_cat_hint.configure(text=f"Hiện có {len(self.categories)} mục phân loại.")
        else:
            self.var_category.set("")
            self.lbl_cat_hint.configure(text="Mặc định chưa có mục nào — bấm + Thêm mục")

    def _on_enter_key(self, event) -> None:
        # Allow quick submission when typing in amount or note fields
        if self.root.focus_get() in (self.ent_amount, self.ent_note):
            self._create_statement()

    def _read_datetime(self) -> Tuple[datetime, bool]:
        try:
            d = int(self.var_day.get().strip())
            m = int(self.var_month.get().strip())
            y = int(self.var_year.get().strip())
        except ValueError:
            raise ValueError("Ngày, tháng, năm phải là số nguyên.")
        if y < 1900 or y > 2100:
            raise ValueError("Năm phải nằm trong khoảng 1900 – 2100.")
        if m < 1 or m > 12:
            raise ValueError("Tháng phải nằm trong khoảng 1 – 12.")
        max_day = calendar.monthrange(y, m)[1]
        if d < 1 or d > max_day:
            raise ValueError(f"Tháng {m:02d}/{y} chỉ có {max_day} ngày.")

        use_time = bool(self.var_use_time.get())
        if use_time:
            try:
                hr = int(self.var_hour.get().strip())
                mn = int(self.var_minute.get().strip())
            except ValueError:
                raise ValueError("Giờ và phút phải là số nguyên.")
            if hr < 0 or hr > 23:
                raise ValueError("Giờ phải nằm trong khoảng 0 – 23.")
            if mn < 0 or mn > 59:
                raise ValueError("Phút phải nằm trong khoảng 0 – 59.")
            return datetime(y, m, d, hr, mn), True
        return datetime(y, m, d), False

    def _create_statement(self) -> None:
        # 1. Validate date & optional time
        try:
            dt, has_time = self._read_datetime()
        except ValueError as err:
            messagebox.showwarning("Ngày giờ không hợp lệ", str(err), parent=self.root)
            return

        # 2. Validate category (must be added and selected by user)
        category = self.var_category.get().strip()
        if not category:
            messagebox.showwarning(
                "Chưa có phân loại",
                "Vui lòng bấm '+ Thêm mục' ở Cột 2 và chọn phân loại giao dịch.",
                parent=self.root,
            )
            return

        # 3. Validate amount (negative allowed)
        try:
            amount = parse_amount(self.var_amount.get())
        except ValueError as err:
            messagebox.showwarning("Số tiền không hợp lệ", str(err), parent=self.root)
            self.ent_amount.focus_set()
            return

        # 4. Content / note
        note = self.var_note.get().strip()

        tx = Transaction(
            tx_id=self._next_tx_id,
            date_part=dt,
            has_time=has_time,
            category=category,
            amount=amount,
            note=note,
        )
        self._next_tx_id += 1
        self.transactions.append(tx)
        self._refresh_table()

        # Reset ONLY columns 3 (amount) & 4 (note); keep columns 1 & 2 intact!
        self.var_amount.set("")
        self.var_note.set("")
        self.ent_amount.focus_set()

    def _delete_selected(self) -> None:
        selected_iids = self.tree.selection()
        if not selected_iids:
            messagebox.showinfo(
                "Chưa chọn dòng", "Vui lòng chọn ít nhất một giao dịch trong bảng để xóa.", parent=self.root
            )
            return
        ids_to_delete = {int(iid) for iid in selected_iids}
        remaining: List[Transaction] = []
        removed_now: List[Transaction] = []
        for tx in self.transactions:
            if tx.tx_id in ids_to_delete:
                removed_now.append(tx)
            else:
                remaining.append(tx)
        self.transactions = remaining
        # Push to restore stack (LIFO)
        for tx in removed_now:
            self.deleted_stack.append(tx)
        self._refresh_table()

    def _restore_deleted(self) -> None:
        if not self.deleted_stack:
            return
        tx = self.deleted_stack.pop()
        self.transactions.append(tx)
        self._refresh_table()
        # Highlight restored row
        iid = str(tx.tx_id)
        if self.tree.exists(iid):
            self.tree.selection_set(iid)
            self.tree.see(iid)

    def _refresh_table(self) -> None:
        # Sort automatically by date/time (no time -> sorted at 00:00 of that date)
        self.transactions.sort(key=lambda tx: tx.sort_key)

        for item in self.tree.get_children():
            self.tree.delete(item)

        total_in = 0.0
        total_out = 0.0
        for idx, tx in enumerate(self.transactions, start=1):
            if tx.amount >= 0:
                total_in += tx.amount
                tag = "pos_even" if idx % 2 == 0 else "pos_odd"
                amt_text = f"+{format_amount(tx.amount)}" if tx.amount > 0 else "0"
            else:
                total_out += tx.amount
                tag = "neg_even" if idx % 2 == 0 else "neg_odd"
                amt_text = format_amount(tx.amount)

            self.tree.insert(
                "",
                tk.END,
                iid=str(tx.tx_id),
                values=(
                    idx,
                    tx.format_datetime(),
                    tx.category,
                    amt_text,
                    tx.note,
                ),
                tags=(tag,),
            )

        balance = total_in + total_out
        self.var_summary.set(
            f"{len(self.transactions)} giao dịch   |   "
            f"Tổng thu: +{format_amount(total_in)}   |   "
            f"Tổng chi: {format_amount(total_out)}   |   "
            f"Số dư: {format_amount(balance)}"
        )

        # Update restore button count & state
        n_del = len(self.deleted_stack)
        self.btn_restore.set_text(f"↺ Khôi phục ({n_del})")
        self.btn_restore.set_enabled(n_del > 0)

    def _on_close(self) -> None:
        self._closing = True
        if self._anim_job is not None:
            self.root.after_cancel(self._anim_job)
        if self._sys_theme_job is not None:
            self.root.after_cancel(self._sys_theme_job)
        self.root.destroy()


def main() -> None:
    enable_windows_dpi_awareness()
    root = tk.Tk()
    StatementApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
