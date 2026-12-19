# -*- coding: utf-8 -*-
"""
Hỗ Trợ Sao Kê — Windows Desktop (PyQt5, Liquid Glass UI)
Chạy: python main.py
Build .exe (PyInstaller):
  pyinstaller --onefile --windowed --icon="icon-cho-app-sao-kê.ico" --add-data "icon-cho-app-sao-kê.ico;." main.py
"""

from __future__ import annotations

import calendar
import ctypes
import math
import os
import platform
import re
import sys
from dataclasses import dataclass
from datetime import datetime
from typing import List, Optional, Tuple

from PyQt5.QtCore import QPointF, QRectF, Qt, QTimer, pyqtSignal
from PyQt5.QtGui import (
    QBrush,
    QColor,
    QCursor,
    QFont,
    QIcon,
    QLinearGradient,
    QPainter,
    QPainterPath,
    QPen,
    QRadialGradient,
)
from PyQt5.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QCheckBox,
    QComboBox,
    QGridLayout,
    QHBoxLayout,
    QHeaderView,
    QInputDialog,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QSizePolicy,
    QSpinBox,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)


# ---------------------------------------------------------------------------
# Resource & System Helpers
# ---------------------------------------------------------------------------

ICON_FILENAME = "icon-cho-app-sao-kê.ico"


def resource_path(relative_path: str) -> str:
    """Resolve resource path for both source run and PyInstaller --onefile."""
    base_dir = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base_dir, relative_path)


def set_windows_app_id() -> None:
    if platform.system() == "Windows":
        try:
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(
                "SaoKe.LiquidGlass.App.1"
            )
        except Exception:
            pass


def detect_system_theme() -> str:
    """Return 'light' or 'dark' based on host OS appearance setting."""
    sys_name = platform.system()
    if sys_name == "Windows":
        try:
            import winreg

            key_path = r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize"
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key_path) as key:
                value, _ = winreg.QueryValueEx(key, "AppsUseLightTheme")
                return "light" if value == 1 else "dark"
        except Exception:
            return "light"
    if sys_name == "Darwin":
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


# ---------------------------------------------------------------------------
# Theme Palettes (Light / Dark)
# ---------------------------------------------------------------------------

THEMES = {
    "light": {
        "name": "light",
        "sky_top": "#4FA8F6",
        "sky_mid": "#9AD4FC",
        "sky_bottom": "#E6F4FF",
        "title_fg": "#0D243C",
        "text_fg": "#0F2640",
        "muted_fg": "#476988",
        # Glass surface & optical rim tokens (Liquid Glass inspired)
        "glass_top": (255, 255, 255, 178),
        "glass_bottom": (232, 245, 255, 152),
        "glass_shadow": (30, 80, 130, 42),
        "glass_rim_outer": (255, 255, 255, 225),
        "glass_rim_inner": (255, 255, 255, 120),
        "disp_a": (103, 232, 249, 130),  # cyan fringe
        "disp_b": (249, 168, 212, 105),  # rose fringe
        "specular": (255, 255, 255, 235),
        # Controls
        "input_bg": "rgba(255, 255, 255, 210)",
        "input_fg": "#0F2640",
        "input_border": "rgba(120, 176, 224, 180)",
        "input_focus": "#0A7EFF",
        "accent": "#007AFF",
        "accent_hover": "#2A93FF",
        "accent_press": "#005EC4",
        "danger": "#E11D48",
        "danger_bg": "rgba(255, 228, 233, 200)",
        "positive": "#047857",
        "negative": "#BE123C",
        # Segmented control
        "seg_track": (190, 223, 248, 165),
        "seg_rim": (255, 255, 255, 190),
        "seg_droplet": (255, 255, 255, 242),
        "seg_active_fg": "#0A2A4A",
        "seg_fg": "#2C5579",
        # Table
        "table_bg": "rgba(248, 252, 255, 175)",
        "table_alt": "rgba(230, 243, 255, 155)",
        "table_head_bg": "rgba(212, 234, 252, 210)",
        "table_head_fg": "#0B2C4D",
        "table_grid": "rgba(170, 208, 240, 120)",
        "table_sel": "rgba(10, 126, 255, 215)",
        "scroll_handle": "rgba(110, 165, 215, 155)",
        # Sky objects
        "sun_core": "#FFF7C2",
        "sun_inner": "#FFD24C",
        "sun_outer": "#FFAE2B",
        "cloud_top": (255, 255, 255, 240),
        "cloud_bottom": (214, 236, 255, 220),
    },
    "dark": {
        "name": "dark",
        "sky_top": "#060D21",
        "sky_mid": "#101C3D",
        "sky_bottom": "#1C2F57",
        "title_fg": "#F1F5FF",
        "text_fg": "#EEF3FF",
        "muted_fg": "#9AB0D6",
        # Glass surface & optical rim tokens
        "glass_top": (32, 50, 92, 162),
        "glass_bottom": (16, 27, 56, 146),
        "glass_shadow": (2, 6, 18, 120),
        "glass_rim_outer": (160, 196, 255, 130),
        "glass_rim_inner": (255, 255, 255, 48),
        "disp_a": (34, 211, 238, 115),   # cyan fringe
        "disp_b": (192, 132, 252, 110),  # violet fringe
        "specular": (226, 236, 255, 200),
        # Controls
        "input_bg": "rgba(15, 26, 52, 205)",
        "input_fg": "#F1F5FF",
        "input_border": "rgba(96, 132, 196, 130)",
        "input_focus": "#60A5FA",
        "accent": "#3B82F6",
        "accent_hover": "#60A5FA",
        "accent_press": "#2563EB",
        "danger": "#FB7185",
        "danger_bg": "rgba(70, 28, 48, 190)",
        "positive": "#34D399",
        "negative": "#FB7185",
        # Segmented control
        "seg_track": (20, 34, 68, 180),
        "seg_rim": (130, 168, 235, 110),
        "seg_droplet": (54, 86, 150, 228),
        "seg_active_fg": "#FFFFFF",
        "seg_fg": "#9AB0D6",
        # Table
        "table_bg": "rgba(16, 27, 55, 165)",
        "table_alt": "rgba(24, 39, 76, 150)",
        "table_head_bg": "rgba(32, 51, 96, 210)",
        "table_head_fg": "#DCE8FF",
        "table_grid": "rgba(62, 92, 148, 105)",
        "table_sel": "rgba(59, 130, 246, 215)",
        "scroll_handle": "rgba(100, 138, 210, 135)",
        # Sky objects
        "moon_core": "#F8FAFC",
        "moon_crater": "#CBD5E1",
        "moon_glow": (88, 126, 206, 95),
        "star_colors": ["#FFFFFF", "#BFDBFE", "#FDE68A"],
    },
}


# ---------------------------------------------------------------------------
# Data Model & Parsing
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
    s = raw.strip().replace(" ", "").replace("₫", "").replace("đ", "").replace("VND", "")
    if not s:
        raise ValueError("Vui lòng nhập số tiền.")
    sign = -1.0 if s.startswith("-") else 1.0
    if s[0] in "+-":
        s = s[1:]
    if not s:
        raise ValueError("Số tiền không hợp lệ.")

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
            s = "".join(parts)

    if not re.fullmatch(r"\d+(\.\d+)?", s):
        raise ValueError("Số tiền không hợp lệ.")
    return sign * float(s)


def format_amount(amount: float) -> str:
    if abs(amount - round(amount)) < 1e-9:
        return f"{int(round(amount)):,}"
    return f"{amount:,.2f}"


# ---------------------------------------------------------------------------
# Custom Liquid Glass Widgets (QPainter)
# ---------------------------------------------------------------------------

class LiquidGlassCard(QWidget):
    """Translucent frosted glass panel with SDF-like bevel, dispersion rims & cursor sheen."""

    def __init__(self, parent: Optional[QWidget] = None, radius: int = 22):
        super().__init__(parent)
        self.radius = radius
        self.theme = THEMES["light"]
        self._cursor_x = 180.0
        self.setAttribute(Qt.WA_TranslucentBackground, True)

    def apply_theme(self, theme: dict) -> None:
        self.theme = theme
        self.update()

    def set_global_cursor(self, global_pos: QPointF) -> None:
        pt = global_pos.toPoint() if hasattr(global_pos, "toPoint") else global_pos
        local = self.mapFromGlobal(pt)
        if abs(local.x() - self._cursor_x) > 12:
            self._cursor_x = float(local.x())
            self.update()

    def paintEvent(self, event) -> None:
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing, True)
        t = self.theme
        rect = QRectF(4, 3, self.width() - 8, self.height() - 10)
        r = float(self.radius)

        # 1. Soft elevation shadow
        for offset, alpha_scale in [(6, 0.55), (3, 0.9)]:
            sh = rect.translated(0, offset)
            c = QColor(*t["glass_shadow"])
            c.setAlpha(int(c.alpha() * alpha_scale))
            p.setPen(Qt.NoPen)
            p.setBrush(c)
            p.drawRoundedRect(sh, r, r)

        # 2. Frosted translucent glass gradient fill
        grad = QLinearGradient(rect.topLeft(), rect.bottomLeft())
        grad.setColorAt(0.0, QColor(*t["glass_top"]))
        grad.setColorAt(1.0, QColor(*t["glass_bottom"]))
        p.setBrush(grad)
        p.setPen(Qt.NoPen)
        p.drawRoundedRect(rect, r, r)

        # 3. Chromatic dispersion edge fringes (opposing cyan / rose-violet)
        p.setBrush(Qt.NoBrush)
        p.setPen(QPen(QColor(*t["disp_a"]), 1.4))
        p.drawRoundedRect(rect.adjusted(-0.8, -0.8, 0.0, 0.0), r, r)
        p.setPen(QPen(QColor(*t["disp_b"]), 1.4))
        p.drawRoundedRect(rect.adjusted(0.0, 0.0, 0.8, 0.8), r, r)

        # 4. Outer & inner SDF-style bevel rings
        p.setPen(QPen(QColor(*t["glass_rim_outer"]), 1.4))
        p.drawRoundedRect(rect, r, r)
        p.setPen(QPen(QColor(*t["glass_rim_inner"]), 1.0))
        p.drawRoundedRect(rect.adjusted(2.0, 2.0, -2.0, -2.0), max(2.0, r - 2.0), max(2.0, r - 2.0))

        # 5. Cursor-reactive specular highlight along top rim
        cx = max(rect.left() + 70.0, min(rect.right() - 70.0, self._cursor_x))
        spec_w = 130.0
        spec_grad = QLinearGradient(cx - spec_w, rect.top(), cx + spec_w, rect.top())
        sc = QColor(*t["specular"])
        sc0 = QColor(sc.red(), sc.green(), sc.blue(), 0)
        spec_grad.setColorAt(0.0, sc0)
        spec_grad.setColorAt(0.5, sc)
        spec_grad.setColorAt(1.0, sc0)
        p.setPen(QPen(QBrush(spec_grad), 2.4, Qt.SolidLine, Qt.RoundCap))
        p.drawLine(QPointF(cx - spec_w, rect.top() + 1.5), QPointF(cx + spec_w, rect.top() + 1.5))
        p.end()


class LiquidThemeSegmented(QWidget):
    """Animated sliding glass droplet segmented switch (Light / Dark / System)."""

    mode_changed = pyqtSignal(str)
    OPTIONS = [("light", "☀ Sáng"), ("dark", "☾ Tối"), ("system", "⚙ Hệ thống")]

    def __init__(self, initial_mode: str = "system", parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setFixedSize(286, 38)
        self.setCursor(Qt.PointingHandCursor)
        self.theme = THEMES["light"]
        self.mode = initial_mode
        self._target_idx = self._mode_to_idx(initial_mode)
        self._pos = float(self._target_idx)

        self._timer = QTimer(self)
        self._timer.setInterval(16)
        self._timer.timeout.connect(self._step_anim)

    def _mode_to_idx(self, mode: str) -> int:
        for i, (k, _) in enumerate(self.OPTIONS):
            if k == mode:
                return i
        return 2

    def apply_theme(self, theme: dict) -> None:
        self.theme = theme
        self.update()

    def mousePressEvent(self, event) -> None:
        if event.button() != Qt.LeftButton:
            return
        seg_w = (self.width() - 8) / len(self.OPTIONS)
        idx = int(max(0, min(len(self.OPTIONS) - 1, (event.x() - 4) // seg_w)))
        new_mode = self.OPTIONS[idx][0]
        self._target_idx = idx
        self._timer.start()
        if new_mode != self.mode:
            self.mode = new_mode
            self.mode_changed.emit(new_mode)

    def _step_anim(self) -> None:
        diff = self._target_idx - self._pos
        if abs(diff) < 0.015:
            self._pos = float(self._target_idx)
            self._timer.stop()
        else:
            self._pos += diff * 0.30
        self.update()

    def paintEvent(self, event) -> None:
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing, True)
        t = self.theme
        outer = QRectF(1, 1, self.width() - 2, self.height() - 2)
        r = outer.height() / 2.0

        # Track
        p.setBrush(QColor(*t["seg_track"]))
        p.setPen(QPen(QColor(*t["seg_rim"]), 1.2))
        p.drawRoundedRect(outer, r, r)

        # Sliding glass droplet
        seg_w = (self.width() - 8) / len(self.OPTIONS)
        dx = 4.0 + self._pos * seg_w
        droplet = QRectF(dx, 4.0, seg_w, self.height() - 8.0)
        p.setBrush(QColor(*t["seg_droplet"]))
        p.setPen(QPen(QColor(*t["glass_rim_outer"]), 1.0))
        p.drawRoundedRect(droplet, droplet.height() / 2.0, droplet.height() / 2.0)

        # Droplet top sheen
        p.setPen(QPen(QColor(255, 255, 255, 165), 1.4, Qt.SolidLine, Qt.RoundCap))
        p.drawLine(
            QPointF(droplet.left() + 14, droplet.top() + 2.2),
            QPointF(droplet.right() - 14, droplet.top() + 2.2),
        )

        # Labels
        for i, (_, label) in enumerate(self.OPTIONS):
            rect = QRectF(4.0 + i * seg_w, 0, seg_w, self.height())
            active = i == self._target_idx
            font = QFont("Segoe UI", 9, QFont.Bold if active else QFont.Normal)
            p.setFont(font)
            p.setPen(QColor(t["seg_active_fg"] if active else t["seg_fg"]))
            p.drawText(rect, Qt.AlignCenter, label)
        p.end()


class SkyBackdrop(QWidget):
    """Animated sky gradient canvas with Sun+Clouds (light) or Moon+Stars (dark)."""

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.theme = THEMES["light"]
        self._tick = 0
        self.clouds = [
            {"x": 110.0, "y": 54.0, "s": 1.0, "v": 0.42},
            {"x": 420.0, "y": 90.0, "s": 0.78, "v": 0.28},
            {"x": 690.0, "y": 48.0, "s": 0.92, "v": 0.34},
            {"x": 910.0, "y": 112.0, "s": 0.65, "v": 0.24},
        ]
        self.stars = self._init_stars()

        self._timer = QTimer(self)
        self._timer.setInterval(40)
        self._timer.timeout.connect(self._advance)
        self._timer.start()

    def _init_stars(self) -> List[dict]:
        stars = []
        seed = 42197
        for i in range(60):
            seed = (seed * 1103515245 + 12345) & 0x7FFFFFFF
            rx = (seed % 1000) / 1000.0
            seed = (seed * 1103515245 + 12345) & 0x7FFFFFFF
            ry = (seed % 1000) / 1000.0 * 0.68
            seed = (seed * 1103515245 + 12345) & 0x7FFFFFFF
            r = 1.0 + (seed % 3) * 0.7
            stars.append({"rx": rx, "ry": ry, "r": r, "phase": i * 0.57, "ci": i % 3})
        return stars

    def apply_theme(self, theme: dict) -> None:
        self.theme = theme
        self.update()

    def _advance(self) -> None:
        self._tick += 1
        w = max(self.width(), 960)
        if self.theme["name"] == "light":
            for c in self.clouds:
                c["x"] += c["v"]
                if c["x"] - 80 * c["s"] > w:
                    c["x"] = -90 * c["s"]
        self.update()

    def paintEvent(self, event) -> None:
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing, True)
        w, h = self.width(), self.height()
        t = self.theme

        # Smooth vertical sky gradient
        grad = QLinearGradient(0, 0, 0, h)
        grad.setColorAt(0.0, QColor(t["sky_top"]))
        grad.setColorAt(0.52, QColor(t["sky_mid"]))
        grad.setColorAt(1.0, QColor(t["sky_bottom"]))
        p.fillRect(self.rect(), grad)

        if t["name"] == "light":
            self._paint_sun_and_clouds(p, w, h, t)
        else:
            self._paint_moon_and_stars(p, w, h, t)
        p.end()

    def _paint_sun_and_clouds(self, p: QPainter, w: int, h: int, t: dict) -> None:
        sx, sy = float(w - 78), 52.0
        pulse = 1.0 + 0.06 * math.sin(self._tick * 0.07)

        # Glowing radial halo
        halo = QRadialGradient(sx, sy, 68 * pulse)
        outer = QColor(t["sun_outer"])
        outer.setAlpha(115)
        halo.setColorAt(0.0, outer)
        outer_zero = QColor(t["sun_outer"])
        outer_zero.setAlpha(0)
        halo.setColorAt(1.0, outer_zero)
        p.setPen(Qt.NoPen)
        p.setBrush(halo)
        p.drawEllipse(QPointF(sx, sy), 68 * pulse, 68 * pulse)

        # Sun disc
        disc = QRadialGradient(sx - 6, sy - 6, 28)
        disc.setColorAt(0.0, QColor(t["sun_core"]))
        disc.setColorAt(1.0, QColor(t["sun_inner"]))
        p.setBrush(disc)
        p.drawEllipse(QPointF(sx, sy), 24, 24)

        # Soft drifting clouds
        c_top = QColor(*t["cloud_top"])
        c_bot = QColor(*t["cloud_bottom"])
        for c in self.clouds:
            cx, cy, s = c["x"], c["y"], c["s"]
            puffs = [
                (-30 * s, 5 * s, 21 * s, 14 * s),
                (-9 * s, -8 * s, 27 * s, 18 * s),
                (17 * s, -4 * s, 23 * s, 16 * s),
                (35 * s, 6 * s, 17 * s, 12 * s),
            ]
            p.setBrush(c_bot)
            for ox, oy, rx, ry in puffs:
                p.drawEllipse(QPointF(cx + ox, cy + oy + 3.5 * s), rx, ry)
            p.setBrush(c_top)
            for ox, oy, rx, ry in puffs:
                p.drawEllipse(QPointF(cx + ox, cy + oy), rx, ry)

    def _paint_moon_and_stars(self, p: QPainter, w: int, h: int, t: dict) -> None:
        # Twinkling stars
        p.setPen(Qt.NoPen)
        for st in self.stars:
            x, y, r = st["rx"] * w, st["ry"] * h, st["r"]
            alpha = int(115 + 140 * (0.5 + 0.5 * math.sin(self._tick * 0.08 + st["phase"])))
            col = QColor(t["star_colors"][st["ci"]])
            col.setAlpha(alpha)
            p.setBrush(col)
            p.drawEllipse(QPointF(x, y), r, r)

        # Moon replacing Sun at top-right corner
        mx, my = float(w - 78), 52.0
        glow = QRadialGradient(mx, my, 64)
        g_col = QColor(*t["moon_glow"])
        glow.setColorAt(0.0, g_col)
        g_zero = QColor(g_col.red(), g_col.green(), g_col.blue(), 0)
        glow.setColorAt(1.0, g_zero)
        p.setBrush(glow)
        p.drawEllipse(QPointF(mx, my), 64, 64)

        # Crescent via QPainterPath subtraction
        moon_path = QPainterPath()
        moon_path.addEllipse(QPointF(mx, my), 24, 24)
        cut_path = QPainterPath()
        cut_path.addEllipse(QPointF(mx + 10, my - 9), 21, 21)
        crescent = moon_path.subtracted(cut_path)

        p.setBrush(QColor(t["moon_core"]))
        p.drawPath(crescent)

        # Subtle craters inside visible crescent
        crater = QColor(t["moon_crater"])
        crater.setAlpha(155)
        p.setBrush(crater)
        p.drawEllipse(QPointF(mx - 10, my + 5), 3.6, 3.6)
        p.drawEllipse(QPointF(mx - 2, my + 12), 2.5, 2.5)


# ---------------------------------------------------------------------------
# Main Window
# ---------------------------------------------------------------------------

class StatementWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Hỗ Trợ Sao Kê")
        self.resize(1080, 700)
        self.setMinimumSize(940, 610)

        # Load attached custom icon
        icon_path = resource_path(ICON_FILENAME)
        if os.path.exists(icon_path):
            self.setWindowIcon(QIcon(icon_path))

        # State
        self.theme_mode = "system"
        self.active_theme_name = detect_system_theme()
        self.theme = THEMES[self.active_theme_name]

        # Categories start EMPTY by default
        self.categories: List[str] = []
        self.transactions: List[Transaction] = []
        self.deleted_stack: List[Transaction] = []
        self._next_tx_id = 1

        # Build UI on top of animated SkyBackdrop
        self.backdrop = SkyBackdrop(self)
        self.setCentralWidget(self.backdrop)
        self._build_ui()
        self._apply_theme(self.active_theme_name)

        # Cursor tracking for dynamic specular glass rim
        self.setMouseTracking(True)
        self.backdrop.setMouseTracking(True)

        # Auto-watch Windows system theme
        self._sys_timer = QTimer(self)
        self._sys_timer.setInterval(2000)
        self._sys_timer.timeout.connect(self._check_system_theme)
        self._sys_timer.start()

    def _build_ui(self) -> None:
        root_layout = QVBoxLayout(self.backdrop)
        root_layout.setContentsMargins(24, 18, 24, 20)
        root_layout.setSpacing(14)

        # ---- Top Bar (Theme switch + Title only; zero subtitles) ----
        top_bar = QHBoxLayout()
        top_bar.setContentsMargins(2, 4, 110, 4)  # Leave space on right for Sun/Moon
        top_bar.setSpacing(18)

        self.theme_switch = LiquidThemeSegmented(initial_mode=self.theme_mode)
        self.theme_switch.mode_changed.connect(self._on_theme_mode_changed)
        top_bar.addWidget(self.theme_switch, 0, Qt.AlignVCenter)

        self.lbl_app_title = QLabel("Hỗ Trợ Sao Kê")
        self.lbl_app_title.setFont(QFont("Segoe UI", 17, QFont.Bold))
        top_bar.addWidget(self.lbl_app_title, 0, Qt.AlignVCenter)
        top_bar.addStretch(1)

        root_layout.addLayout(top_bar)

        # ---- Glass Card 1: 4-Column Input Form ----
        self.form_card = LiquidGlassCard(radius=22)
        form_outer = QVBoxLayout(self.form_card)
        form_outer.setContentsMargins(20, 16, 20, 16)
        form_outer.setSpacing(10)

        grid = QGridLayout()
        grid.setHorizontalSpacing(16)
        grid.setVerticalSpacing(6)
        for c in range(4):
            grid.setColumnStretch(c, 1)

        self.col_labels: List[QLabel] = []
        col_titles = [
            "1. Ngày / Thời gian",
            "2. Phân loại",
            "3. Số tiền",
            "4. Nội dung",
        ]
        for idx, text in enumerate(col_titles):
            lbl = QLabel(text)
            lbl.setFont(QFont("Segoe UI", 10, QFont.Bold))
            grid.addWidget(lbl, 0, idx)
            self.col_labels.append(lbl)

        # Column 1: Day / Month / Year + optional Time
        now = datetime.now()
        col1 = QVBoxLayout()
        col1.setSpacing(6)

        date_row = QHBoxLayout()
        date_row.setSpacing(6)
        self.spn_day = QSpinBox()
        self.spn_day.setRange(1, 31)
        self.spn_day.setValue(now.day)
        self.spn_day.setPrefix("")
        self.spn_day.setToolTip("Ngày")
        self.spn_day.setAlignment(Qt.AlignCenter)

        self.spn_month = QSpinBox()
        self.spn_month.setRange(1, 12)
        self.spn_month.setValue(now.month)
        self.spn_month.setToolTip("Tháng")
        self.spn_month.setAlignment(Qt.AlignCenter)

        self.spn_year = QSpinBox()
        self.spn_year.setRange(1900, 2100)
        self.spn_year.setValue(now.year)
        self.spn_year.setToolTip("Năm")
        self.spn_year.setAlignment(Qt.AlignCenter)

        date_row.addWidget(self.spn_day, 1)
        date_row.addWidget(self.spn_month, 1)
        date_row.addWidget(self.spn_year, 2)
        col1.addLayout(date_row)

        self.chk_time = QCheckBox("Thêm thời gian")
        self.chk_time.setFont(QFont("Segoe UI", 9))
        self.chk_time.setCursor(Qt.PointingHandCursor)
        self.chk_time.toggled.connect(self._toggle_time_row)
        col1.addWidget(self.chk_time)

        self.time_widget = QWidget()
        time_row = QHBoxLayout(self.time_widget)
        time_row.setContentsMargins(0, 0, 0, 0)
        time_row.setSpacing(6)

        self.lbl_h = QLabel("Giờ")
        self.lbl_h.setFont(QFont("Segoe UI", 9))
        self.spn_hour = QSpinBox()
        self.spn_hour.setRange(0, 23)
        self.spn_hour.setValue(now.hour)
        self.spn_hour.setAlignment(Qt.AlignCenter)

        self.lbl_min = QLabel("Phút")
        self.lbl_min.setFont(QFont("Segoe UI", 9))
        self.spn_minute = QSpinBox()
        self.spn_minute.setRange(0, 59)
        self.spn_minute.setValue(now.minute)
        self.spn_minute.setAlignment(Qt.AlignCenter)

        time_row.addWidget(self.lbl_h)
        time_row.addWidget(self.spn_hour, 1)
        time_row.addWidget(self.lbl_min)
        time_row.addWidget(self.spn_minute, 1)
        self.time_widget.setVisible(False)
        col1.addWidget(self.time_widget)
        col1.addStretch(1)
        grid.addLayout(col1, 1, 0)

        # Column 2: Category (empty by default) + Add / Remove
        col2 = QVBoxLayout()
        col2.setSpacing(8)
        self.cmb_category = QComboBox()
        self.cmb_category.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        self.cmb_category.setMinimumHeight(34)
        col2.addWidget(self.cmb_category)

        cat_btns = QHBoxLayout()
        cat_btns.setSpacing(8)
        self.btn_add_cat = QPushButton("+ Thêm")
        self.btn_add_cat.setObjectName("glassBtn")
        self.btn_add_cat.setCursor(Qt.PointingHandCursor)
        self.btn_add_cat.setMinimumHeight(32)
        self.btn_add_cat.clicked.connect(self._add_category)

        self.btn_del_cat = QPushButton("− Xóa")
        self.btn_del_cat.setObjectName("dangerBtn")
        self.btn_del_cat.setCursor(Qt.PointingHandCursor)
        self.btn_del_cat.setMinimumHeight(32)
        self.btn_del_cat.clicked.connect(self._remove_category)

        cat_btns.addWidget(self.btn_add_cat, 1)
        cat_btns.addWidget(self.btn_del_cat, 1)
        col2.addLayout(cat_btns)
        col2.addStretch(1)
        grid.addLayout(col2, 1, 1)

        # Column 3: Amount (signed)
        col3 = QVBoxLayout()
        self.ent_amount = QLineEdit()
        self.ent_amount.setMinimumHeight(34)
        self.ent_amount.setFont(QFont("Segoe UI", 10, QFont.Bold))
        self.ent_amount.setPlaceholderText("VD: -50000")
        self.ent_amount.returnPressed.connect(self._create_statement)
        col3.addWidget(self.ent_amount)
        col3.addStretch(1)
        grid.addLayout(col3, 1, 2)

        # Column 4: Content / Note
        col4 = QVBoxLayout()
        self.ent_note = QLineEdit()
        self.ent_note.setMinimumHeight(34)
        self.ent_note.setFont(QFont("Segoe UI", 10))
        self.ent_note.returnPressed.connect(self._create_statement)
        col4.addWidget(self.ent_note)
        col4.addStretch(1)
        grid.addLayout(col4, 1, 3)

        form_outer.addLayout(grid)

        # Action row: Create button aligned right (no descriptive hint text)
        action_row = QHBoxLayout()
        action_row.addStretch(1)
        self.btn_create = QPushButton("✦ Tạo sao kê")
        self.btn_create.setObjectName("primaryBtn")
        self.btn_create.setCursor(Qt.PointingHandCursor)
        self.btn_create.setMinimumSize(160, 38)
        self.btn_create.setFont(QFont("Segoe UI", 10, QFont.Bold))
        self.btn_create.clicked.connect(self._create_statement)
        action_row.addWidget(self.btn_create)
        form_outer.addLayout(action_row)

        root_layout.addWidget(self.form_card)

        # ---- Glass Card 2: Table ----
        self.table_card = LiquidGlassCard(radius=22)
        table_outer = QVBoxLayout(self.table_card)
        table_outer.setContentsMargins(20, 14, 20, 14)
        table_outer.setSpacing(10)

        tbl_top = QHBoxLayout()
        self.lbl_table_title = QLabel("Danh sách sao kê")
        self.lbl_table_title.setFont(QFont("Segoe UI", 10, QFont.Bold))
        tbl_top.addWidget(self.lbl_table_title)
        tbl_top.addStretch(1)

        self.btn_delete = QPushButton("✕ Xóa")
        self.btn_delete.setObjectName("dangerBtn")
        self.btn_delete.setCursor(Qt.PointingHandCursor)
        self.btn_delete.setMinimumSize(110, 32)
        self.btn_delete.clicked.connect(self._delete_selected)
        tbl_top.addWidget(self.btn_delete)

        self.btn_restore = QPushButton("↺ Khôi phục (0)")
        self.btn_restore.setObjectName("glassBtn")
        self.btn_restore.setCursor(Qt.PointingHandCursor)
        self.btn_restore.setMinimumSize(134, 32)
        self.btn_restore.setEnabled(False)
        self.btn_restore.clicked.connect(self._restore_deleted)
        tbl_top.addWidget(self.btn_restore)
        table_outer.addLayout(tbl_top)

        self.table = QTableWidget(0, 5)
        self.table.setHorizontalHeaderLabels(
            ["STT", "Ngày giờ", "Phân loại", "Số tiền", "Nội dung"]
        )
        self.table.setAlternatingRowColors(True)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table.verticalHeader().setVisible(False)
        self.table.verticalHeader().setDefaultSectionSize(32)
        self.table.setShowGrid(True)

        header = self.table.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.Fixed)
        self.table.setColumnWidth(0, 58)
        header.setSectionResizeMode(1, QHeaderView.Fixed)
        self.table.setColumnWidth(1, 155)
        header.setSectionResizeMode(2, QHeaderView.Fixed)
        self.table.setColumnWidth(2, 185)
        header.setSectionResizeMode(3, QHeaderView.Fixed)
        self.table.setColumnWidth(3, 165)
        header.setSectionResizeMode(4, QHeaderView.Stretch)

        table_outer.addWidget(self.table, 1)

        self.lbl_summary = QLabel("0 giao dịch  |  Tổng thu: 0  |  Tổng chi: 0  |  Số dư: 0")
        self.lbl_summary.setFont(QFont("Segoe UI", 9, QFont.Bold))
        self.lbl_summary.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        table_outer.addWidget(self.lbl_summary)

        root_layout.addWidget(self.table_card, 1)

    # ------------------------------------------------------------------
    # Theme & Cursor Specular Update
    # ------------------------------------------------------------------

    def mouseMoveEvent(self, event) -> None:
        gp = QCursor.pos()
        self.form_card.set_global_cursor(gp)
        self.table_card.set_global_cursor(gp)
        super().mouseMoveEvent(event)

    def _on_theme_mode_changed(self, mode: str) -> None:
        self.theme_mode = mode
        resolved = detect_system_theme() if mode == "system" else mode
        self._apply_theme(resolved)

    def _check_system_theme(self) -> None:
        if self.theme_mode == "system":
            detected = detect_system_theme()
            if detected != self.active_theme_name:
                self._apply_theme(detected)

    def _apply_theme(self, theme_name: str) -> None:
        self.active_theme_name = theme_name
        self.theme = THEMES[theme_name]
        t = self.theme

        self.backdrop.apply_theme(t)
        self.form_card.apply_theme(t)
        self.table_card.apply_theme(t)
        self.theme_switch.apply_theme(t)

        # Clean stylesheet for translucent Liquid Glass controls
        qss = f"""
            QLabel {{
                color: {t["text_fg"]};
                background: transparent;
            }}
            QCheckBox {{
                color: {t["text_fg"]};
                background: transparent;
                spacing: 6px;
            }}
            QLineEdit, QSpinBox, QComboBox {{
                background: {t["input_bg"]};
                color: {t["input_fg"]};
                border: 1.2px solid {t["input_border"]};
                border-radius: 10px;
                padding: 4px 10px;
                min-height: 24px;
            }}
            QLineEdit:focus, QSpinBox:focus, QComboBox:focus {{
                border: 1.5px solid {t["input_focus"]};
            }}
            QComboBox::drop-down {{
                border: none;
                width: 24px;
            }}
            QComboBox QAbstractItemView {{
                background: {t["input_bg"]};
                color: {t["input_fg"]};
                border: 1px solid {t["input_border"]};
                selection-background-color: {t["accent"]};
                selection-color: #FFFFFF;
                outline: 0;
            }}
            QPushButton#primaryBtn {{
                background: {t["accent"]};
                color: #FFFFFF;
                border: 1px solid rgba(255, 255, 255, 130);
                border-radius: 19px;
                padding: 6px 20px;
                font-weight: bold;
            }}
            QPushButton#primaryBtn:hover {{
                background: {t["accent_hover"]};
            }}
            QPushButton#primaryBtn:pressed {{
                background: {t["accent_press"]};
            }}
            QPushButton#glassBtn {{
                background: {t["input_bg"]};
                color: {t["text_fg"]};
                border: 1px solid {t["input_border"]};
                border-radius: 15px;
                padding: 4px 14px;
                font-weight: bold;
            }}
            QPushButton#glassBtn:hover {{
                border: 1px solid {t["input_focus"]};
            }}
            QPushButton#glassBtn:disabled {{
                color: {t["muted_fg"]};
                border: 1px solid {t["table_grid"]};
            }}
            QPushButton#dangerBtn {{
                background: {t["danger_bg"]};
                color: {t["danger"]};
                border: 1px solid {t["danger"]};
                border-radius: 15px;
                padding: 4px 14px;
                font-weight: bold;
            }}
            QTableWidget {{
                background: {t["table_bg"]};
                alternate-background-color: {t["table_alt"]};
                color: {t["text_fg"]};
                gridline-color: {t["table_grid"]};
                border: 1px solid {t["input_border"]};
                border-radius: 12px;
                selection-background-color: {t["table_sel"]};
                selection-color: #FFFFFF;
                outline: 0;
            }}
            QHeaderView::section {{
                background: {t["table_head_bg"]};
                color: {t["table_head_fg"]};
                font-weight: bold;
                padding: 7px 6px;
                border: none;
                border-bottom: 1px solid {t["table_grid"]};
            }}
            QScrollBar:vertical {{
                background: transparent;
                width: 9px;
                margin: 2px;
            }}
            QScrollBar::handle:vertical {{
                background: {t["scroll_handle"]};
                border-radius: 4px;
                min-height: 24px;
            }}
            QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{
                height: 0px;
            }}
        """
        self.setStyleSheet(qss)
        self.lbl_app_title.setStyleSheet(f"color: {t['title_fg']}; background: transparent;")
        self._refresh_table()

    # ------------------------------------------------------------------
    # Actions
    # ------------------------------------------------------------------

    def _toggle_time_row(self, checked: bool) -> None:
        self.time_widget.setVisible(checked)

    def _add_category(self) -> None:
        name, ok = QInputDialog.getText(self, "Thêm phân loại", "Tên mục mới:")
        if not ok:
            return
        name = name.strip()
        if not name:
            return
        if name in self.categories:
            self.cmb_category.setCurrentText(name)
            return
        self.categories.append(name)
        self.cmb_category.addItem(name)
        self.cmb_category.setCurrentText(name)

    def _remove_category(self) -> None:
        if not self.categories:
            QMessageBox.information(self, "Thông báo", "Chưa có mục phân loại nào.")
            return
        current = self.cmb_category.currentText().strip()
        if not current:
            return
        ans = QMessageBox.question(
            self,
            "Xác nhận",
            f"Xóa mục '{current}'?",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No,
        )
        if ans != QMessageBox.Yes:
            return
        idx = self.categories.index(current)
        self.categories.pop(idx)
        self.cmb_category.removeItem(idx)

    def _read_datetime(self) -> Tuple[datetime, bool]:
        d = self.spn_day.value()
        m = self.spn_month.value()
        y = self.spn_year.value()
        max_day = calendar.monthrange(y, m)[1]
        if d > max_day:
            raise ValueError(f"Tháng {m:02d}/{y} chỉ có {max_day} ngày.")
        if self.chk_time.isChecked():
            return datetime(y, m, d, self.spn_hour.value(), self.spn_minute.value()), True
        return datetime(y, m, d), False

    def _create_statement(self) -> None:
        try:
            dt, has_time = self._read_datetime()
        except ValueError as err:
            QMessageBox.warning(self, "Ngày không hợp lệ", str(err))
            return

        category = self.cmb_category.currentText().strip()
        if not category:
            QMessageBox.warning(self, "Thiếu phân loại", "Vui lòng thêm và chọn phân loại.")
            return

        try:
            amount = parse_amount(self.ent_amount.text())
        except ValueError as err:
            QMessageBox.warning(self, "Số tiền không hợp lệ", str(err))
            self.ent_amount.setFocus()
            return

        note = self.ent_note.text().strip()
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

        # Reset ONLY columns 3 & 4; preserve columns 1 & 2
        self.ent_amount.clear()
        self.ent_note.clear()
        self.ent_amount.setFocus()

    def _delete_selected(self) -> None:
        rows = sorted({idx.row() for idx in self.table.selectionModel().selectedRows()})
        if not rows:
            QMessageBox.information(self, "Thông báo", "Vui lòng chọn dòng cần xóa.")
            return
        ids_to_del = {int(self.table.item(r, 0).data(Qt.UserRole)) for r in rows}
        remaining: List[Transaction] = []
        for tx in self.transactions:
            if tx.tx_id in ids_to_del:
                self.deleted_stack.append(tx)
            else:
                remaining.append(tx)
        self.transactions = remaining
        self._refresh_table()

    def _restore_deleted(self) -> None:
        if not self.deleted_stack:
            return
        tx = self.deleted_stack.pop()
        self.transactions.append(tx)
        self._refresh_table()
        # Select restored row
        for row in range(self.table.rowCount()):
            item = self.table.item(row, 0)
            if item and int(item.data(Qt.UserRole)) == tx.tx_id:
                self.table.selectRow(row)
                self.table.scrollToItem(item)
                break

    def _refresh_table(self) -> None:
        self.transactions.sort(key=lambda x: x.sort_key)
        self.table.setRowCount(len(self.transactions))
        t = self.theme

        total_in = 0.0
        total_out = 0.0
        pos_color = QColor(t["positive"])
        neg_color = QColor(t["negative"])
        text_color = QColor(t["text_fg"])

        for r, tx in enumerate(self.transactions):
            if tx.amount >= 0:
                total_in += tx.amount
                amt_str = f"+{format_amount(tx.amount)}" if tx.amount > 0 else "0"
                amt_col = pos_color
            else:
                total_out += tx.amount
                amt_str = format_amount(tx.amount)
                amt_col = neg_color

            stt_item = QTableWidgetItem(str(r + 1))
            stt_item.setData(Qt.UserRole, tx.tx_id)
            stt_item.setTextAlignment(Qt.AlignCenter)
            stt_item.setForeground(text_color)

            dt_item = QTableWidgetItem(tx.format_datetime())
            dt_item.setTextAlignment(Qt.AlignCenter)
            dt_item.setForeground(text_color)

            cat_item = QTableWidgetItem(tx.category)
            cat_item.setTextAlignment(Qt.AlignLeft | Qt.AlignVCenter)
            cat_item.setForeground(text_color)

            amt_item = QTableWidgetItem(amt_str)
            amt_item.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
            amt_item.setForeground(amt_col)
            amt_font = QFont("Segoe UI", 9, QFont.Bold)
            amt_item.setFont(amt_font)

            note_item = QTableWidgetItem(tx.note)
            note_item.setTextAlignment(Qt.AlignLeft | Qt.AlignVCenter)
            note_item.setForeground(text_color)

            self.table.setItem(r, 0, stt_item)
            self.table.setItem(r, 1, dt_item)
            self.table.setItem(r, 2, cat_item)
            self.table.setItem(r, 3, amt_item)
            self.table.setItem(r, 4, note_item)

        balance = total_in + total_out
        self.lbl_summary.setText(
            f"{len(self.transactions)} giao dịch   |   "
            f"Tổng thu: +{format_amount(total_in)}   |   "
            f"Tổng chi: {format_amount(total_out)}   |   "
            f"Số dư: {format_amount(balance)}"
        )

        n_del = len(self.deleted_stack)
        self.btn_restore.setText(f"↺ Khôi phục ({n_del})")
        self.btn_restore.setEnabled(n_del > 0)


def _install_excepthook() -> None:
    def _hook(exc_type, exc_value, exc_tb):
        import traceback
        msg = "".join(traceback.format_exception(exc_type, exc_value, exc_tb))
        try:
            QMessageBox.critical(None, "Lỗi ứng dụng", msg[-1200:])
        except Exception:
            pass
    sys.excepthook = _hook


def main() -> None:
    _install_excepthook()
    set_windows_app_id()
    QApplication.setAttribute(Qt.AA_EnableHighDpiScaling, True)
    QApplication.setAttribute(Qt.AA_UseHighDpiPixmaps, True)
    app = QApplication(sys.argv)
    icon_path = resource_path(ICON_FILENAME)
    if os.path.exists(icon_path):
        app.setWindowIcon(QIcon(icon_path))
    win = StatementWindow()
    win.show()
    sys.exit(app.exec_())


if __name__ == "__main__":
    main()
