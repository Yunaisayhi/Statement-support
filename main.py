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
import json
import math
import os
import platform
import re
import sys
import tempfile
from collections import OrderedDict
try:
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    HAS_OPENPYXL = True
except ImportError:
    openpyxl = None
    HAS_OPENPYXL = False
from dataclasses import dataclass
from datetime import datetime
from typing import Dict, List, Optional, Tuple

from PyQt5.QtCore import QEvent, QPoint, QPointF, QRectF, Qt, QTimer, pyqtSignal
from PyQt5.QtGui import (
    QBrush,
    QColor,
    QCursor,
    QFont,
    QIcon,
    QLinearGradient,
    QPainter,
    QPainterPath,
    QPalette,
    QPen,
    QPixmap,
    QPolygonF,
    QRadialGradient,
)
from PyQt5.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QCheckBox,
    QComboBox,
    QDialog,
    QFileDialog,
    QFormLayout,
    QGridLayout,
    QHBoxLayout,
    QHeaderView,
    QInputDialog,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QSizePolicy,
    QSpinBox,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)


# ---------------------------------------------------------------------------
# Resource, Settings & System Helpers
# ---------------------------------------------------------------------------

ICON_FILENAME = "icon-cho-app-sao-kê.ico"
SETTINGS_FILENAME = "settings.json"


def resource_path(relative_path: str) -> str:
    base_dir = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base_dir, relative_path)


def app_data_dir() -> str:
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def settings_file_path() -> str:
    return os.path.join(app_data_dir(), SETTINGS_FILENAME)


def load_settings() -> dict:
    defaults = {
        "theme_mode": "system",
        "radial_count": 6,
        "radial_slots": {},  # {"0": "Ăn uống", ...}
    }
    path = settings_file_path()
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict):
                defaults.update(data)
        except Exception:
            pass
    # Clamp radial_count
    try:
        cnt = int(defaults.get("radial_count", 6))
    except Exception:
        cnt = 6
    defaults["radial_count"] = max(2, min(12, cnt))
    if not isinstance(defaults.get("radial_slots"), dict):
        defaults["radial_slots"] = {}
    return defaults


def save_settings(data: dict) -> None:
    try:
        with open(settings_file_path(), "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def set_windows_app_id() -> None:
    if platform.system() == "Windows":
        try:
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(
                "SaoKe.LiquidGlass.App.1"
            )
        except Exception:
            pass


def detect_system_theme() -> str:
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



def ensure_arrow_icons(theme_name: str, fg_hex: str) -> Tuple[str, str]:
    """Generate crisp anti-aliased up/down arrow PNGs for QSpinBox and QComboBox."""
    out_dir = os.path.join(tempfile.gettempdir(), "saoke_ui_icons")
    os.makedirs(out_dir, exist_ok=True)
    up_path = os.path.join(out_dir, f"up_{theme_name}.png")
    dn_path = os.path.join(out_dir, f"down_{theme_name}.png")

    def _draw_tri(target_path: str, pointing_up: bool) -> None:
        pm = QPixmap(16, 16)
        pm.fill(Qt.transparent)
        p = QPainter(pm)
        p.setRenderHint(QPainter.Antialiasing, True)
        p.setPen(Qt.NoPen)
        p.setBrush(QColor(fg_hex))
        if pointing_up:
            poly = QPolygonF([QPointF(8, 4), QPointF(13, 11), QPointF(3, 11)])
        else:
            poly = QPolygonF([QPointF(3, 5), QPointF(13, 5), QPointF(8, 12)])
        p.drawPolygon(poly)
        p.end()
        pm.save(target_path, "PNG")

    _draw_tri(up_path, True)
    _draw_tri(dn_path, False)
    return up_path.replace("\\", "/"), dn_path.replace("\\", "/")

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
        "glass_top": (255, 255, 255, 178),
        "glass_bottom": (232, 245, 255, 152),
        "glass_shadow": (30, 80, 130, 42),
        "glass_rim_outer": (255, 255, 255, 225),
        "glass_rim_inner": (255, 255, 255, 120),
        "disp_a": (103, 232, 249, 130),
        "disp_b": (249, 168, 212, 105),
        "specular": (255, 255, 255, 235),
        "input_bg": "rgba(255, 255, 255, 210)",
        "input_fg": "#0F2640",
        "input_border": "rgba(120, 176, 224, 180)",
        "input_focus": "#0A7EFF",
        "accent": "#007AFF",
        "accent_hover": "#2A93FF",
        "accent_press": "#005EC4",
        "excel_bg": "#107C41",
        "excel_hover": "#159B52",
        "excel_press": "#0B5C30",
        "danger": "#E11D48",
        "danger_bg": "rgba(255, 228, 233, 200)",
        "positive": "#047857",
        "negative": "#BE123C",
        "dialog_bg": "#EAF4FF",
        "solid_bg": "#F4FAFF",
        "solid_alt": "#E6F3FF",
        "solid_btn": "#D9ECFC",
        "solid_border": "#88BCE7",
        "seg_track": (190, 223, 248, 165),
        "seg_rim": (255, 255, 255, 190),
        "seg_droplet": (255, 255, 255, 242),
        "seg_active_fg": "#0A2A4A",
        "seg_fg": "#2C5579",
        "table_bg": "rgba(248, 252, 255, 175)",
        "table_alt": "rgba(230, 243, 255, 155)",
        "table_head_bg": "rgba(212, 234, 252, 210)",
        "table_head_fg": "#0B2C4D",
        "table_grid": "rgba(170, 208, 240, 120)",
        "table_sel": "rgba(10, 126, 255, 215)",
        "scroll_handle": "rgba(110, 165, 215, 155)",
        "radial_bg": (240, 249, 255, 218),
        "radial_hover": (0, 122, 255, 215),
        "radial_rim": (255, 255, 255, 235),
        "radial_divider": (140, 185, 228, 165),
        "radial_center": (255, 255, 255, 238),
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
        "glass_top": (32, 50, 92, 162),
        "glass_bottom": (16, 27, 56, 146),
        "glass_shadow": (2, 6, 18, 120),
        "glass_rim_outer": (160, 196, 255, 130),
        "glass_rim_inner": (255, 255, 255, 48),
        "disp_a": (34, 211, 238, 115),
        "disp_b": (192, 132, 252, 110),
        "specular": (226, 236, 255, 200),
        "input_bg": "rgba(15, 26, 52, 205)",
        "input_fg": "#F1F5FF",
        "input_border": "rgba(96, 132, 196, 130)",
        "input_focus": "#60A5FA",
        "accent": "#3B82F6",
        "accent_hover": "#60A5FA",
        "accent_press": "#2563EB",
        "excel_bg": "#15803D",
        "excel_hover": "#16A34A",
        "excel_press": "#166534",
        "danger": "#FB7185",
        "danger_bg": "rgba(70, 28, 48, 190)",
        "positive": "#34D399",
        "negative": "#FB7185",
        "dialog_bg": "#101C3B",
        "solid_bg": "#111D3B",
        "solid_alt": "#18274B",
        "solid_btn": "#1D305A",
        "solid_border": "#3B5994",
        "seg_track": (20, 34, 68, 180),
        "seg_rim": (130, 168, 235, 110),
        "seg_droplet": (54, 86, 150, 228),
        "seg_active_fg": "#FFFFFF",
        "seg_fg": "#9AB0D6",
        "table_bg": "rgba(16, 27, 55, 165)",
        "table_alt": "rgba(24, 39, 76, 150)",
        "table_head_bg": "rgba(32, 51, 96, 210)",
        "table_head_fg": "#DCE8FF",
        "table_grid": "rgba(62, 92, 148, 105)",
        "table_sel": "rgba(59, 130, 246, 215)",
        "scroll_handle": "rgba(100, 138, 210, 135)",
        "radial_bg": (22, 36, 72, 224),
        "radial_hover": (59, 130, 246, 225),
        "radial_rim": (160, 198, 255, 180),
        "radial_divider": (90, 128, 198, 140),
        "radial_center": (16, 27, 55, 240),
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
# Excel Export (grouped by category with dynamic SUM formulas & clean layout)
# ---------------------------------------------------------------------------

def export_transactions_to_excel(transactions: List[Transaction], output_path: str) -> None:
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sao Ke"
    ws.views.sheetView[0].showGridLines = True

    sorted_tx = sorted(transactions, key=lambda x: x.sort_key)

    # Group transactions by category (preserving first appearance order)
    grouped: "OrderedDict[str, List[Transaction]]" = OrderedDict()
    for tx in sorted_tx:
        grouped.setdefault(tx.category, []).append(tx)

    # Reusable styles
    thin = Side(style="thin", color="B8CBE0")
    med_navy = Side(style="medium", color="1D4E89")
    border_cell = Border(left=thin, right=thin, top=thin, bottom=thin)
    border_total = Border(left=thin, right=thin, top=med_navy, bottom=med_navy)

    font_title = Font(name="Segoe UI", size=16, bold=True, color="0F2942")
    font_meta = Font(name="Segoe UI", size=9, italic=True, color="4B6584")
    font_section = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
    font_header = Font(name="Segoe UI", size=10, bold=True, color="0F2942")
    font_group = Font(name="Segoe UI", size=10, bold=True, color="1D4E89")
    font_data = Font(name="Segoe UI", size=10, color="1E293B")
    font_pos = Font(name="Segoe UI", size=10, bold=True, color="047857")
    font_neg = Font(name="Segoe UI", size=10, bold=True, color="BE123C")
    font_total = Font(name="Segoe UI", size=10, bold=True, color="0F2942")
    font_grand = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")

    fill_section = PatternFill("solid", fgColor="1D4E89")
    fill_header = PatternFill("solid", fgColor="DCEBFA")
    fill_group = PatternFill("solid", fgColor="EBF4FC")
    fill_alt = PatternFill("solid", fgColor="F7FBFF")
    fill_total = PatternFill("solid", fgColor="E2EFFF")
    fill_grand = PatternFill("solid", fgColor="0F2942")

    align_left = Alignment(horizontal="left", vertical="center", wrap_text=True)
    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_right = Alignment(horizontal="right", vertical="center")

    num_fmt = '#,##0;[Red]-#,##0;"-"'

    # ---- Title Block (Columns A..E) ----
    ws.merge_cells("A1:E1")
    ws["A1"] = "BÁO CÁO SAO KÊ GIAO DỊCH"
    ws["A1"].font = font_title
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 30

    ws.merge_cells("A2:E2")
    ws["A2"] = f"Ngày xuất: {datetime.now().strftime('%d/%m/%Y %H:%M')}   |   Số phân loại: {len(grouped)}   |   Số giao dịch: {len(sorted_tx)}"
    ws["A2"].font = font_meta
    ws["A2"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[2].height = 20

    # ---- Section 1: Summary by Category ----
    row = 4
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
    c_sec1 = ws.cell(row=row, column=1, value="I. TỔNG HỢP THEO PHÂN LOẠI")
    c_sec1.font = font_section
    c_sec1.fill = fill_section
    c_sec1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 24
    row += 1

    sum_headers = ["STT", "Phân loại", "Số giao dịch", "Tổng thu", "Tổng chi / ròng"]
    for col_idx, h_text in enumerate(sum_headers, start=1):
        cell = ws.cell(row=row, column=col_idx, value=h_text)
        cell.font = font_header
        cell.fill = fill_header
        cell.border = border_cell
        cell.alignment = align_center if col_idx in (1, 3) else (align_right if col_idx >= 4 else align_left)
    ws.row_dimensions[row].height = 22
    row += 1

    summary_rows_by_cat: Dict[str, int] = {}
    summary_start_row = row
    for idx, (cat_name, items) in enumerate(grouped.items(), start=1):
        summary_rows_by_cat[cat_name] = row
        # Placeholder values filled with formulas referencing detail sections below
        c1 = ws.cell(row=row, column=1, value=idx)
        c2 = ws.cell(row=row, column=2, value=cat_name)
        c3 = ws.cell(row=row, column=3, value=len(items))
        c4 = ws.cell(row=row, column=4, value=0.0)
        c5 = ws.cell(row=row, column=5, value=0.0)
        for col_idx, cell in enumerate((c1, c2, c3, c4, c5), start=1):
            cell.border = border_cell
            if idx % 2 == 0:
                cell.fill = fill_alt
        c1.font = font_data
        c1.alignment = align_center
        c2.font = font_group
        c2.alignment = align_left
        c3.font = font_data
        c3.alignment = align_center
        c4.font = font_pos
        c4.number_format = num_fmt
        c4.alignment = align_right
        c5.font = font_total
        c5.number_format = num_fmt
        c5.alignment = align_right
        ws.row_dimensions[row].height = 21
        row += 1
    summary_end_row = row - 1

    # Grand total row of Summary section
    sum_total_row = row
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
    lbl_tot = ws.cell(row=row, column=1, value="TỔNG CỘNG")
    lbl_tot.font = font_total
    lbl_tot.alignment = Alignment(horizontal="center", vertical="center")
    c_cnt = ws.cell(
        row=row, column=3,
        value=f"=SUM(C{summary_start_row}:C{summary_end_row})" if summary_end_row >= summary_start_row else 0,
    )
    c_in = ws.cell(
        row=row, column=4,
        value=f"=SUM(D{summary_start_row}:D{summary_end_row})" if summary_end_row >= summary_start_row else 0,
    )
    c_net = ws.cell(
        row=row, column=5,
        value=f"=SUM(E{summary_start_row}:E{summary_end_row})" if summary_end_row >= summary_start_row else 0,
    )
    for col_idx in range(1, 6):
        cell = ws.cell(row=row, column=col_idx)
        cell.fill = fill_total
        cell.border = border_total
    c_cnt.font = font_total
    c_cnt.alignment = align_center
    c_in.font = font_pos
    c_in.number_format = num_fmt
    c_in.alignment = align_right
    c_net.font = font_total
    c_net.number_format = num_fmt
    c_net.alignment = align_right
    ws.row_dimensions[row].height = 23

    # Clear spacer rows between sections
    row += 3

    # ---- Section 2: Detailed Breakdown by Category ----
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
    c_sec2 = ws.cell(row=row, column=1, value="II. CHI TIẾT CÁC KHOẢN THEO PHÂN LOẠI")
    c_sec2.font = font_section
    c_sec2.fill = fill_section
    c_sec2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 24
    row += 2

    subtotal_cells: List[str] = []
    for g_idx, (cat_name, items) in enumerate(grouped.items(), start=1):
        # Group title banner
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
        g_cell = ws.cell(row=row, column=1, value=f"{g_idx}. Phân loại: {cat_name}")
        g_cell.font = font_group
        g_cell.fill = fill_group
        g_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        for col_idx in range(1, 6):
            ws.cell(row=row, column=col_idx).border = border_cell
            ws.cell(row=row, column=col_idx).fill = fill_group
        ws.row_dimensions[row].height = 22
        row += 1

        # Group column headers
        det_headers = ["STT", "Ngày giờ", "Phân loại", "Số tiền", "Nội dung"]
        for col_idx, h_text in enumerate(det_headers, start=1):
            cell = ws.cell(row=row, column=col_idx, value=h_text)
            cell.font = font_header
            cell.fill = fill_header
            cell.border = border_cell
            cell.alignment = (
                align_center if col_idx in (1, 2)
                else (align_right if col_idx == 4 else align_left)
            )
        ws.row_dimensions[row].height = 21
        row += 1

        group_start_row = row
        for i, tx in enumerate(items, start=1):
            c1 = ws.cell(row=row, column=1, value=i)
            c2 = ws.cell(row=row, column=2, value=tx.format_datetime())
            c3 = ws.cell(row=row, column=3, value=tx.category)
            c4 = ws.cell(row=row, column=4, value=tx.amount)
            c5 = ws.cell(row=row, column=5, value=tx.note)
            for cell in (c1, c2, c3, c4, c5):
                cell.border = border_cell
                if i % 2 == 0:
                    cell.fill = fill_alt
            c1.font = font_data
            c1.alignment = align_center
            c2.font = font_data
            c2.alignment = align_center
            c3.font = font_data
            c3.alignment = align_left
            c4.font = font_pos if tx.amount >= 0 else font_neg
            c4.number_format = num_fmt
            c4.alignment = align_right
            c5.font = font_data
            c5.alignment = align_left

            # Dynamic row height for wrapped notes so nothing clips or overlaps
            note_len = len(tx.note)
            if note_len > 42:
                lines = math.ceil(note_len / 42)
                ws.row_dimensions[row].height = max(21, lines * 16)
            else:
                ws.row_dimensions[row].height = 21
            row += 1
        group_end_row = row - 1

        # Group subtotal row
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
        sub_lbl = ws.cell(row=row, column=1, value=f"Tổng phần: {cat_name}")
        sub_lbl.font = font_total
        sub_lbl.alignment = Alignment(horizontal="right", vertical="center")
        sub_val = ws.cell(row=row, column=4, value=f"=SUM(D{group_start_row}:D{group_end_row})")
        sub_val.font = font_total
        sub_val.number_format = num_fmt
        sub_val.alignment = align_right
        sub_note = ws.cell(row=row, column=5, value=f"{len(items)} khoản")
        sub_note.font = font_meta
        sub_note.alignment = align_left
        for col_idx in range(1, 6):
            cell = ws.cell(row=row, column=col_idx)
            cell.fill = fill_total
            cell.border = border_total
        subtotal_cells.append(f"D{row}")
        ws.row_dimensions[row].height = 22

        # Link summary row formulas directly to this group's exact range
        s_row = summary_rows_by_cat[cat_name]
        ws.cell(row=s_row, column=4, value=f'=SUMIF(D{group_start_row}:D{group_end_row},">0")')
        ws.cell(row=s_row, column=5, value=f"=D{row}")

        # Spacious separator between category groups
        row += 2

    # ---- Grand Total Banner at Bottom ----
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
    gt_lbl = ws.cell(row=row, column=1, value="TỔNG TẤT CẢ CÁC KHOẢN")
    gt_lbl.font = font_grand
    gt_lbl.alignment = Alignment(horizontal="right", vertical="center")
    gt_formula = f"=SUM({','.join(subtotal_cells)})" if subtotal_cells else 0
    gt_val = ws.cell(row=row, column=4, value=gt_formula)
    gt_val.font = font_grand
    gt_val.number_format = num_fmt
    gt_val.alignment = align_right
    gt_info = ws.cell(row=row, column=5, value=f"{len(sorted_tx)} giao dịch")
    gt_info.font = Font(name="Segoe UI", size=10, italic=True, color="DCEBFA")
    gt_info.alignment = align_left
    for col_idx in range(1, 6):
        cell = ws.cell(row=row, column=col_idx)
        cell.fill = fill_grand
        cell.border = border_total
    ws.row_dimensions[row].height = 26

    # ---- Generous column widths so text/numbers never collide or show ### ----
    col_widths = {1: 8, 2: 26, 3: 24, 4: 20, 5: 44}
    for tx in sorted_tx:
        col_widths[2] = max(col_widths[2], min(42, len(tx.category) + 6))
        col_widths[3] = max(col_widths[3], min(42, len(tx.category) + 6))
        col_widths[4] = max(col_widths[4], len(format_amount(tx.amount)) + 8)
        col_widths[5] = max(col_widths[5], min(60, len(tx.note) + 6))
    for cat_name in grouped:
        col_widths[2] = max(col_widths[2], min(44, len(cat_name) + 8))
        col_widths[3] = max(col_widths[3], min(44, len(cat_name) + 8))

    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    wb.save(output_path)


# ---------------------------------------------------------------------------
# Radial / Pie Category Picker Popup (Hold Left Click on Column 2)
# ---------------------------------------------------------------------------

class RadialCategoryPopup(QWidget):
    """Liquid Glass circular pie menu for fast drag-select of categories."""

    def __init__(self, theme: dict, parent: Optional[QWidget] = None):
        super().__init__(
            parent,
            Qt.Tool | Qt.FramelessWindowHint | Qt.WindowStaysOnTopHint | Qt.NoDropShadowWindowHint,
        )
        self.setAttribute(Qt.WA_TranslucentBackground, True)
        self.setAttribute(Qt.WA_ShowWithoutActivating, True)
        self.theme = theme
        self.labels: List[str] = []
        self.hover_idx: int = -1
        self._outer_r = 148
        self._inner_r = 38
        self.setFixedSize(self._outer_r * 2 + 24, self._outer_r * 2 + 24)

    def configure(self, labels: List[str], theme: dict) -> None:
        self.labels = list(labels)
        self.theme = theme
        self.hover_idx = -1
        self.update()

    def show_centered_at(self, global_pt: QPoint) -> None:
        x = global_pt.x() - self.width() // 2
        y = global_pt.y() - self.height() // 2
        self.move(x, y)
        self.show()
        self.raise_()
        self.update()

    def update_hover_global(self, global_pt: QPoint) -> Optional[str]:
        cx = self.x() + self.width() / 2.0
        cy = self.y() + self.height() / 2.0
        dx = global_pt.x() - cx
        dy = global_pt.y() - cy
        dist = math.hypot(dx, dy)
        n = max(1, len(self.labels))

        if dist < self._inner_r or dist > self._outer_r + 65:
            new_idx = -1
        else:
            # Angle starting from top (-90 deg) moving clockwise
            angle_deg = (math.degrees(math.atan2(dy, dx)) + 90.0) % 360.0
            new_idx = int(angle_deg // (360.0 / n)) % n

        if new_idx != self.hover_idx:
            self.hover_idx = new_idx
            self.update()

        if 0 <= self.hover_idx < len(self.labels):
            val = self.labels[self.hover_idx].strip()
            return val if val else None
        return None

    def paintEvent(self, event) -> None:
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing, True)
        t = self.theme
        cx = self.width() / 2.0
        cy = self.height() / 2.0
        ro = float(self._outer_r)
        ri = float(self._inner_r)
        n = max(1, len(self.labels))
        step = 360.0 / n

        # Soft outer shadow
        p.setPen(Qt.NoPen)
        p.setBrush(QColor(0, 0, 0, 65 if t["name"] == "dark" else 38))
        p.drawEllipse(QPointF(cx, cy + 4), ro + 2, ro + 2)

        # Base translucent glass disc
        p.setBrush(QColor(*t["radial_bg"]))
        p.setPen(QPen(QColor(*t["radial_rim"]), 2.0))
        p.drawEllipse(QPointF(cx, cy), ro, ro)

        outer_rect = QRectF(cx - ro, cy - ro, ro * 2, ro * 2)

        # Draw hovered wedge highlight
        if 0 <= self.hover_idx < n:
            start_qt = (90.0 - (self.hover_idx + 1) * step) * 16.0
            span_qt = step * 16.0
            p.setPen(Qt.NoPen)
            p.setBrush(QColor(*t["radial_hover"]))
            p.drawPie(outer_rect, int(round(start_qt)), int(round(span_qt)))

        # Divider spokes
        div_pen = QPen(QColor(*t["radial_divider"]), 1.2)
        p.setPen(div_pen)
        for i in range(n):
            ang = math.radians(-90.0 + i * step)
            p.drawLine(
                QPointF(cx + math.cos(ang) * ri, cy + math.sin(ang) * ri),
                QPointF(cx + math.cos(ang) * ro, cy + math.sin(ang) * ro),
            )

        # Outer chromatic sheen ring
        p.setBrush(Qt.NoBrush)
        p.setPen(QPen(QColor(*t["disp_a"]), 1.3))
        p.drawEllipse(QPointF(cx, cy), ro + 1.0, ro + 1.0)

        # Wedge labels
        text_r = (ri + ro) * 0.56
        for i, raw_label in enumerate(self.labels):
            label = raw_label.strip() if raw_label.strip() else "Trống"
            mid_ang = math.radians(-90.0 + (i + 0.5) * step)
            tx = cx + math.cos(mid_ang) * text_r
            ty = cy + math.sin(mid_ang) * text_r
            is_hover = i == self.hover_idx
            is_empty = not raw_label.strip()
            p.setFont(QFont("Segoe UI", 9, QFont.Bold if is_hover else QFont.Normal))
            if is_hover:
                p.setPen(QColor("#FFFFFF"))
            elif is_empty:
                p.setPen(QColor(t["muted_fg"]))
            else:
                p.setPen(QColor(t["text_fg"]))
            box = QRectF(tx - 44, ty - 16, 88, 32)
            p.drawText(box, Qt.AlignCenter | Qt.TextWordWrap, label)

        # Center glass hub
        p.setBrush(QColor(*t["radial_center"]))
        p.setPen(QPen(QColor(*t["radial_rim"]), 1.5))
        p.drawEllipse(QPointF(cx, cy), ri, ri)
        p.setFont(QFont("Segoe UI", 8, QFont.Bold))
        p.setPen(QColor(t["text_fg"]))
        p.drawText(QRectF(cx - ri, cy - ri, ri * 2, ri * 2), Qt.AlignCenter, "Phân\nloại")
        p.end()


# ---------------------------------------------------------------------------
# Settings Dialog (Theme + Radial Count + Slot Assignment)
# ---------------------------------------------------------------------------

class SettingsDialog(QDialog):
    def __init__(
        self,
        parent: QWidget,
        theme_mode: str,
        radial_count: int,
        radial_slots: Dict[str, str],
        categories: List[str],
        theme: dict,
    ):
        super().__init__(parent)
        self.setWindowTitle("Cài đặt")
        self.setMinimumSize(420, 440)
        self.categories = list(categories)
        self._slot_values = dict(radial_slots)
        self._slot_combos: List[QComboBox] = []
        self.theme = theme

        self._build_ui(theme_mode, radial_count)
        self._apply_dialog_style()

    def _build_ui(self, theme_mode: str, radial_count: int) -> None:
        layout = QVBoxLayout(self)
        layout.setContentsMargins(20, 18, 20, 18)
        layout.setSpacing(14)

        form = QFormLayout()
        form.setSpacing(10)

        self.cmb_theme = QComboBox()
        self.cmb_theme.addItem("Sáng", "light")
        self.cmb_theme.addItem("Tối", "dark")
        self.cmb_theme.addItem("Hệ thống", "system")
        idx = self.cmb_theme.findData(theme_mode)
        self.cmb_theme.setCurrentIndex(idx if idx >= 0 else 2)
        form.addRow("Giao diện:", self.cmb_theme)

        self.spn_count = QSpinBox()
        self.spn_count.setRange(2, 12)
        self.spn_count.setValue(max(2, min(12, radial_count)))
        self.spn_count.valueChanged.connect(self._rebuild_slot_rows)
        form.addRow("Số ô vòng tròn phân loại:", self.spn_count)

        layout.addLayout(form)

        lbl_slots = QLabel("Gán mục phân loại cho từng ô:")
        lbl_slots.setFont(QFont("Segoe UI", 9, QFont.Bold))
        layout.addWidget(lbl_slots)

        self.scroll = QScrollArea()
        self.scroll.setWidgetResizable(True)
        self.scroll.viewport().setAutoFillBackground(False)
        self.slot_container = QWidget()
        self.slot_layout = QFormLayout(self.slot_container)
        self.slot_layout.setContentsMargins(10, 10, 10, 10)
        self.slot_layout.setSpacing(8)
        self.scroll.setWidget(self.slot_container)
        layout.addWidget(self.scroll, 1)

        self._rebuild_slot_rows(self.spn_count.value())

        btn_row = QHBoxLayout()
        btn_row.addStretch(1)
        self.btn_cancel = QPushButton("Hủy")
        self.btn_cancel.clicked.connect(self.reject)
        self.btn_save = QPushButton("Lưu cài đặt")
        self.btn_save.setObjectName("primaryBtn")
        self.btn_save.clicked.connect(self.accept)
        btn_row.addWidget(self.btn_cancel)
        btn_row.addWidget(self.btn_save)
        layout.addLayout(btn_row)

    def _rebuild_slot_rows(self, count: int) -> None:
        # Preserve current selections before rebuilding
        for i, cmb in enumerate(self._slot_combos):
            self._slot_values[str(i)] = cmb.currentData() or ""

        while self.slot_layout.rowCount() > 0:
            self.slot_layout.removeRow(0)
        self._slot_combos.clear()

        for i in range(count):
            cmb = QComboBox()
            cmb.addItem("(Trống)", "")
            for cat in self.categories:
                cmb.addItem(cat, cat)
            saved_val = self._slot_values.get(str(i), "")
            found = cmb.findData(saved_val)
            cmb.setCurrentIndex(found if found >= 0 else 0)
            self.slot_layout.addRow(f"Ô {i + 1}:", cmb)
            self._slot_combos.append(cmb)

    def _apply_dialog_style(self) -> None:
        t = self.theme
        up_icon, dn_icon = ensure_arrow_icons(t["name"], t["text_fg"])
        self.setStyleSheet(f"""
            QDialog {{
                background: {t["dialog_bg"]};
            }}
            QLabel {{
                color: {t["text_fg"]};
                background: transparent;
            }}
            QScrollArea, QScrollArea > QWidget > QWidget {{
                background: transparent;
                border: none;
                color: {t["text_fg"]};
            }}
            QComboBox, QSpinBox {{
                background: {t["solid_bg"]};
                color: {t["input_fg"]};
                border: 1px solid {t["solid_border"]};
                border-radius: 8px;
                padding: 4px 8px;
                min-height: 24px;
            }}
            QComboBox QAbstractItemView {{
                background: {t["solid_bg"]};
                color: {t["input_fg"]};
                border: 1px solid {t["solid_border"]};
                selection-background-color: {t["accent"]};
                selection-color: #FFFFFF;
                outline: 0;
            }}
            QSpinBox::up-button {{
                subcontrol-origin: border;
                subcontrol-position: top right;
                width: 18px;
                border: none;
                background: transparent;
                margin: 2px 3px 0px 0px;
            }}
            QSpinBox::down-button {{
                subcontrol-origin: border;
                subcontrol-position: bottom right;
                width: 18px;
                border: none;
                background: transparent;
                margin: 0px 3px 2px 0px;
            }}
            QSpinBox::up-arrow {{
                image: url("{up_icon}");
                width: 10px;
                height: 10px;
            }}
            QSpinBox::down-arrow, QComboBox::down-arrow {{
                image: url("{dn_icon}");
                width: 10px;
                height: 10px;
            }}
            QPushButton {{
                background: {t["input_bg"]};
                color: {t["text_fg"]};
                border: 1px solid {t["input_border"]};
                border-radius: 14px;
                padding: 6px 16px;
                font-weight: bold;
            }}
            QPushButton#primaryBtn {{
                background: {t["accent"]};
                color: #FFFFFF;
                border: none;
            }}
        """)

    def get_result(self) -> Tuple[str, int, Dict[str, str]]:
        slots: Dict[str, str] = {}
        for i, cmb in enumerate(self._slot_combos):
            val = cmb.currentData() or ""
            if val:
                slots[str(i)] = val
        return (self.cmb_theme.currentData(), self.spn_count.value(), slots)


# ---------------------------------------------------------------------------
# Custom Liquid Glass Widgets (QPainter)
# ---------------------------------------------------------------------------

class LiquidGlassCard(QWidget):
    def __init__(self, parent: Optional[QWidget] = None, radius: int = 22):
        super().__init__(parent)
        self.radius = radius
        self.theme = THEMES["light"]
        self._cursor_x = 180.0
        self.setAttribute(Qt.WA_TranslucentBackground, True)

    def apply_theme(self, theme: dict) -> None:
        self.theme = theme
        self.update()

    def set_global_cursor(self, global_pos) -> None:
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

        for offset, alpha_scale in [(6, 0.55), (3, 0.9)]:
            sh = rect.translated(0, offset)
            c = QColor(*t["glass_shadow"])
            c.setAlpha(int(c.alpha() * alpha_scale))
            p.setPen(Qt.NoPen)
            p.setBrush(c)
            p.drawRoundedRect(sh, r, r)

        grad = QLinearGradient(rect.topLeft(), rect.bottomLeft())
        grad.setColorAt(0.0, QColor(*t["glass_top"]))
        grad.setColorAt(1.0, QColor(*t["glass_bottom"]))
        p.setBrush(grad)
        p.setPen(Qt.NoPen)
        p.drawRoundedRect(rect, r, r)

        p.setBrush(Qt.NoBrush)
        p.setPen(QPen(QColor(*t["disp_a"]), 1.4))
        p.drawRoundedRect(rect.adjusted(-0.8, -0.8, 0.0, 0.0), r, r)
        p.setPen(QPen(QColor(*t["disp_b"]), 1.4))
        p.drawRoundedRect(rect.adjusted(0.0, 0.0, 0.8, 0.8), r, r)

        p.setPen(QPen(QColor(*t["glass_rim_outer"]), 1.4))
        p.drawRoundedRect(rect, r, r)
        p.setPen(QPen(QColor(*t["glass_rim_inner"]), 1.0))
        p.drawRoundedRect(rect.adjusted(2.0, 2.0, -2.0, -2.0), max(2.0, r - 2.0), max(2.0, r - 2.0))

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

    def set_mode_silent(self, mode: str) -> None:
        self.mode = mode
        self._target_idx = self._mode_to_idx(mode)
        self._pos = float(self._target_idx)
        self.update()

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

        p.setBrush(QColor(*t["seg_track"]))
        p.setPen(QPen(QColor(*t["seg_rim"]), 1.2))
        p.drawRoundedRect(outer, r, r)

        seg_w = (self.width() - 8) / len(self.OPTIONS)
        dx = 4.0 + self._pos * seg_w
        droplet = QRectF(dx, 4.0, seg_w, self.height() - 8.0)
        p.setBrush(QColor(*t["seg_droplet"]))
        p.setPen(QPen(QColor(*t["glass_rim_outer"]), 1.0))
        p.drawRoundedRect(droplet, droplet.height() / 2.0, droplet.height() / 2.0)

        p.setPen(QPen(QColor(255, 255, 255, 165), 1.4, Qt.SolidLine, Qt.RoundCap))
        p.drawLine(
            QPointF(droplet.left() + 14, droplet.top() + 2.2),
            QPointF(droplet.right() - 14, droplet.top() + 2.2),
        )

        for i, (_, label) in enumerate(self.OPTIONS):
            rect = QRectF(4.0 + i * seg_w, 0, seg_w, self.height())
            active = i == self._target_idx
            p.setFont(QFont("Segoe UI", 9, QFont.Bold if active else QFont.Normal))
            p.setPen(QColor(t["seg_active_fg"] if active else t["seg_fg"]))
            p.drawText(rect, Qt.AlignCenter, label)
        p.end()


class SkyBackdrop(QWidget):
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

        disc = QRadialGradient(sx - 6, sy - 6, 28)
        disc.setColorAt(0.0, QColor(t["sun_core"]))
        disc.setColorAt(1.0, QColor(t["sun_inner"]))
        p.setBrush(disc)
        p.drawEllipse(QPointF(sx, sy), 24, 24)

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
        p.setPen(Qt.NoPen)
        for st in self.stars:
            x, y, r = st["rx"] * w, st["ry"] * h, st["r"]
            alpha = int(115 + 140 * (0.5 + 0.5 * math.sin(self._tick * 0.08 + st["phase"])))
            col = QColor(t["star_colors"][st["ci"]])
            col.setAlpha(alpha)
            p.setBrush(col)
            p.drawEllipse(QPointF(x, y), r, r)

        mx, my = float(w - 78), 52.0
        glow = QRadialGradient(mx, my, 64)
        g_col = QColor(*t["moon_glow"])
        glow.setColorAt(0.0, g_col)
        g_zero = QColor(g_col.red(), g_col.green(), g_col.blue(), 0)
        glow.setColorAt(1.0, g_zero)
        p.setBrush(glow)
        p.drawEllipse(QPointF(mx, my), 64, 64)

        moon_path = QPainterPath()
        moon_path.addEllipse(QPointF(mx, my), 24, 24)
        cut_path = QPainterPath()
        cut_path.addEllipse(QPointF(mx + 10, my - 9), 21, 21)
        crescent = moon_path.subtracted(cut_path)

        p.setBrush(QColor(t["moon_core"]))
        p.drawPath(crescent)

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
        self.resize(1100, 720)
        self.setMinimumSize(960, 620)

        icon_path = resource_path(ICON_FILENAME)
        if os.path.exists(icon_path):
            self.setWindowIcon(QIcon(icon_path))

        # Load persisted settings
        self.settings = load_settings()
        self.theme_mode: str = self.settings.get("theme_mode", "system")
        self.radial_count: int = int(self.settings.get("radial_count", 6))
        self.radial_slots: Dict[str, str] = dict(self.settings.get("radial_slots", {}))

        self.active_theme_name = (
            detect_system_theme() if self.theme_mode == "system" else self.theme_mode
        )
        self.theme = THEMES[self.active_theme_name]

        # Categories start EMPTY by default
        self.categories: List[str] = []
        self.transactions: List[Transaction] = []
        self.deleted_stack: List[Transaction] = []
        self._next_tx_id = 1

        # Radial menu press-and-hold state
        self._radial_popup = RadialCategoryPopup(self.theme, self)
        self._radial_hold_timer = QTimer(self)
        self._radial_hold_timer.setSingleShot(True)
        self._radial_hold_timer.setInterval(170)
        self._radial_hold_timer.timeout.connect(self._open_radial_menu)
        self._radial_active = False
        self._radial_press_global = QPoint(0, 0)

        # Build UI
        self.backdrop = SkyBackdrop(self)
        self.setCentralWidget(self.backdrop)
        self._build_ui()
        self._apply_theme(self.active_theme_name)

        self.setMouseTracking(True)
        self.backdrop.setMouseTracking(True)

        # Install event filter on category column container & combobox for hold-left-click
        self.col2_widget.installEventFilter(self)
        self.cmb_category.installEventFilter(self)

        # Auto-watch OS theme
        self._sys_timer = QTimer(self)
        self._sys_timer.setInterval(2000)
        self._sys_timer.timeout.connect(self._check_system_theme)
        self._sys_timer.start()

    def _build_ui(self) -> None:
        root_layout = QVBoxLayout(self.backdrop)
        root_layout.setContentsMargins(24, 18, 24, 20)
        root_layout.setSpacing(14)

        # ---- Top Bar ----
        top_bar = QHBoxLayout()
        top_bar.setContentsMargins(2, 4, 114, 4)
        top_bar.setSpacing(14)

        self.theme_switch = LiquidThemeSegmented(initial_mode=self.theme_mode)
        self.theme_switch.mode_changed.connect(self._on_theme_mode_changed)
        top_bar.addWidget(self.theme_switch, 0, Qt.AlignVCenter)

        self.lbl_app_title = QLabel("Hỗ Trợ Sao Kê")
        self.lbl_app_title.setFont(QFont("Segoe UI", 17, QFont.Bold))
        top_bar.addWidget(self.lbl_app_title, 0, Qt.AlignVCenter)

        top_bar.addStretch(1)

        self.btn_settings = QPushButton("⚙ Cài đặt")
        self.btn_settings.setObjectName("glassBtn")
        self.btn_settings.setCursor(Qt.PointingHandCursor)
        self.btn_settings.setMinimumHeight(34)
        self.btn_settings.clicked.connect(self._open_settings)
        top_bar.addWidget(self.btn_settings, 0, Qt.AlignVCenter)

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
        for idx, text in enumerate(["1. Ngày / Thời gian", "2. Phân loại", "3. Số tiền", "4. Nội dung"]):
            lbl = QLabel(text)
            lbl.setFont(QFont("Segoe UI", 10, QFont.Bold))
            grid.addWidget(lbl, 0, idx)
            self.col_labels.append(lbl)

        # Column 1: Date + Optional Time
        now = datetime.now()
        col1 = QVBoxLayout()
        col1.setSpacing(6)
        date_row = QHBoxLayout()
        date_row.setSpacing(6)

        self.spn_day = QSpinBox()
        self.spn_day.setRange(1, 31)
        self.spn_day.setValue(now.day)
        self.spn_day.setAlignment(Qt.AlignCenter)

        self.spn_month = QSpinBox()
        self.spn_month.setRange(1, 12)
        self.spn_month.setValue(now.month)
        self.spn_month.setAlignment(Qt.AlignCenter)

        self.spn_year = QSpinBox()
        self.spn_year.setRange(1900, 2100)
        self.spn_year.setValue(now.year)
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
        self.spn_hour = QSpinBox()
        self.spn_hour.setRange(0, 23)
        self.spn_hour.setValue(now.hour)
        self.spn_hour.setAlignment(Qt.AlignCenter)
        self.spn_minute = QSpinBox()
        self.spn_minute.setRange(0, 59)
        self.spn_minute.setValue(now.minute)
        self.spn_minute.setAlignment(Qt.AlignCenter)
        time_row.addWidget(QLabel("Giờ"))
        time_row.addWidget(self.spn_hour, 1)
        time_row.addWidget(QLabel("Phút"))
        time_row.addWidget(self.spn_minute, 1)
        self.time_widget.setVisible(False)
        col1.addWidget(self.time_widget)
        col1.addStretch(1)
        grid.addLayout(col1, 1, 0)

        # Column 2: Category (empty by default, hold left click opens Radial Pie Menu)
        self.col2_widget = QWidget()
        col2 = QVBoxLayout(self.col2_widget)
        col2.setContentsMargins(0, 0, 0, 0)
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
        grid.addWidget(self.col2_widget, 1, 1)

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
        tbl_top.setSpacing(8)
        self.lbl_table_title = QLabel("Danh sách sao kê")
        self.lbl_table_title.setFont(QFont("Segoe UI", 10, QFont.Bold))
        tbl_top.addWidget(self.lbl_table_title)
        tbl_top.addStretch(1)

        self.btn_export = QPushButton("Xuất Excel")
        self.btn_export.setObjectName("excelBtn")
        self.btn_export.setCursor(Qt.PointingHandCursor)
        self.btn_export.setMinimumSize(118, 32)
        self.btn_export.clicked.connect(self._export_excel)
        tbl_top.addWidget(self.btn_export)

        self.btn_delete = QPushButton("✕ Xóa")
        self.btn_delete.setObjectName("dangerBtn")
        self.btn_delete.setCursor(Qt.PointingHandCursor)
        self.btn_delete.setMinimumSize(96, 32)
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
    # Radial Menu Event Filter (Hold Left Click on Column 2)
    # ------------------------------------------------------------------

    def _current_radial_labels(self) -> List[str]:
        return [self.radial_slots.get(str(i), "") for i in range(self.radial_count)]

    def _open_radial_menu(self) -> None:
        self._radial_active = True
        self.cmb_category.hidePopup()
        self._radial_popup.configure(self._current_radial_labels(), self.theme)
        self._radial_popup.show_centered_at(QCursor.pos())

    def eventFilter(self, obj, event) -> bool:
        if obj in (self.col2_widget, self.cmb_category):
            etype = event.type()
            if etype == QEvent.MouseButtonPress and event.button() == Qt.LeftButton:
                self._radial_press_global = event.globalPos()
                self._radial_hold_timer.start()
                if obj is self.cmb_category:
                    # Intercept initial press so hold opens wheel; quick release opens dropdown
                    return True
            elif etype == QEvent.MouseMove:
                if self._radial_active:
                    chosen = self._radial_popup.update_hover_global(event.globalPos())
                    if chosen and chosen in self.categories:
                        self.cmb_category.setCurrentText(chosen)
                    return True
                elif self._radial_hold_timer.isActive():
                    dist = (event.globalPos() - self._radial_press_global).manhattanLength()
                    if dist > 8:
                        self._radial_hold_timer.stop()
                        self._open_radial_menu()
                        return True
            elif etype == QEvent.MouseButtonRelease and event.button() == Qt.LeftButton:
                if self._radial_active:
                    chosen = self._radial_popup.update_hover_global(event.globalPos())
                    if chosen and chosen in self.categories:
                        self.cmb_category.setCurrentText(chosen)
                    self._radial_popup.hide()
                    self._radial_active = False
                    return True
                elif self._radial_hold_timer.isActive():
                    self._radial_hold_timer.stop()
                    if obj is self.cmb_category:
                        self.cmb_category.showPopup()
                        return True
        return super().eventFilter(obj, event)

    # ------------------------------------------------------------------
    # Theme, Specular & Settings
    # ------------------------------------------------------------------

    def mouseMoveEvent(self, event) -> None:
        gp = QCursor.pos()
        self.form_card.set_global_cursor(gp)
        self.table_card.set_global_cursor(gp)
        super().mouseMoveEvent(event)

    def _persist_settings(self) -> None:
        self.settings["theme_mode"] = self.theme_mode
        self.settings["radial_count"] = self.radial_count
        self.settings["radial_slots"] = self.radial_slots
        save_settings(self.settings)

    def _open_settings(self) -> None:
        dlg = SettingsDialog(
            parent=self,
            theme_mode=self.theme_mode,
            radial_count=self.radial_count,
            radial_slots=self.radial_slots,
            categories=self.categories,
            theme=self.theme,
        )
        if dlg.exec_() == QDialog.Accepted:
            new_mode, new_count, new_slots = dlg.get_result()
            self.radial_count = new_count
            self.radial_slots = new_slots
            self.theme_mode = new_mode
            self.theme_switch.set_mode_silent(new_mode)
            resolved = detect_system_theme() if new_mode == "system" else new_mode
            self._apply_theme(resolved)
            self._persist_settings()

    def _on_theme_mode_changed(self, mode: str) -> None:
        self.theme_mode = mode
        resolved = detect_system_theme() if mode == "system" else mode
        self._apply_theme(resolved)
        self._persist_settings()

    def _check_system_theme(self) -> None:
        if self.theme_mode == "system":
            detected = detect_system_theme()
            if detected != self.active_theme_name:
                self._apply_theme(detected)

    def _apply_theme(self, theme_name: str) -> None:
        self.active_theme_name = theme_name
        self.theme = THEMES[theme_name]
        t = self.theme
        up_icon, dn_icon = ensure_arrow_icons(t["name"], t["text_fg"])

        self.backdrop.apply_theme(t)
        self.form_card.apply_theme(t)
        self.table_card.apply_theme(t)
        self.theme_switch.apply_theme(t)

        # Sync QApplication palette so native scrollbars, popups, corners, and tool tips never flash white
        app_inst = QApplication.instance()
        if app_inst is not None:
            pal = QPalette()
            pal.setColor(QPalette.Window, QColor(t["dialog_bg"]))
            pal.setColor(QPalette.WindowText, QColor(t["text_fg"]))
            pal.setColor(QPalette.Base, QColor(t["solid_bg"]))
            pal.setColor(QPalette.AlternateBase, QColor(t["solid_alt"]))
            pal.setColor(QPalette.ToolTipBase, QColor(t["solid_bg"]))
            pal.setColor(QPalette.ToolTipText, QColor(t["text_fg"]))
            pal.setColor(QPalette.Text, QColor(t["text_fg"]))
            pal.setColor(QPalette.Button, QColor(t["solid_btn"]))
            pal.setColor(QPalette.ButtonText, QColor(t["text_fg"]))
            pal.setColor(QPalette.Highlight, QColor(t["accent"]))
            pal.setColor(QPalette.HighlightedText, QColor("#FFFFFF"))
            app_inst.setPalette(pal)

        qss = f"""
            QDialog, QMessageBox, QInputDialog {{
                background: {t["dialog_bg"]};
                color: {t["text_fg"]};
            }}
            QInputDialog QLineEdit {{
                background: {t["solid_bg"]};
                color: {t["input_fg"]};
                border: 1px solid {t["solid_border"]};
                border-radius: 8px;
                padding: 4px 8px;
            }}
            QMessageBox QLabel, QInputDialog QLabel {{
                color: {t["text_fg"]};
                background: transparent;
            }}
            QMessageBox QPushButton, QInputDialog QPushButton {{
                background: {t["solid_btn"]};
                color: {t["text_fg"]};
                border: 1px solid {t["input_border"]};
                border-radius: 8px;
                padding: 5px 16px;
                min-width: 72px;
            }}
            QMessageBox QPushButton:hover, QInputDialog QPushButton:hover {{
                border: 1px solid {t["input_focus"]};
            }}
            QLabel {{
                color: {t["text_fg"]};
                background: transparent;
            }}
            QCheckBox {{
                color: {t["text_fg"]};
                background: transparent;
                spacing: 6px;
            }}
            QSpinBox {{
                padding-right: 18px;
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
            QComboBox QAbstractItemView, QComboBox QListView {{
                background-color: {t["solid_bg"]};
                color: {t["input_fg"]};
                border: 1px solid {t["solid_border"]};
                selection-background-color: {t["accent"]};
                selection-color: #FFFFFF;
                outline: 0;
            }}
            QSpinBox::up-button {{
                subcontrol-origin: border;
                subcontrol-position: top right;
                width: 18px;
                border: none;
                background: transparent;
                margin: 2px 3px 0px 0px;
            }}
            QSpinBox::down-button {{
                subcontrol-origin: border;
                subcontrol-position: bottom right;
                width: 18px;
                border: none;
                background: transparent;
                margin: 0px 3px 2px 0px;
            }}
            QSpinBox::up-arrow {{
                image: url("{up_icon}");
                width: 10px;
                height: 10px;
            }}
            QSpinBox::down-arrow, QComboBox::down-arrow {{
                image: url("{dn_icon}");
                width: 10px;
                height: 10px;
            }}
            QCheckBox::indicator {{
                width: 16px;
                height: 16px;
                border-radius: 4px;
                border: 1.4px solid {t["solid_border"]};
                background: {t["solid_bg"]};
            }}
            QCheckBox::indicator:checked {{
                background: {t["accent"]};
                border: 1.4px solid {t["accent"]};
            }}
            QToolTip, QMenu {{
                background: {t["solid_bg"]};
                color: {t["text_fg"]};
                border: 1px solid {t["solid_border"]};
                padding: 4px 8px;
            }}
            QMenu::item:selected {{
                background: {t["accent"]};
                color: #FFFFFF;
            }}
            QAbstractScrollArea::corner, QTableCornerButton::section {{
                background: {t["solid_bg"]};
                border: none;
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
            QPushButton#excelBtn {{
                background: {t["excel_bg"]};
                color: #FFFFFF;
                border: 1px solid rgba(255, 255, 255, 110);
                border-radius: 15px;
                padding: 4px 14px;
                font-weight: bold;
            }}
            QPushButton#excelBtn:hover {{
                background: {t["excel_hover"]};
            }}
            QPushButton#excelBtn:pressed {{
                background: {t["excel_press"]};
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
            QHeaderView {{
                background: {t["solid_alt"]};
                border: none;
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
    # Core Actions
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

        # Auto-assign to first empty radial slot if available
        for i in range(self.radial_count):
            key = str(i)
            if not self.radial_slots.get(key):
                self.radial_slots[key] = name
                self._persist_settings()
                break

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

        # Clear removed category from radial slots
        for key in list(self.radial_slots.keys()):
            if self.radial_slots[key] == current:
                del self.radial_slots[key]
        self._persist_settings()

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
        for row in range(self.table.rowCount()):
            item = self.table.item(row, 0)
            if item and int(item.data(Qt.UserRole)) == tx.tx_id:
                self.table.selectRow(row)
                self.table.scrollToItem(item)
                break

    def _export_excel(self) -> None:
        if not self.transactions:
            QMessageBox.information(self, "Thông báo", "Chưa có dữ liệu sao kê để xuất.")
            return
        if not HAS_OPENPYXL:
            QMessageBox.warning(
                self,
                "Thiếu thư viện openpyxl",
                "Vui lòng cài đặt openpyxl trước khi xuất Excel:\n\npython -m pip install openpyxl",
            )
            return

        default_name = f"sao_ke_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
        file_path, _ = QFileDialog.getSaveFileName(
            self,
            "Xuất file Excel",
            default_name,
            "Excel Workbook (*.xlsx)",
        )
        if not file_path:
            return
        if not file_path.lower().endswith(".xlsx"):
            file_path += ".xlsx"

        try:
            export_transactions_to_excel(self.transactions, file_path)
            QMessageBox.information(
                self,
                "Xuất thành công",
                f"Đã xuất file Excel:\n{file_path}",
            )
        except Exception as err:
            QMessageBox.critical(self, "Lỗi xuất Excel", str(err))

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
            amt_item.setFont(QFont("Segoe UI", 9, QFont.Bold))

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
    app.setStyle("Fusion")
    icon_path = resource_path(ICON_FILENAME)
    if os.path.exists(icon_path):
        app.setWindowIcon(QIcon(icon_path))
    win = StatementWindow()
    win.show()
    sys.exit(app.exec_())


if __name__ == "__main__":
    main()
