"""Enterprise UI theme tokens, QSS stylesheet, and formatting helpers for PySide6."""

from __future__ import annotations

from dataclasses import dataclass
from typing import Any


# ---------------------------------------------------------------------------
# Color Palette (Modern Enterprise Procurement Light Theme)
# ---------------------------------------------------------------------------
COLORS = {
    "bg_canvas": "#F3F6FA",
    "bg_surface": "#FFFFFF",
    "bg_subtle": "#F8FAFC",
    "bg_hover": "#EFF6FF",
    "bg_selected": "#DBEAFE",
    "border": "#E2E8F0",
    "border_strong": "#CBD5E1",
    "text_primary": "#0F172A",
    "text_secondary": "#475569",
    "text_muted": "#94A3B8",
    "primary": "#1D4ED8",
    "primary_hover": "#1E40AF",
    "primary_pressed": "#1E3A8A",
    "primary_light": "#EFF6FF",
    "success": "#059669",
    "success_bg": "#ECFDF5",
    "success_border": "#A7F3D0",
    "info": "#0284C7",
    "info_bg": "#F0F9FF",
    "info_border": "#BAE6FD",
    "warning": "#D97706",
    "warning_bg": "#FFFBEB",
    "warning_border": "#FDE68A",
    "danger": "#DC2626",
    "danger_bg": "#FEF2F2",
    "danger_border": "#FECACA",
    "purple": "#7C3AED",
    "purple_bg": "#F5F3FF",
    "purple_border": "#DDD6FE",
    "neutral": "#475569",
    "neutral_bg": "#F1F5F9",
    "neutral_border": "#CBD5E1",
}


@dataclass(frozen=True)
class LevelStyle:
    """Visual representation for a ReasonablenessLevel badge/pill."""

    key: str
    label: str
    fg: str
    bg: str
    border: str
    dot: str


LEVEL_STYLES: dict[str, LevelStyle] = {
    "ADVANTAGE": LevelStyle(
        key="ADVANTAGE",
        label="价格优势",
        fg="#047857",
        bg="#ECFDF5",
        border="#6EE7B7",
        dot="#10B981",
    ),
    "REASONABLE": LevelStyle(
        key="REASONABLE",
        label="价格合理",
        fg="#0369A1",
        bg="#F0F9FF",
        border="#7DD3FC",
        dot="#0EA5E9",
    ),
    "SLIGHTLY_HIGH": LevelStyle(
        key="SLIGHTLY_HIGH",
        label="略偏高",
        fg="#B45309",
        bg="#FFFBEB",
        border="#FCD34D",
        dot="#F59E0B",
    ),
    "TOO_HIGH": LevelStyle(
        key="TOO_HIGH",
        label="偏高需说明",
        fg="#B91C1C",
        bg="#FEF2F2",
        border="#FCA5A5",
        dot="#EF4444",
    ),
    "ABNORMALLY_LOW": LevelStyle(
        key="ABNORMALLY_LOW",
        label="异常偏低",
        fg="#6D28D9",
        bg="#F5F3FF",
        border="#C4B5FD",
        dot="#8B5CF6",
    ),
    "INSUFFICIENT_DATA": LevelStyle(
        key="INSUFFICIENT_DATA",
        label="样本不足",
        fg="#475569",
        bg="#F1F5F9",
        border="#CBD5E1",
        dot="#94A3B8",
    ),
    "PENDING": LevelStyle(
        key="PENDING",
        label="待比价",
        fg="#64748B",
        bg="#F8FAFC",
        border="#E2E8F0",
        dot="#CBD5E1",
    ),
}

# Alias map from Chinese labels or enum names/values -> canonical key
_LEVEL_ALIASES: dict[str, str] = {
    "advantage": "ADVANTAGE",
    "价格优势": "ADVANTAGE",
    "reasonable": "REASONABLE",
    "价格合理": "REASONABLE",
    "slightly_high": "SLIGHTLY_HIGH",
    "略偏高": "SLIGHTLY_HIGH",
    "略高于市场价": "SLIGHTLY_HIGH",
    "too_high": "TOO_HIGH",
    "high": "TOO_HIGH",
    "偏高": "TOO_HIGH",
    "偏高需说明": "TOO_HIGH",
    "价格偏高需说明": "TOO_HIGH",
    "abnormally_low": "ABNORMALLY_LOW",
    "异常偏低": "ABNORMALLY_LOW",
    "异常低价": "ABNORMALLY_LOW",
    "价格异常偏低需核验": "ABNORMALLY_LOW",
    "insufficient_data": "INSUFFICIENT_DATA",
    "insufficient": "INSUFFICIENT_DATA",
    "样本不足": "INSUFFICIENT_DATA",
    "市场样本不足待核验": "INSUFFICIENT_DATA",
    "pending": "PENDING",
    "待比价": "PENDING",
}


def normalize_level_key(level: Any) -> str:
    """Normalize a ReasonablenessLevel enum or string to a canonical style key."""
    if level is None:
        return "PENDING"
    name = getattr(level, "name", None)
    if isinstance(name, str) and name.upper() in LEVEL_STYLES:
        return name.upper()
    value = getattr(level, "value", level)
    raw = str(value).strip()
    if raw.upper() in LEVEL_STYLES:
        return raw.upper()
    lower = raw.lower()
    if lower in _LEVEL_ALIASES:
        return _LEVEL_ALIASES[lower]
    if raw in _LEVEL_ALIASES:
        return _LEVEL_ALIASES[raw]
    return "INSUFFICIENT_DATA"


def get_level_style(level: Any) -> LevelStyle:
    """Return LevelStyle for any ReasonablenessLevel enum or label."""
    return LEVEL_STYLES[normalize_level_key(level)]


def format_currency(value: float | None, symbol: str = "¥", decimals: int = 2) -> str:
    """Format a monetary figure with thousands separators."""
    if value is None:
        return "--"
    try:
        num = float(value)
    except (TypeError, ValueError):
        return "--"
    if num < 0:
        return f"-{symbol}{abs(num):,.{decimals}f}"
    return f"{symbol}{num:,.{decimals}f}"


def format_pct(value: float | None, signed: bool = True, decimals: int = 1) -> str:
    """Format a decimal ratio (e.g., 0.052 -> '+5.2%') as percentage string."""
    if value is None:
        return "--"
    try:
        pct = float(value) * 100.0
    except (TypeError, ValueError):
        return "--"
    if signed:
        sign = "+" if pct > 0 else ""
        return f"{sign}{pct:.{decimals}f}%"
    return f"{pct:.{decimals}f}%"


def format_quantity(value: float | int | None) -> str:
    """Format quantity cleanly without trailing .0 for whole numbers."""
    if value is None:
        return "--"
    try:
        num = float(value)
    except (TypeError, ValueError):
        return "--"
    if abs(num - round(num)) < 1e-6:
        return f"{int(round(num)):,}"
    return f"{num:,.2f}"


# ---------------------------------------------------------------------------
# Application QSS Stylesheet (PySide6 / Qt6)
# ---------------------------------------------------------------------------
APP_STYLESHEET = f"""
/* Base Typography & Surface */
QMainWindow, QDialog {{
    background-color: {COLORS['bg_canvas']};
    color: {COLORS['text_primary']};
    font-family: "Microsoft YaHei UI", "Microsoft YaHei", "PingFang SC", "Segoe UI", sans-serif;
    font-size: 13px;
}}

QWidget {{
    font-family: "Microsoft YaHei UI", "Microsoft YaHei", "PingFang SC", "Segoe UI", sans-serif;
    color: {COLORS['text_primary']};
}}

/* Menu Bar */
QMenuBar {{
    background-color: {COLORS['bg_surface']};
    border-bottom: 1px solid {COLORS['border']};
    padding: 2px 8px;
    font-size: 12px;
}}
QMenuBar::item {{
    padding: 5px 10px;
    border-radius: 4px;
    background: transparent;
}}
QMenuBar::item:selected {{
    background-color: {COLORS['bg_hover']};
    color: {COLORS['primary']};
}}
QMenu {{
    background-color: {COLORS['bg_surface']};
    border: 1px solid {COLORS['border_strong']};
    border-radius: 6px;
    padding: 4px;
}}
QMenu::item {{
    padding: 6px 24px 6px 12px;
    border-radius: 4px;
}}
QMenu::item:selected {{
    background-color: {COLORS['bg_hover']};
    color: {COLORS['primary']};
}}
QMenu::separator {{
    height: 1px;
    background: {COLORS['border']};
    margin: 4px 8px;
}}

/* Top Header & Action Bar */
QFrame#TopBar {{
    background-color: {COLORS['bg_surface']};
    border: 1px solid {COLORS['border']};
    border-radius: 10px;
}}

QLabel#AppTitle {{
    font-size: 17px;
    font-weight: 700;
    color: {COLORS['text_primary']};
}}

QLabel#AppSubtitle {{
    font-size: 12px;
    color: {COLORS['text_secondary']};
}}

QLabel#SectionTitle {{
    font-size: 14px;
    font-weight: 700;
    color: {COLORS['text_primary']};
}}

QLabel#MutedLabel {{
    font-size: 12px;
    color: {COLORS['text_secondary']};
}}

/* Cards & Panels */
QFrame#Card, QFrame#WorkspacePanel, QFrame#DetailPanel {{
    background-color: {COLORS['bg_surface']};
    border: 1px solid {COLORS['border']};
    border-radius: 10px;
}}

QFrame#KpiCard {{
    background-color: {COLORS['bg_surface']};
    border: 1px solid {COLORS['border']};
    border-radius: 10px;
}}
QFrame#KpiCard:hover {{
    border: 1px solid {COLORS['border_strong']};
}}

QFrame#ConclusionBanner {{
    background-color: {COLORS['info_bg']};
    border: 1px solid {COLORS['info_border']};
    border-radius: 8px;
}}

QFrame#LogPanel {{
    background-color: {COLORS['bg_surface']};
    border: 1px solid {COLORS['border']};
    border-radius: 8px;
}}

/* Buttons */
QPushButton {{
    background-color: {COLORS['bg_surface']};
    color: {COLORS['text_primary']};
    border: 1px solid {COLORS['border_strong']};
    border-radius: 6px;
    padding: 6px 14px;
    font-weight: 500;
    font-size: 13px;
    min-height: 20px;
}}
QPushButton:hover {{
    background-color: {COLORS['bg_subtle']};
    border-color: {COLORS['primary']};
    color: {COLORS['primary']};
}}
QPushButton:pressed {{
    background-color: {COLORS['bg_hover']};
}}
QPushButton:disabled {{
    background-color: {COLORS['bg_subtle']};
    color: {COLORS['text_muted']};
    border-color: {COLORS['border']};
}}

QPushButton#PrimaryButton {{
    background-color: {COLORS['primary']};
    color: #FFFFFF;
    border: 1px solid {COLORS['primary']};
    font-weight: 600;
}}
QPushButton#PrimaryButton:hover {{
    background-color: {COLORS['primary_hover']};
    border-color: {COLORS['primary_hover']};
    color: #FFFFFF;
}}
QPushButton#PrimaryButton:pressed {{
    background-color: {COLORS['primary_pressed']};
}}
QPushButton#PrimaryButton:disabled {{
    background-color: #93C5FD;
    border-color: #93C5FD;
    color: #FFFFFF;
}}

QPushButton#SuccessButton {{
    background-color: {COLORS['success']};
    color: #FFFFFF;
    border: 1px solid {COLORS['success']};
    font-weight: 600;
}}
QPushButton#SuccessButton:hover {{
    background-color: #047857;
    border-color: #047857;
    color: #FFFFFF;
}}
QPushButton#SuccessButton:disabled {{
    background-color: #A7F3D0;
    border-color: #A7F3D0;
    color: #FFFFFF;
}}

QPushButton#DangerButton {{
    background-color: {COLORS['danger']};
    color: #FFFFFF;
    border: 1px solid {COLORS['danger']};
    font-weight: 600;
}}
QPushButton#DangerButton:hover {{
    background-color: #B91C1C;
    border-color: #B91C1C;
    color: #FFFFFF;
}}

QPushButton#GhostButton {{
    background-color: transparent;
    border: 1px solid transparent;
    color: {COLORS['text_secondary']};
    padding: 4px 10px;
}}
QPushButton#GhostButton:hover {{
    background-color: {COLORS['bg_hover']};
    color: {COLORS['primary']};
}}

QPushButton#LinkButton {{
    background-color: {COLORS['primary_light']};
    color: {COLORS['primary']};
    border: 1px solid #BFDBFE;
    border-radius: 4px;
    padding: 2px 8px;
    font-size: 12px;
    min-height: 18px;
}}
QPushButton#LinkButton:hover {{
    background-color: #DBEAFE;
    border-color: {COLORS['primary']};
}}

QPushButton#TableActionButton {{
    background-color: {COLORS['bg_subtle']};
    color: {COLORS['text_secondary']};
    border: 1px solid {COLORS['border_strong']};
    border-radius: 4px;
    padding: 2px 8px;
    font-size: 12px;
    min-height: 18px;
}}
QPushButton#TableActionButton:hover {{
    background-color: {COLORS['bg_hover']};
    border-color: {COLORS['primary']};
    color: {COLORS['primary']};
}}

/* Filter Pill Buttons */
QPushButton#FilterPill {{
    background-color: {COLORS['bg_subtle']};
    color: {COLORS['text_secondary']};
    border: 1px solid {COLORS['border']};
    border-radius: 14px;
    padding: 4px 12px;
    font-size: 12px;
    font-weight: 500;
    min-height: 18px;
}}
QPushButton#FilterPill:hover {{
    border-color: {COLORS['primary']};
    color: {COLORS['primary']};
    background-color: {COLORS['bg_hover']};
}}
QPushButton#FilterPill:checked {{
    background-color: {COLORS['primary']};
    color: #FFFFFF;
    border-color: {COLORS['primary']};
    font-weight: 600;
}}

/* Inputs */
QLineEdit, QComboBox, QSpinBox, QDoubleSpinBox {{
    background-color: {COLORS['bg_surface']};
    border: 1px solid {COLORS['border_strong']};
    border-radius: 6px;
    padding: 5px 10px;
    color: {COLORS['text_primary']};
    min-height: 22px;
    selection-background-color: {COLORS['bg_selected']};
    selection-color: {COLORS['text_primary']};
}}
QLineEdit:focus, QComboBox:focus, QSpinBox:focus, QDoubleSpinBox:focus,
QTextEdit:focus, QPlainTextEdit:focus {{
    border: 1.5px solid {COLORS['primary']};
}}
QLineEdit:disabled, QComboBox:disabled, QSpinBox:disabled, QDoubleSpinBox:disabled {{
    background-color: {COLORS['bg_subtle']};
    color: {COLORS['text_muted']};
}}

QComboBox::drop-down {{
    border: none;
    width: 22px;
}}
QComboBox QAbstractItemView {{
    background-color: {COLORS['bg_surface']};
    border: 1px solid {COLORS['border_strong']};
    selection-background-color: {COLORS['bg_hover']};
    selection-color: {COLORS['primary']};
    outline: 0;
}}

QTextEdit, QPlainTextEdit {{
    background-color: {COLORS['bg_surface']};
    border: 1px solid {COLORS['border_strong']};
    border-radius: 6px;
    padding: 8px;
    color: {COLORS['text_primary']};
}}

QPlainTextEdit#LogViewer {{
    background-color: #0F172A;
    color: #E2E8F0;
    border: 1px solid #1E293B;
    border-radius: 6px;
    font-family: "Consolas", "Cascadia Mono", "Microsoft YaHei UI", monospace;
    font-size: 12px;
    padding: 6px 8px;
}}

/* Tables */
QTableWidget, QTableView {{
    background-color: {COLORS['bg_surface']};
    alternate-background-color: #FAFBFD;
    gridline-color: #EDF2F7;
    border: 1px solid {COLORS['border']};
    border-radius: 6px;
    selection-background-color: {COLORS['bg_selected']};
    selection-color: {COLORS['text_primary']};
    outline: 0;
}}
QTableWidget::item, QTableView::item {{
    padding: 5px 8px;
    border-bottom: 1px solid #F1F5F9;
}}
QTableWidget::item:selected, QTableView::item:selected {{
    background-color: {COLORS['bg_selected']};
    color: {COLORS['text_primary']};
}}
QHeaderView::section {{
    background-color: #F8FAFC;
    color: {COLORS['text_secondary']};
    font-weight: 600;
    font-size: 12px;
    padding: 7px 8px;
    border: none;
    border-right: 1px solid {COLORS['border']};
    border-bottom: 1px solid {COLORS['border_strong']};
}}
QHeaderView::section:last {{
    border-right: none;
}}

/* Splitter */
QSplitter::handle {{
    background-color: transparent;
}}
QSplitter::handle:horizontal {{
    width: 8px;
}}
QSplitter::handle:vertical {{
    height: 8px;
}}
QSplitter::handle:hover {{
    background-color: #DBEAFE;
    border-radius: 3px;
}}

/* Progress Bar */
QProgressBar {{
    background-color: #E2E8F0;
    border: none;
    border-radius: 5px;
    text-align: center;
    font-size: 11px;
    font-weight: 600;
    color: {COLORS['text_primary']};
    min-height: 16px;
    max-height: 16px;
}}
QProgressBar::chunk {{
    background-color: {COLORS['primary']};
    border-radius: 5px;
}}

/* Tabs */
QTabWidget::pane {{
    border: 1px solid {COLORS['border']};
    border-radius: 8px;
    background-color: {COLORS['bg_surface']};
    top: -1px;
}}
QTabBar::tab {{
    background-color: {COLORS['bg_subtle']};
    color: {COLORS['text_secondary']};
    border: 1px solid {COLORS['border']};
    border-bottom: none;
    border-top-left-radius: 6px;
    border-top-right-radius: 6px;
    padding: 7px 16px;
    margin-right: 4px;
    font-weight: 500;
}}
QTabBar::tab:selected {{
    background-color: {COLORS['bg_surface']};
    color: {COLORS['primary']};
    font-weight: 600;
}}

/* GroupBox */
QGroupBox {{
    font-weight: 600;
    color: {COLORS['text_primary']};
    border: 1px solid {COLORS['border']};
    border-radius: 8px;
    margin-top: 12px;
    padding: 12px 10px 10px 10px;
    background-color: {COLORS['bg_surface']};
}}
QGroupBox::title {{
    subcontrol-origin: margin;
    subcontrol-position: top left;
    left: 12px;
    padding: 0 6px;
    color: {COLORS['text_primary']};
}}

/* CheckBox (preserve native Fusion checkmark indicator) */
QCheckBox {{
    spacing: 6px;
    color: {COLORS['text_primary']};
}}

/* Scrollbars */
QScrollBar:vertical {{
    background: transparent;
    width: 9px;
    margin: 2px;
}}
QScrollBar::handle:vertical {{
    background: #CBD5E1;
    border-radius: 4px;
    min-height: 28px;
}}
QScrollBar::handle:vertical:hover {{
    background: #94A3B8;
}}
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{
    height: 0px;
}}
QScrollBar:horizontal {{
    background: transparent;
    height: 9px;
    margin: 2px;
}}
QScrollBar::handle:horizontal {{
    background: #CBD5E1;
    border-radius: 4px;
    min-width: 28px;
}}
QScrollBar::handle:horizontal:hover {{
    background: #94A3B8;
}}
QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal {{
    width: 0px;
}}

/* ToolTip */
QToolTip {{
    background-color: #1E293B;
    color: #F8FAFC;
    border: 1px solid #334155;
    border-radius: 4px;
    padding: 5px 8px;
    font-size: 12px;
}}
"""
