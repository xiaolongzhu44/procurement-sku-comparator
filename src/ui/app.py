"""Application bootstrap, high-DPI configuration, icon loading, and Qt event loop launcher."""

from __future__ import annotations

import sys
from pathlib import Path
from typing import Optional

from PySide6.QtCore import Qt
from PySide6.QtGui import QFont, QIcon
from PySide6.QtWidgets import QApplication

from src.ui.styles import APP_STYLESHEET


def get_resource_path(relative_path: str) -> Path:
    """Resolve bundled resource paths cleanly for both source execution and PyInstaller frozen builds."""
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        base_dir = Path(sys._MEIPASS)  # type: ignore[attr-defined]
    else:
        base_dir = Path(__file__).resolve().parents[2]
    return base_dir / relative_path


def _load_app_icon() -> Optional[QIcon]:
    """Load application icon from assets/ (preferring .ico on Windows, falling back to .svg)."""
    for rel in ("assets/app_icon.ico", "assets/app_icon.svg"):
        candidate = get_resource_path(rel)
        if candidate.exists():
            icon = QIcon(str(candidate))
            if not icon.isNull():
                return icon
    return None


def create_application(argv: Optional[list[str]] = None) -> QApplication:
    """Create or reuse a properly themed high-DPI QApplication instance."""
    existing = QApplication.instance()
    if isinstance(existing, QApplication):
        app = existing
    else:
        # Ensure crisp scaling on Windows high-DPI displays (125%, 150%, 200%)
        QApplication.setHighDpiScaleFactorRoundingPolicy(
            Qt.HighDpiScaleFactorRoundingPolicy.PassThrough
        )
        app = QApplication(argv if argv is not None else sys.argv)

    app.setApplicationName("采购SKU价格合理性比价系统")
    app.setApplicationDisplayName("采购SKU价格合理性比价系统")
    app.setOrganizationName("ProcurementAnalytics")
    app.setStyle("Fusion")

    font = QFont("Microsoft YaHei UI", 10)
    font.setStyleStrategy(QFont.StyleStrategy.PreferAntialias)
    app.setFont(font)

    icon = _load_app_icon()
    if icon is not None:
        app.setWindowIcon(icon)

    app.setStyleSheet(APP_STYLESHEET)
    return app


def launch_app(
    argv: Optional[list[str]] = None,
    load_demo: bool = False,
) -> int:
    """Launch the desktop GUI application and enter the Qt event loop."""
    from src.ui.main_window import MainWindow

    app = create_application(argv)
    window = MainWindow()
    icon = _load_app_icon()
    if icon is not None:
        window.setWindowIcon(icon)

    if load_demo:
        window.load_demo_data()

    window.show()
    return app.exec()
