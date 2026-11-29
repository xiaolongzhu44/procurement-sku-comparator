"""Main executable entry point for 采购SKU价格合理性比价系统.

Works identically when executed via:
- `python -m src.main`
- `python src/main.py`
- PyInstaller frozen Windows executable (`采购价格合理性比价系统.exe`)
"""

from __future__ import annotations

import logging
import sys
import traceback
from pathlib import Path


def _ensure_project_root_on_path() -> None:
    """Ensure the repository root is importable when launched as a direct script."""
    if getattr(sys, "frozen", False):
        return
    root_dir = str(Path(__file__).resolve().parents[1])
    if root_dir not in sys.path:
        sys.path.insert(0, root_dir)


def _configure_logging() -> None:
    """Configure logging safely even under PyInstaller windowed mode (stdout/stderr may be None)."""
    handlers: list[logging.Handler] = []
    if sys.stderr is not None:
        handlers.append(logging.StreamHandler(sys.stderr))
    else:
        handlers.append(logging.NullHandler())

    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
        handlers=handlers,
    )


def _show_fatal_error(exc: BaseException) -> None:
    """Display a readable crash dialog if GUI startup fails in windowed .exe mode."""
    tb = "".join(traceback.format_exception(type(exc), exc, exc.__traceback__))
    logging.error("Fatal startup error:\n%s", tb)
    try:
        from PySide6.QtWidgets import QApplication, QMessageBox

        app = QApplication.instance() or QApplication(sys.argv)
        QMessageBox.critical(
            None,
            "程序启动异常",
            f"采购SKU价格合理性比价系统启动时发生错误：\n\n{exc}\n\n详细日志：\n{tb[:1200]}",
        )
    except Exception:
        pass


def main(argv: list[str] | None = None) -> int:
    _ensure_project_root_on_path()
    _configure_logging()

    args = list(sys.argv[1:] if argv is None else argv)
    load_demo = "--demo" in args

    try:
        from src.ui.app import launch_app

        return launch_app(argv=sys.argv, load_demo=load_demo)
    except Exception as exc:
        _show_fatal_error(exc)
        return 1


if __name__ == "__main__":
    sys.exit(main())
