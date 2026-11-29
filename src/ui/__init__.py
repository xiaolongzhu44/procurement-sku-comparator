"""Desktop GUI package for 采购SKU价格合理性比价系统."""

from __future__ import annotations

__all__ = ["launch_app", "MainWindow"]


def __getattr__(name: str):
    if name == "launch_app":
        from src.ui.app import launch_app

        return launch_app
    if name == "MainWindow":
        from src.ui.main_window import MainWindow

        return MainWindow
    raise AttributeError(f"module {__name__!r} has no attribute {name!r}")
