"""Reusable PySide6 UI widgets for 采购SKU价格合理性比价系统."""

from __future__ import annotations

from datetime import datetime
from typing import Any

from PySide6.QtCore import QPointF, QRectF, Qt, Signal
from PySide6.QtGui import QBrush, QColor, QFont, QFontMetrics, QPainter, QPen, QPolygonF
from PySide6.QtWidgets import (
    QButtonGroup,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPlainTextEdit,
    QProgressBar,
    QPushButton,
    QSizePolicy,
    QVBoxLayout,
    QWidget,
)

from src.ui.styles import (
    COLORS,
    format_currency,
    format_pct,
    get_level_style,
    normalize_level_key,
)


class KpiCard(QFrame):
    """Executive KPI metric card with colored accent strip, primary value, and subtitle."""

    def __init__(
        self,
        title: str,
        value: str = "--",
        subtitle: str = "",
        accent_color: str = COLORS["primary"],
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setObjectName("KpiCard")
        self.setMinimumHeight(86)
        self.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)

        outer = QHBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)

        self._accent_bar = QFrame(self)
        self._accent_bar.setFixedWidth(4)
        self._accent_bar.setStyleSheet(
            f"background-color: {accent_color}; border-top-left-radius: 9px; border-bottom-left-radius: 9px;"
        )
        outer.addWidget(self._accent_bar)

        body = QVBoxLayout()
        body.setContentsMargins(14, 10, 14, 10)
        body.setSpacing(3)

        self._title_label = QLabel(title, self)
        self._title_label.setStyleSheet(
            f"font-size: 12px; font-weight: 500; color: {COLORS['text_secondary']};"
        )
        body.addWidget(self._title_label)

        self._value_label = QLabel(value, self)
        self._value_label.setStyleSheet(
            f"font-size: 20px; font-weight: 700; color: {COLORS['text_primary']};"
        )
        body.addWidget(self._value_label)

        self._subtitle_label = QLabel(subtitle, self)
        self._subtitle_label.setStyleSheet(
            f"font-size: 11px; color: {COLORS['text_muted']};"
        )
        body.addWidget(self._subtitle_label)

        outer.addLayout(body, 1)

    def set_accent(self, color: str) -> None:
        self._accent_bar.setStyleSheet(
            f"background-color: {color}; border-top-left-radius: 9px; border-bottom-left-radius: 9px;"
        )

    def set_data(
        self,
        value: str,
        subtitle: str = "",
        value_color: str | None = None,
        accent_color: str | None = None,
    ) -> None:
        self._value_label.setText(value)
        self._subtitle_label.setText(subtitle)
        fg = value_color or COLORS["text_primary"]
        self._value_label.setStyleSheet(
            f"font-size: 20px; font-weight: 700; color: {fg};"
        )
        if accent_color:
            self.set_accent(accent_color)


class ConclusionBanner(QFrame):
    """Summary banner displaying overall procurement reasonableness conclusion."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setObjectName("ConclusionBanner")
        self.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Minimum)

        layout = QHBoxLayout(self)
        layout.setContentsMargins(14, 9, 14, 9)
        layout.setSpacing(10)

        self._tag_label = QLabel("综合结论", self)
        self._tag_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self._tag_label.setFixedHeight(22)
        layout.addWidget(self._tag_label)

        self._text_label = QLabel(
            "请导入采购清单 Excel/CSV 或加载示例数据，然后点击「开始联网比价」获取公开市场参考价与合理性结论。",
            self,
        )
        self._text_label.setWordWrap(True)
        self._text_label.setStyleSheet(
            f"font-size: 13px; font-weight: 500; color: {COLORS['text_primary']};"
        )
        layout.addWidget(self._text_label, 1)

        self.set_status("info", "待开始", self._text_label.text())

    def set_status(self, tone: str, tag: str, message: str) -> None:
        """Update visual tone ('success', 'info', 'warning', 'danger')."""
        palette = {
            "success": (COLORS["success_bg"], COLORS["success_border"], COLORS["success"], "#065F46"),
            "info": (COLORS["info_bg"], COLORS["info_border"], COLORS["info"], "#0C4A6E"),
            "warning": (COLORS["warning_bg"], COLORS["warning_border"], COLORS["warning"], "#78350F"),
            "danger": (COLORS["danger_bg"], COLORS["danger_border"], COLORS["danger"], "#7F1D1D"),
        }
        bg, border, badge_bg, text_fg = palette.get(tone, palette["info"])
        self.setStyleSheet(
            f"QFrame#ConclusionBanner {{ background-color: {bg}; border: 1px solid {border}; border-radius: 8px; }}"
        )
        self._tag_label.setText(tag)
        self._tag_label.setStyleSheet(
            f"background-color: {badge_bg}; color: #FFFFFF; border-radius: 4px; "
            f"padding: 2px 8px; font-size: 12px; font-weight: 600;"
        )
        self._text_label.setText(message)
        self._text_label.setStyleSheet(
            f"font-size: 13px; font-weight: 500; color: {text_fg};"
        )


class StatusBadge(QLabel):
    """Pill-shaped reasonableness conclusion badge suitable for tables and headers."""

    def __init__(self, level: Any = "PENDING", parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.set_level(level)

    def set_level(self, level: Any) -> None:
        style = get_level_style(level)
        self.setText(f"● {style.label}")
        self.setStyleSheet(
            f"QLabel {{"
            f"  color: {style.fg};"
            f"  background-color: {style.bg};"
            f"  border: 1px solid {style.border};"
            f"  border-radius: 10px;"
            f"  padding: 2px 9px;"
            f"  font-size: 12px;"
            f"  font-weight: 600;"
            f"}}"
        )


class PricePositionWidget(QWidget):
    """Visual horizontal price comparison chart showing market range vs procurement price."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setMinimumHeight(92)
        self.setMaximumHeight(104)
        self.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)

        self._procurement_price: float | None = None
        self._market_min: float | None = None
        self._market_benchmark: float | None = None
        self._market_max: float | None = None
        self._benchmark_label: str = "市场中位价"
        self._deviation_pct: float | None = None
        self._level_key: str = "PENDING"

    def set_prices(
        self,
        procurement_price: float | None,
        market_min: float | None,
        market_benchmark: float | None,
        market_max: float | None,
        deviation_pct: float | None,
        level: Any = "PENDING",
        benchmark_label: str = "市场中位价",
    ) -> None:
        self._procurement_price = procurement_price
        self._market_min = market_min
        self._market_benchmark = market_benchmark
        self._market_max = market_max
        self._deviation_pct = deviation_pct
        self._level_key = normalize_level_key(level)
        self._benchmark_label = benchmark_label
        self.update()

    def clear_prices(self) -> None:
        self.set_prices(None, None, None, None, None, "PENDING")

    def paintEvent(self, event) -> None:  # noqa: N802
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)

        rect = self.rect()
        bg_rect = QRectF(0.5, 0.5, rect.width() - 1.0, rect.height() - 1.0)
        painter.setPen(QPen(QColor(COLORS["border"]), 1.0))
        painter.setBrush(QBrush(QColor(COLORS["bg_subtle"])))
        painter.drawRoundedRect(bg_rect, 8.0, 8.0)

        if (
            self._procurement_price is None
            or self._market_benchmark is None
            or self._market_min is None
            or self._market_max is None
        ):
            painter.setPen(QColor(COLORS["text_muted"]))
            painter.setFont(QFont("Microsoft YaHei UI", 9))
            painter.drawText(
                rect,
                Qt.AlignmentFlag.AlignCenter,
                "暂无有效市场价格区间数据（可执行比价或手动添加参考价）",
            )
            painter.end()
            return

        style = get_level_style(self._level_key)
        values = [
            v
            for v in (
                self._procurement_price,
                self._market_min,
                self._market_benchmark,
                self._market_max,
            )
            if v is not None and v >= 0
        ]
        if not values:
            painter.end()
            return

        lo = min(values)
        hi = max(values)
        span = hi - lo
        if span <= 1e-6:
            pad = max(lo * 0.15, 1.0)
            lo = max(0.0, lo - pad)
            hi = hi + pad
        else:
            pad = span * 0.12
            lo = max(0.0, lo - pad)
            hi = hi + pad
        total_span = max(hi - lo, 1e-6)

        margin_x = 24.0
        track_w = max(rect.width() - 2.0 * margin_x, 40.0)
        track_y = 50.0
        track_h = 8.0

        def x_of(val: float) -> float:
            ratio = (val - lo) / total_span
            return margin_x + max(0.0, min(1.0, ratio)) * track_w

        # Base track
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QColor("#E2E8F0"))
        painter.drawRoundedRect(QRectF(margin_x, track_y, track_w, track_h), 4.0, 4.0)

        # Market min -> max band
        x_min = x_of(self._market_min)
        x_max = x_of(self._market_max)
        band_w = max(x_max - x_min, 6.0)
        painter.setBrush(QColor("#93C5FD"))
        painter.drawRoundedRect(QRectF(x_min, track_y, band_w, track_h), 4.0, 4.0)

        # Market benchmark tick
        x_bm = x_of(self._market_benchmark)
        painter.setPen(QPen(QColor("#1D4ED8"), 2.0))
        painter.drawLine(QPointF(x_bm, track_y - 5.0), QPointF(x_bm, track_y + track_h + 5.0))

        # Procurement price pin (diamond/triangle + circle)
        x_proc = x_of(self._procurement_price)
        pin_color = QColor(style.dot)
        painter.setPen(QPen(QColor("#FFFFFF"), 1.5))
        painter.setBrush(pin_color)
        painter.drawEllipse(QPointF(x_proc, track_y + track_h / 2.0), 6.5, 6.5)

        # Pointer triangle above pin
        tri = QPolygonF(
            [
                QPointF(x_proc, track_y - 4.0),
                QPointF(x_proc - 5.0, track_y - 11.0),
                QPointF(x_proc + 5.0, track_y - 11.0),
            ]
        )
        painter.setPen(Qt.PenStyle.NoPen)
        painter.drawPolygon(tri)

        # Top callout text for procurement price & deviation
        callout_font = QFont("Microsoft YaHei UI", 9, QFont.Weight.Bold)
        painter.setFont(callout_font)
        dev_str = f" ({format_pct(self._deviation_pct)})" if self._deviation_pct is not None else ""
        top_text = f"采购价 {format_currency(self._procurement_price)}{dev_str}"
        fm = QFontMetrics(callout_font)
        tw = fm.horizontalAdvance(top_text)
        tx = max(10.0, min(rect.width() - tw - 10.0, x_proc - tw / 2.0))
        painter.setPen(QColor(style.fg))
        painter.drawText(QPointF(tx, 24.0), top_text)

        # Bottom labels: min / benchmark / max
        small_font = QFont("Microsoft YaHei UI", 8)
        painter.setFont(small_font)
        painter.setPen(QColor(COLORS["text_secondary"]))
        bottom_y = track_y + track_h + 22.0
        painter.drawText(
            QRectF(10.0, bottom_y - 12.0, rect.width() / 3.0, 18.0),
            Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter,
            f"市场最低 {format_currency(self._market_min)}",
        )
        painter.setPen(QColor("#1D4ED8"))
        painter.drawText(
            QRectF(rect.width() / 3.0, bottom_y - 12.0, rect.width() / 3.0, 18.0),
            Qt.AlignmentFlag.AlignCenter,
            f"{self._benchmark_label} {format_currency(self._market_benchmark)}",
        )
        painter.setPen(QColor(COLORS["text_secondary"]))
        painter.drawText(
            QRectF(rect.width() * 2.0 / 3.0 - 10.0, bottom_y - 12.0, rect.width() / 3.0, 18.0),
            Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter,
            f"市场最高 {format_currency(self._market_max)}",
        )

        painter.end()


class FilterPillBar(QWidget):
    """Search box + clickable rating filter pills with live counts."""

    filter_changed = Signal(str, str)  # (search_text, level_key_or_ALL)

    FILTER_ITEMS: list[tuple[str, str]] = [
        ("ALL", "全部"),
        ("ADVANTAGE", "价格优势"),
        ("REASONABLE", "价格合理"),
        ("SLIGHTLY_HIGH", "略偏高"),
        ("TOO_HIGH", "偏高需说明"),
        ("ABNORMALLY_LOW", "异常偏低"),
        ("INSUFFICIENT_DATA", "样本不足"),
    ]

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._active_level = "ALL"
        self._buttons: dict[str, QPushButton] = {}
        self._base_labels: dict[str, str] = {}

        layout = QHBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(6)

        self._search_input = QLineEdit(self)
        self._search_input.setPlaceholderText("搜索 SKU编码 / 商品名称 / 品牌规格 / 供应商...")
        self._search_input.setClearButtonEnabled(True)
        self._search_input.setMinimumWidth(210)
        self._search_input.setMaximumWidth(290)
        self._search_input.textChanged.connect(self._emit_filter)
        layout.addWidget(self._search_input)

        self._group = QButtonGroup(self)
        self._group.setExclusive(True)

        for key, label in self.FILTER_ITEMS:
            btn = QPushButton(label, self)
            btn.setObjectName("FilterPill")
            btn.setCheckable(True)
            btn.setCursor(Qt.CursorShape.PointingHandCursor)
            if key == "ALL":
                btn.setChecked(True)
            btn.clicked.connect(lambda checked=False, k=key: self._on_pill_clicked(k))
            self._group.addButton(btn)
            self._buttons[key] = btn
            self._base_labels[key] = label
            layout.addWidget(btn)

        layout.addStretch(1)

    def _on_pill_clicked(self, level_key: str) -> None:
        self._active_level = level_key
        self._emit_filter()

    def _emit_filter(self) -> None:
        self.filter_changed.emit(self._search_input.text().strip(), self._active_level)

    def current_filter(self) -> tuple[str, str]:
        return self._search_input.text().strip(), self._active_level

    def update_counts(self, counts: dict[str, int]) -> None:
        """Update numeric badges on each filter pill."""
        for key, btn in self._buttons.items():
            base = self._base_labels[key]
            cnt = counts.get(key, 0)
            btn.setText(f"{base} ({cnt})")

    def reset_filters(self) -> None:
        self._search_input.blockSignals(True)
        self._search_input.clear()
        self._search_input.blockSignals(False)
        self._active_level = "ALL"
        all_btn = self._buttons.get("ALL")
        if all_btn is not None:
            all_btn.setChecked(True)
        self._emit_filter()


class CollapsibleLogPanel(QFrame):
    """Bottom progress bar + collapsible activity log viewer."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setObjectName("LogPanel")
        self._expanded = False

        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 7, 12, 7)
        layout.setSpacing(6)

        header = QHBoxLayout()
        header.setSpacing(10)

        self._status_label = QLabel("就绪", self)
        self._status_label.setStyleSheet(
            f"font-size: 12px; font-weight: 600; color: {COLORS['text_primary']};"
        )
        header.addWidget(self._status_label)

        self._current_sku_label = QLabel("", self)
        self._current_sku_label.setStyleSheet(
            f"font-size: 12px; color: {COLORS['text_secondary']};"
        )
        header.addWidget(self._current_sku_label, 1)

        self._progress = QProgressBar(self)
        self._progress.setFixedWidth(240)
        self._progress.setRange(0, 100)
        self._progress.setValue(0)
        self._progress.setFormat("%v / %m (%p%)")
        self._progress.setVisible(False)
        header.addWidget(self._progress)

        self._clear_btn = QPushButton("清空日志", self)
        self._clear_btn.setObjectName("GhostButton")
        self._clear_btn.setVisible(False)
        self._clear_btn.clicked.connect(self.clear_log)
        header.addWidget(self._clear_btn)

        self._toggle_btn = QPushButton("展开运行日志 ▲", self)
        self._toggle_btn.setObjectName("GhostButton")
        self._toggle_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self._toggle_btn.clicked.connect(self.toggle_expanded)
        header.addWidget(self._toggle_btn)

        layout.addLayout(header)

        self._log_view = QPlainTextEdit(self)
        self._log_view.setObjectName("LogViewer")
        self._log_view.setReadOnly(True)
        self._log_view.setMaximumBlockCount(1000)
        self._log_view.setFixedHeight(140)
        self._log_view.setVisible(False)
        layout.addWidget(self._log_view)

    def toggle_expanded(self) -> None:
        self.set_expanded(not self._expanded)

    def set_expanded(self, expanded: bool) -> None:
        self._expanded = expanded
        self._log_view.setVisible(expanded)
        self._clear_btn.setVisible(expanded)
        self._toggle_btn.setText("收起运行日志 ▼" if expanded else "展开运行日志 ▲")

    def set_progress(self, current: int, total: int, status_text: str = "", detail_text: str = "") -> None:
        if total > 0:
            self._progress.setVisible(True)
            self._progress.setRange(0, total)
            self._progress.setValue(min(current, total))
            self._progress.setFormat(f"{current} / {total} (%p%)")
        else:
            self._progress.setVisible(False)
        if status_text:
            self._status_label.setText(status_text)
        self._current_sku_label.setText(detail_text)

    def set_current_sku(self, detail_text: str) -> None:
        self._current_sku_label.setText(detail_text)

    def set_idle(self, summary_text: str = "就绪") -> None:
        self._progress.setVisible(False)
        self._status_label.setText(summary_text)
        self._current_sku_label.setText("")

    def append_log(self, message: str, level: str = "INFO") -> None:
        ts = datetime.now().strftime("%H:%M:%S")
        self._log_view.appendPlainText(f"[{ts}] [{level}] {message}")
        scrollbar = self._log_view.verticalScrollBar()
        if scrollbar is not None:
            scrollbar.setValue(scrollbar.maximum())

    def clear_log(self) -> None:
        self._log_view.clear()
