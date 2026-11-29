"""Modal dialogs for column mapping, crawler/analysis settings, and manual reference quotes."""

from __future__ import annotations

from dataclasses import replace
from pathlib import Path
from typing import Optional

from PySide6.QtCore import Qt, QThread, Signal
from PySide6.QtGui import QCloseEvent
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QDoubleSpinBox,
    QFormLayout,
    QFrame,
    QGridLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QSpinBox,
    QTableWidget,
    QTableWidgetItem,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from src.core.excel_io import CANONICAL_FIELDS, FilePreview, inspect_tabular_file
from src.core.schemas import AnalysisConfig, MarketSample
from src.crawler import (
    CrawlerConfig,
    PriceCrawlerEngine,
    SourceInfo,
    SourceTestResult,
    list_available_sources,
)
from src.ui.styles import COLORS


class ColumnMappingDialog(QDialog):
    """Preview first 5 rows of an Excel/CSV file and confirm/adjust column mappings."""

    def __init__(
        self,
        file_path: str | Path,
        preview: Optional[FilePreview] = None,
        parent: Optional[QWidget] = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("导入采购清单 — 列映射确认")
        self.setMinimumSize(860, 620)
        self.resize(940, 660)

        self._file_path = str(Path(file_path))
        self._preview: FilePreview = preview or inspect_tabular_file(self._file_path, preview_rows=5)
        self._combos: dict[str, QComboBox] = {}

        self._init_ui()
        self._populate_from_preview(self._preview)

    def _init_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(16, 16, 16, 16)
        root.setSpacing(12)

        # File info + sheet selector row
        info_bar = QFrame(self)
        info_bar.setObjectName("Card")
        info_layout = QHBoxLayout(info_bar)
        info_layout.setContentsMargins(12, 10, 12, 10)
        info_layout.setSpacing(12)

        self._file_info_label = QLabel(self)
        self._file_info_label.setStyleSheet(
            f"font-size: 13px; font-weight: 600; color: {COLORS['text_primary']};"
        )
        info_layout.addWidget(self._file_info_label, 1)

        self._sheet_label = QLabel("工作表：", self)
        self._sheet_label.setStyleSheet(f"color: {COLORS['text_secondary']}; font-size: 12px;")
        info_layout.addWidget(self._sheet_label)

        self._sheet_combo = QComboBox(self)
        self._sheet_combo.setMinimumWidth(160)
        self._sheet_combo.currentTextChanged.connect(self._on_sheet_changed)
        info_layout.addWidget(self._sheet_combo)

        root.addWidget(info_bar)

        # Data preview group
        preview_group = QGroupBox("数据预览（前 5 行）", self)
        preview_layout = QVBoxLayout(preview_group)
        preview_layout.setContentsMargins(10, 12, 10, 10)

        self._preview_table = QTableWidget(self)
        self._preview_table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self._preview_table.setAlternatingRowColors(True)
        self._preview_table.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self._preview_table.verticalHeader().setVisible(True)
        self._preview_table.setMinimumHeight(185)
        self._preview_table.setMaximumHeight(225)
        preview_layout.addWidget(self._preview_table)
        root.addWidget(preview_group)

        # Column mapping group
        mapping_group = QGroupBox("字段列映射确认（带 * 为必填字段）", self)
        mapping_grid = QGridLayout(mapping_group)
        mapping_grid.setContentsMargins(14, 16, 14, 12)
        mapping_grid.setHorizontalSpacing(18)
        mapping_grid.setVerticalSpacing(10)

        for idx, (field_key, display_label, required) in enumerate(CANONICAL_FIELDS):
            row = idx // 3
            col_base = (idx % 3) * 2
            lbl_text = f"{display_label} <span style='color:#DC2626;'>*</span>" if required else display_label
            label = QLabel(lbl_text, self)
            label.setTextFormat(Qt.TextFormat.RichText)
            label.setStyleSheet(f"font-weight: {'600' if required else '500'}; font-size: 13px;")

            combo = QComboBox(self)
            combo.setMinimumWidth(165)
            self._combos[field_key] = combo

            mapping_grid.addWidget(label, row, col_base)
            mapping_grid.addWidget(combo, row, col_base + 1)

        root.addWidget(mapping_group)

        tip = QLabel(
            "提示：系统已自动识别中英文采购表头，并自动过滤合计/小计行及货币符号（¥、元、千分位逗号）。",
            self,
        )
        tip.setObjectName("MutedLabel")
        root.addWidget(tip)

        # Buttons
        btn_box = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            self,
        )
        ok_btn = btn_box.button(QDialogButtonBox.StandardButton.Ok)
        cancel_btn = btn_box.button(QDialogButtonBox.StandardButton.Cancel)
        if ok_btn is not None:
            ok_btn.setText("确认导入")
            ok_btn.setObjectName("PrimaryButton")
        if cancel_btn is not None:
            cancel_btn.setText("取消")
        btn_box.accepted.connect(self._on_accept)
        btn_box.rejected.connect(self.reject)
        root.addWidget(btn_box)

    def _populate_from_preview(self, preview: FilePreview) -> None:
        self._preview = preview
        fname = Path(preview.file_path).name
        self._file_info_label.setText(
            f"文件：{fname}   |   表头位于第 {preview.header_row_index} 行   |   "
            f"共检测到约 {preview.total_rows} 条数据行"
        )

        # Update sheet selector
        has_sheets = bool(preview.sheet_names)
        self._sheet_label.setVisible(has_sheets)
        self._sheet_combo.setVisible(has_sheets)
        if has_sheets:
            self._sheet_combo.blockSignals(True)
            self._sheet_combo.clear()
            self._sheet_combo.addItems(preview.sheet_names)
            if preview.active_sheet in preview.sheet_names:
                self._sheet_combo.setCurrentText(preview.active_sheet)
            self._sheet_combo.blockSignals(False)

        # Populate preview table
        headers = preview.headers
        rows = preview.rows
        self._preview_table.clear()
        self._preview_table.setColumnCount(len(headers))
        self._preview_table.setRowCount(len(rows))
        self._preview_table.setHorizontalHeaderLabels(headers)

        for r_idx, row in enumerate(rows):
            for c_idx in range(len(headers)):
                val = row[c_idx] if c_idx < len(row) else ""
                text = "" if val is None else str(val).strip()
                item = QTableWidgetItem(text)
                item.setToolTip(text)
                self._preview_table.setItem(r_idx, c_idx, item)

        self._preview_table.resizeColumnsToContents()
        for c_idx in range(len(headers)):
            if self._preview_table.columnWidth(c_idx) > 220:
                self._preview_table.setColumnWidth(c_idx, 220)

        # Populate column mapping comboboxes
        for field_key, combo in self._combos.items():
            combo.clear()
            combo.addItem("（不映射）", None)
            for h in headers:
                combo.addItem(h, h)
            detected = preview.detected_mapping.get(field_key)
            if detected and detected in headers:
                idx = combo.findData(detected)
                if idx >= 0:
                    combo.setCurrentIndex(idx)

    def _on_sheet_changed(self, sheet_name: str) -> None:
        if not sheet_name or sheet_name == self._preview.active_sheet:
            return
        try:
            new_preview = inspect_tabular_file(
                self._file_path, preview_rows=5, sheet_name=sheet_name
            )
            self._populate_from_preview(new_preview)
        except Exception as exc:
            QMessageBox.warning(self, "读取工作表失败", f"无法读取工作表「{sheet_name}」：\n{exc}")

    def _on_accept(self) -> None:
        mapping = self.selected_mapping()
        missing: list[str] = []
        for field_key, display_label, required in CANONICAL_FIELDS:
            if required and not mapping.get(field_key):
                missing.append(display_label)
        if missing:
            QMessageBox.warning(
                self,
                "必填字段未映射",
                f"请先为以下必填字段指定对应的数据列：\n{', '.join(missing)}",
            )
            return
        self.accept()

    def selected_mapping(self) -> dict[str, Optional[str]]:
        return {field_key: combo.currentData() for field_key, combo in self._combos.items()}

    def selected_sheet(self) -> Optional[str]:
        if self._preview.sheet_names:
            return self._sheet_combo.currentText() or None
        return None


_ACTIVE_TEST_WORKERS: set["_SourceTestWorker"] = set()


def _cleanup_test_worker(worker: "_SourceTestWorker") -> None:
    """Release strong reference and schedule Qt cleanup after QThread exits."""
    _ACTIVE_TEST_WORKERS.discard(worker)
    worker.deleteLater()


class _SourceTestWorker(QThread):
    """Background worker for testing live connectivity of enabled price sources."""

    finished_test = Signal(list)
    error_occurred = Signal(str)

    def __init__(
        self,
        crawler_config: CrawlerConfig,
        test_query: str,
        source_ids: Optional[list[str]] = None,
        parent: Optional[QWidget] = None,
    ) -> None:
        super().__init__(parent)
        self._crawler_config = crawler_config
        self._test_query = test_query
        self._source_ids = source_ids

    def run(self) -> None:
        try:
            engine = PriceCrawlerEngine(config=self._crawler_config)
            results = engine.test_sources(
                test_query=self._test_query or "得力A4打印纸",
                source_ids=self._source_ids,
            )
            self.finished_test.emit(results)
        except Exception as exc:
            self.error_occurred.emit(str(exc))


class SettingsDialog(QDialog):
    """Configure price crawler sources, network parameters, and reasonableness analysis rules."""

    def __init__(
        self,
        crawler_config: CrawlerConfig,
        analysis_config: AnalysisConfig,
        parent: Optional[QWidget] = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("比价规则与数据源设置")
        self.setMinimumSize(720, 560)
        self.resize(760, 600)

        self._initial_crawler_cfg = crawler_config
        self._initial_analysis_cfg = analysis_config
        self._sources: list[SourceInfo] = list_available_sources()
        self._source_checks: dict[str, QCheckBox] = {}
        self._source_status_labels: dict[str, QLabel] = {}
        self._test_worker: Optional[_SourceTestWorker] = None

        self._init_ui()
        self._load_values()

    def _init_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(16, 16, 16, 16)
        root.setSpacing(12)

        tabs = QTabWidget(self)
        tabs.addTab(self._build_crawler_tab(), "公开数据源与网络设置")
        tabs.addTab(self._build_analysis_tab(), "合理性判定与统计规则")
        root.addWidget(tabs, 1)

        btn_box = QDialogButtonBox(
            QDialogButtonBox.StandardButton.RestoreDefaults
            | QDialogButtonBox.StandardButton.Ok
            | QDialogButtonBox.StandardButton.Cancel,
            self,
        )
        ok_btn = btn_box.button(QDialogButtonBox.StandardButton.Ok)
        cancel_btn = btn_box.button(QDialogButtonBox.StandardButton.Cancel)
        reset_btn = btn_box.button(QDialogButtonBox.StandardButton.RestoreDefaults)
        if ok_btn is not None:
            ok_btn.setText("保存配置")
            ok_btn.setObjectName("PrimaryButton")
        if cancel_btn is not None:
            cancel_btn.setText("取消")
        if reset_btn is not None:
            reset_btn.setText("恢复默认")
            reset_btn.clicked.connect(self._restore_defaults)

        btn_box.accepted.connect(self._on_accept)
        btn_box.rejected.connect(self.reject)
        root.addWidget(btn_box)

    def _build_crawler_tab(self) -> QWidget:
        page = QWidget(self)
        layout = QVBoxLayout(page)
        layout.setContentsMargins(14, 14, 14, 14)
        layout.setSpacing(12)

        # Sources group
        sources_group = QGroupBox("启用公开比价数据源（勾选参与实时联网比价）", page)
        sg_layout = QVBoxLayout(sources_group)
        sg_layout.setContentsMargins(12, 14, 12, 10)
        sg_layout.setSpacing(8)

        scroll = QScrollArea(sources_group)
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        scroll.setMaximumHeight(210)
        inner = QWidget()
        inner_layout = QVBoxLayout(inner)
        inner_layout.setContentsMargins(0, 0, 4, 0)
        inner_layout.setSpacing(6)

        for info in self._sources:
            row_frame = QFrame(inner)
            row_frame.setStyleSheet(
                f"background-color: {COLORS['bg_subtle']}; border: 1px solid {COLORS['border']}; border-radius: 6px;"
            )
            row_layout = QHBoxLayout(row_frame)
            row_layout.setContentsMargins(10, 6, 10, 6)
            row_layout.setSpacing(8)

            chk = QCheckBox(f"{info.display_name}（{info.category}）", row_frame)
            chk.setStyleSheet("font-weight: 600;")
            self._source_checks[info.source_id] = chk
            row_layout.addWidget(chk)

            desc = QLabel(info.description, row_frame)
            desc.setStyleSheet(f"font-size: 12px; color: {COLORS['text_secondary']};")
            desc.setWordWrap(True)
            row_layout.addWidget(desc, 1)

            status_lbl = QLabel("未检测", row_frame)
            status_lbl.setMinimumWidth(145)
            status_lbl.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
            status_lbl.setStyleSheet(f"font-size: 12px; color: {COLORS['text_muted']};")
            self._source_status_labels[info.source_id] = status_lbl
            row_layout.addWidget(status_lbl)

            inner_layout.addWidget(row_frame)

        inner_layout.addStretch(1)
        scroll.setWidget(inner)
        sg_layout.addWidget(scroll)

        # Connectivity diagnostic bar
        diag_row = QHBoxLayout()
        diag_row.setSpacing(8)
        diag_row.addWidget(QLabel("测试关键词：", sources_group))
        self._test_query_edit = QLineEdit("得力A4打印纸", sources_group)
        self._test_query_edit.setMaximumWidth(220)
        diag_row.addWidget(self._test_query_edit)

        self._test_btn = QPushButton("测试数据源连通性", sources_group)
        self._test_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self._test_btn.clicked.connect(self._run_source_test)
        diag_row.addWidget(self._test_btn)

        self._test_hint_label = QLabel("点击检测当前网络环境下各平台可访问性与响应耗时", sources_group)
        self._test_hint_label.setObjectName("MutedLabel")
        diag_row.addWidget(self._test_hint_label, 1)
        sg_layout.addLayout(diag_row)

        layout.addWidget(sources_group)

        # Network & concurrency group
        net_group = QGroupBox("抓取并发与网络控制", page)
        net_grid = QGridLayout(net_group)
        net_grid.setContentsMargins(14, 14, 14, 12)
        net_grid.setHorizontalSpacing(18)
        net_grid.setVerticalSpacing(10)

        self._concurrency_spin = QSpinBox(net_group)
        self._concurrency_spin.setRange(1, 8)
        self._concurrency_spin.setSuffix(" 线程")

        self._delay_spin = QDoubleSpinBox(net_group)
        self._delay_spin.setRange(0.0, 10.0)
        self._delay_spin.setSingleStep(0.2)
        self._delay_spin.setDecimals(1)
        self._delay_spin.setSuffix(" 秒")

        self._timeout_spin = QDoubleSpinBox(net_group)
        self._timeout_spin.setRange(3.0, 60.0)
        self._timeout_spin.setSingleStep(1.0)
        self._timeout_spin.setDecimals(1)
        self._timeout_spin.setSuffix(" 秒")

        self._max_samples_spin = QSpinBox(net_group)
        self._max_samples_spin.setRange(1, 20)
        self._max_samples_spin.setSuffix(" 条/源")

        self._retries_spin = QSpinBox(net_group)
        self._retries_spin.setRange(0, 5)
        self._retries_spin.setSuffix(" 次")

        self._proxy_edit = QLineEdit(net_group)
        self._proxy_edit.setPlaceholderText("可选，如 http://127.0.0.1:7890（留空使用直连）")

        net_grid.addWidget(QLabel("并发抓取数："), 0, 0)
        net_grid.addWidget(self._concurrency_spin, 0, 1)
        net_grid.addWidget(QLabel("请求间隔延迟："), 0, 2)
        net_grid.addWidget(self._delay_spin, 0, 3)

        net_grid.addWidget(QLabel("单次请求超时："), 1, 0)
        net_grid.addWidget(self._timeout_spin, 1, 1)
        net_grid.addWidget(QLabel("每平台最多保留样本："), 1, 2)
        net_grid.addWidget(self._max_samples_spin, 1, 3)

        net_grid.addWidget(QLabel("失败重试次数："), 2, 0)
        net_grid.addWidget(self._retries_spin, 2, 1)
        net_grid.addWidget(QLabel("HTTP 代理地址："), 2, 2)
        net_grid.addWidget(self._proxy_edit, 2, 3)

        layout.addWidget(net_group)
        layout.addStretch(1)
        return page

    def _build_analysis_tab(self) -> QWidget:
        page = QWidget(self)
        layout = QVBoxLayout(page)
        layout.setContentsMargins(14, 14, 14, 14)
        layout.setSpacing(12)

        rule_group = QGroupBox("市场基准价与合理性判定阈值", page)
        form = QFormLayout(rule_group)
        form.setContentsMargins(16, 16, 16, 14)
        form.setSpacing(10)

        self._benchmark_combo = QComboBox(rule_group)
        self._benchmark_combo.addItem("市场中位价（推荐，抗极端值干扰）", "median")
        self._benchmark_combo.addItem("市场均价（算术平均值）", "mean")
        self._benchmark_combo.addItem("市场最低价（最严格控价口径）", "min")
        form.addRow("基准价计算口径：", self._benchmark_combo)

        self._advantage_spin = QDoubleSpinBox(rule_group)
        self._advantage_spin.setRange(-50.0, 0.0)
        self._advantage_spin.setSingleStep(1.0)
        self._advantage_spin.setDecimals(1)
        self._advantage_spin.setSuffix(" %")
        form.addRow("价格优势上限（低于基准）：", self._advantage_spin)

        self._reasonable_spin = QDoubleSpinBox(rule_group)
        self._reasonable_spin.setRange(0.0, 50.0)
        self._reasonable_spin.setSingleStep(1.0)
        self._reasonable_spin.setDecimals(1)
        self._reasonable_spin.setSuffix(" %")
        form.addRow("价格合理上限（上浮容差）：", self._reasonable_spin)

        self._warning_spin = QDoubleSpinBox(rule_group)
        self._warning_spin.setRange(1.0, 100.0)
        self._warning_spin.setSingleStep(1.0)
        self._warning_spin.setDecimals(1)
        self._warning_spin.setSuffix(" %")
        form.addRow("略偏高警戒上限（超过即偏高）：", self._warning_spin)

        self._low_alert_spin = QDoubleSpinBox(rule_group)
        self._low_alert_spin.setRange(-90.0, -5.0)
        self._low_alert_spin.setSingleStep(5.0)
        self._low_alert_spin.setDecimals(1)
        self._low_alert_spin.setSuffix(" %")
        form.addRow("异常偏低核验阈值（防误配）：", self._low_alert_spin)

        layout.addWidget(rule_group)

        quality_group = QGroupBox("样本质量控制与离群值剔除", page)
        q_form = QFormLayout(quality_group)
        q_form.setContentsMargins(16, 16, 16, 14)
        q_form.setSpacing(10)

        self._min_samples_spin = QSpinBox(quality_group)
        self._min_samples_spin.setRange(1, 10)
        self._min_samples_spin.setSuffix(" 条")
        q_form.addRow("最低有效市场样本数：", self._min_samples_spin)

        self._min_relevance_spin = QDoubleSpinBox(quality_group)
        self._min_relevance_spin.setRange(0.0, 1.0)
        self._min_relevance_spin.setSingleStep(0.05)
        self._min_relevance_spin.setDecimals(2)
        q_form.addRow("最低标题相关性阈值 (0~1)：", self._min_relevance_spin)

        self._iqr_check = QCheckBox(
            "启用 IQR 四分位距离群值自动剔除（有效样本 ≥ 4 条时自动过滤配件/异常高低价）",
            quality_group,
        )
        q_form.addRow("", self._iqr_check)

        layout.addWidget(quality_group)

        note = QLabel(
            "说明：修改合理性规则并保存后，将立即对当前已加载的所有 SKU 重新计算偏差率、合理性结论与 KPI 指标。",
            page,
        )
        note.setObjectName("MutedLabel")
        note.setWordWrap(True)
        layout.addWidget(note)
        layout.addStretch(1)
        return page

    def _load_values(self) -> None:
        cc = self._initial_crawler_cfg
        enabled_set = set(cc.enabled_sources)
        for sid, chk in self._source_checks.items():
            chk.setChecked(sid in enabled_set)

        self._concurrency_spin.setValue(max(1, min(8, cc.max_concurrency)))
        self._delay_spin.setValue(max(0.0, cc.request_delay_sec))
        self._timeout_spin.setValue(max(3.0, cc.timeout_sec))
        self._max_samples_spin.setValue(max(1, cc.max_samples_per_source))
        self._retries_spin.setValue(max(0, cc.max_retries))
        self._proxy_edit.setText(cc.proxy_url or "")

        ac = self._initial_analysis_cfg
        idx = self._benchmark_combo.findData(ac.benchmark_mode)
        if idx >= 0:
            self._benchmark_combo.setCurrentIndex(idx)
        self._advantage_spin.setValue(ac.advantage_upper_pct * 100.0)
        self._reasonable_spin.setValue(ac.reasonable_upper_pct * 100.0)
        self._warning_spin.setValue(ac.warning_upper_pct * 100.0)
        self._low_alert_spin.setValue(ac.low_price_alert_pct * 100.0)
        self._min_samples_spin.setValue(ac.min_samples_required)
        self._min_relevance_spin.setValue(ac.min_relevance_score)
        self._iqr_check.setChecked(ac.enable_iqr_filter)

    def _restore_defaults(self) -> None:
        self._initial_crawler_cfg = CrawlerConfig()
        self._initial_analysis_cfg = AnalysisConfig()
        self._load_values()

    def _build_current_crawler_config(self) -> CrawlerConfig:
        enabled = [sid for sid, chk in self._source_checks.items() if chk.isChecked()]
        return replace(
            self._initial_crawler_cfg,
            enabled_sources=enabled,
            max_concurrency=self._concurrency_spin.value(),
            request_delay_sec=round(self._delay_spin.value(), 2),
            timeout_sec=round(self._timeout_spin.value(), 1),
            proxy_url=self._proxy_edit.text().strip(),
            max_samples_per_source=self._max_samples_spin.value(),
            min_relevance_score=round(self._min_relevance_spin.value(), 2),
            max_retries=self._retries_spin.value(),
        )

    def _run_source_test(self) -> None:
        if self._test_worker is not None and self._test_worker.isRunning():
            return
        cfg = self._build_current_crawler_config()
        target_ids = cfg.enabled_sources or [info.source_id for info in self._sources]
        for sid, lbl in self._source_status_labels.items():
            if sid in target_ids:
                lbl.setText("检测中...")
                lbl.setStyleSheet(f"font-size: 12px; color: {COLORS['info']}; font-weight: 600;")
            else:
                lbl.setText("未启用")
                lbl.setStyleSheet(f"font-size: 12px; color: {COLORS['text_muted']};")

        self._test_btn.setEnabled(False)
        self._test_btn.setText("检测中...")
        self._test_hint_label.setText("正在向所选公开平台发送试探查询，请稍候...")

        worker = _SourceTestWorker(
            crawler_config=cfg,
            test_query=self._test_query_edit.text().strip() or "得力A4打印纸",
            source_ids=target_ids,
            parent=None,
        )
        _ACTIVE_TEST_WORKERS.add(worker)
        worker.finished_test.connect(self._on_source_test_done)
        worker.error_occurred.connect(self._on_source_test_error)
        worker.finished.connect(lambda w=worker: _cleanup_test_worker(w))
        self._test_worker = worker
        worker.start()

    def _on_source_test_done(self, results: list[SourceTestResult]) -> None:
        self._test_btn.setEnabled(True)
        self._test_btn.setText("测试数据源连通性")
        ok_count = 0
        for res in results:
            lbl = self._source_status_labels.get(res.source_id)
            if lbl is None:
                continue
            if res.ok:
                ok_count += 1
                lbl.setText(f"正常 · {res.sample_count}条 · {res.latency_ms:.0f}ms")
                lbl.setStyleSheet(f"font-size: 12px; color: {COLORS['success']}; font-weight: 600;")
            else:
                short_msg = (res.message or "不可达")[:18]
                lbl.setText(f"受限 · {short_msg}")
                lbl.setStyleSheet(f"font-size: 12px; color: {COLORS['danger']}; font-weight: 600;")
            lbl.setToolTip(f"{res.message}\n{res.sample_preview}".strip())

        self._test_hint_label.setText(
            f"检测完成：{ok_count}/{len(results)} 个数据源可正常返回价格样本（悬停状态可看详情）。"
        )

    def _on_source_test_error(self, err_msg: str) -> None:
        self._test_btn.setEnabled(True)
        self._test_btn.setText("测试数据源连通性")
        self._test_hint_label.setText(f"检测异常：{err_msg}")

    def _stop_test_worker(self) -> None:
        worker = self._test_worker
        self._test_worker = None
        if worker is None:
            return
        for sig, slot in (
            (worker.finished_test, self._on_source_test_done),
            (worker.error_occurred, self._on_source_test_error),
        ):
            try:
                sig.disconnect(slot)
            except (RuntimeError, TypeError):
                pass
        worker.setParent(None)
        if worker.isRunning():
            worker.wait(500)

    def _on_accept(self) -> None:
        enabled = [sid for sid, chk in self._source_checks.items() if chk.isChecked()]
        if not enabled:
            QMessageBox.warning(self, "数据源未选择", "请至少勾选一个公开比价数据源。")
            return

        adv = self._advantage_spin.value()
        reas = self._reasonable_spin.value()
        warn = self._warning_spin.value()
        low = self._low_alert_spin.value()
        if reas >= warn:
            QMessageBox.warning(
                self,
                "阈值配置冲突",
                "「价格合理上限」必须小于「略偏高警戒上限」。",
            )
            return
        if low >= adv:
            QMessageBox.warning(
                self,
                "阈值配置冲突",
                "「异常偏低核验阈值」必须小于「价格优势上限」。",
            )
            return

        self._stop_test_worker()
        self.accept()

    def reject(self) -> None:
        self._stop_test_worker()
        super().reject()

    def closeEvent(self, event: QCloseEvent) -> None:  # noqa: N802
        self._stop_test_worker()
        super().closeEvent(event)

    def get_crawler_config(self) -> CrawlerConfig:
        return self._build_current_crawler_config()

    def get_analysis_config(self) -> AnalysisConfig:
        mode = self._benchmark_combo.currentData() or "median"
        return AnalysisConfig(
            reasonable_upper_pct=round(self._reasonable_spin.value() / 100.0, 4),
            warning_upper_pct=round(self._warning_spin.value() / 100.0, 4),
            low_price_alert_pct=round(self._low_alert_spin.value() / 100.0, 4),
            advantage_upper_pct=round(self._advantage_spin.value() / 100.0, 4),
            min_samples_required=self._min_samples_spin.value(),
            benchmark_mode=mode,
            enable_iqr_filter=self._iqr_check.isChecked(),
            min_relevance_score=round(self._min_relevance_spin.value(), 2),
        )


class AddManualSampleDialog(QDialog):
    """Dialog for manually adding an offline supplier quote or verified market reference price."""

    def __init__(
        self,
        sku_name: str = "",
        default_price: float = 0.0,
        parent: Optional[QWidget] = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("手动添加市场参考价 / 线下询价佐证")
        self.setMinimumWidth(480)

        root = QVBoxLayout(self)
        root.setContentsMargins(16, 16, 16, 16)
        root.setSpacing(12)

        intro = QLabel(
            "适用于补充线下供应商书面报价、历史中标价、政采商城或指定电商链接，提交后立即参与该 SKU 基准价与 KPI 重算。",
            self,
        )
        intro.setObjectName("MutedLabel")
        intro.setWordWrap(True)
        root.addWidget(intro)

        form = QFormLayout()
        form.setSpacing(10)

        self._platform_combo = QComboBox(self)
        self._platform_combo.setEditable(True)
        self._platform_combo.addItems(
            ["线下询价", "历史中标价", "京东自营", "天猫官方", "1688批发", "苏宁易购", "政府采购网", "其他渠道"]
        )
        form.addRow("来源平台：", self._platform_combo)

        self._title_edit = QLineEdit(sku_name, self)
        self._title_edit.setPlaceholderText("请输入商品标题或报价规格说明")
        form.addRow("商品标题：", self._title_edit)

        self._price_spin = QDoubleSpinBox(self)
        self._price_spin.setRange(0.01, 99_999_999.99)
        self._price_spin.setDecimals(2)
        self._price_spin.setPrefix("¥ ")
        self._price_spin.setValue(max(default_price, 1.0))
        form.addRow("参考单价：", self._price_spin)

        self._shop_edit = QLineEdit(self)
        self._shop_edit.setPlaceholderText("如：XX官方旗舰店 / XX供应商书面报价")
        form.addRow("店铺/报价方：", self._shop_edit)

        self._url_edit = QLineEdit(self)
        self._url_edit.setPlaceholderText("可选，如 https://... （线下报价可留空）")
        form.addRow("参考链接：", self._url_edit)

        self._note_edit = QLineEdit(self)
        self._note_edit.setPlaceholderText("可选，如：2026年Q3集采中标价 / 含13%专票")
        form.addRow("佐证备注：", self._note_edit)

        root.addLayout(form)

        btn_box = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            self,
        )
        ok_btn = btn_box.button(QDialogButtonBox.StandardButton.Ok)
        cancel_btn = btn_box.button(QDialogButtonBox.StandardButton.Cancel)
        if ok_btn is not None:
            ok_btn.setText("添加并重算")
            ok_btn.setObjectName("PrimaryButton")
        if cancel_btn is not None:
            cancel_btn.setText("取消")
        btn_box.accepted.connect(self._on_accept)
        btn_box.rejected.connect(self.reject)
        root.addWidget(btn_box)

    def _on_accept(self) -> None:
        if not self._title_edit.text().strip():
            QMessageBox.warning(self, "信息不完整", "请填写商品标题或报价说明。")
            return
        if self._price_spin.value() <= 0:
            QMessageBox.warning(self, "价格无效", "参考单价必须大于 0。")
            return
        self.accept()

    def build_sample(self) -> MarketSample:
        platform = self._platform_combo.currentText().strip() or "人工参考价"
        note_text = self._note_edit.text().strip()
        full_note = f"人工补充: {note_text}" if note_text else "人工补充参考价"
        return MarketSample(
            platform=platform,
            title=self._title_edit.text().strip(),
            price=round(self._price_spin.value(), 2),
            url=self._url_edit.text().strip(),
            shop_name=self._shop_edit.text().strip() or platform,
            relevance_score=1.0,
            is_outlier=False,
            excluded_by_user=False,
            note=full_note,
        )
