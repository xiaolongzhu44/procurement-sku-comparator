"""Main desktop window for 采购SKU价格合理性比价系统."""

from __future__ import annotations

import threading
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from pathlib import Path
from typing import Optional

from PySide6.QtCore import QPoint, Qt, QThread, QTimer, QUrl, Signal
from PySide6.QtGui import (
    QAction,
    QCloseEvent,
    QColor,
    QDesktopServices,
    QFont,
    QGuiApplication,
    QKeySequence,
)
from PySide6.QtWidgets import (
    QAbstractItemView,
    QCheckBox,
    QDialog,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMenu,
    QMessageBox,
    QPushButton,
    QSplitter,
    QTableWidget,
    QTableWidgetItem,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

from src.core.analyzer import analyze_item, reanalyze_result, summarize_results
from src.core.excel_io import inspect_tabular_file, load_skus
from src.core.report_excel import export_excel_report
from src.core.report_word import export_word_report
from src.core.sample_data import create_demo_comparison_results, create_sample_excel
from src.core.schemas import (
    AnalysisConfig,
    ComparisonResult,
    ReportMetadata,
    SkuItem,
    SummaryMetrics,
)
from src.crawler import (
    CrawlerConfig,
    CrawlSkuOutcome,
    PriceCrawlerEngine,
    list_available_sources,
)
from src.ui.dialogs import AddManualSampleDialog, ColumnMappingDialog, SettingsDialog
from src.ui.styles import (
    COLORS,
    format_currency,
    format_pct,
    format_quantity,
    get_level_style,
    normalize_level_key,
)
from src.ui.widgets import (
    CollapsibleLogPanel,
    ConclusionBanner,
    FilterPillBar,
    KpiCard,
    PricePositionWidget,
    StatusBadge,
)

_BENCHMARK_NAMES: dict[str, str] = {
    "median": "市场中位价",
    "mean": "市场均价",
    "min": "市场最低价",
}

_STATUS_LABELS: dict[str, str] = {
    "pending": "待比价",
    "crawling": "采价中...",
    "success": "已完成",
    "partial": "部分完成",
    "no_samples": "无样本",
    "failed": "采价失败",
    "cancelled": "已取消",
}


_ACTIVE_CRAWL_WORKERS: set["CrawlWorker"] = set()


def _cleanup_crawl_worker(worker: "CrawlWorker") -> None:
    """Release strong reference and schedule Qt cleanup after QThread finishes."""
    _ACTIVE_CRAWL_WORKERS.discard(worker)
    worker.deleteLater()


class CrawlWorker(QThread):
    """Background QThread running concurrent live market price crawling without blocking UI."""

    sku_started = Signal(int, str)  # (result_index, sku_display_label)
    sku_completed = Signal(int, object, int, int)  # (result_index, CrawlSkuOutcome, done_count, total)
    log_message = Signal(str, str)  # (message, level)
    finished_all = Signal(bool, int, int)  # (was_cancelled, completed_count, total_count)

    def __init__(
        self,
        targets: list[tuple[int, SkuItem]],
        crawler_config: CrawlerConfig,
        parent: Optional[QWidget] = None,
    ) -> None:
        super().__init__(parent)
        self._targets = list(targets)
        self._crawler_config = crawler_config
        self._cancel_event = threading.Event()
        self._engine = PriceCrawlerEngine(config=crawler_config)

    def request_stop(self) -> None:
        self._cancel_event.set()
        self._engine.cancel()

    def run(self) -> None:
        total = len(self._targets)
        if total == 0:
            self.finished_all.emit(False, 0, 0)
            return

        self._engine.reset_controls()
        completed = 0
        progress_lock = threading.Lock()
        max_workers = max(1, min(int(self._crawler_config.max_concurrency), total))

        def _on_log(msg: str) -> None:
            level = "WARN" if ("受限" in msg or "失败" in msg or "异常" in msg or "超时" in msg) else "INFO"
            self.log_message.emit(msg, level)

        def _crawl_one(res_idx: int, sku: SkuItem) -> tuple[int, CrawlSkuOutcome]:
            if self._cancel_event.is_set():
                return res_idx, CrawlSkuOutcome(
                    sku=sku,
                    samples=[],
                    crawl_status="cancelled",
                    crawl_errors=["任务已取消"],
                )
            self.sku_started.emit(res_idx, f"[{sku.sku_code}] {sku.name}")
            outcome = self._engine.crawl_sku(
                sku=sku,
                on_log=_on_log,
                cancel_event=self._cancel_event,
            )
            return res_idx, outcome

        self.log_message.emit(
            f"启动联网比价任务：共 {total} 项 SKU，并发线程 {max_workers}，数据源 {', '.join(self._crawler_config.enabled_sources)}",
            "INFO",
        )

        with ThreadPoolExecutor(max_workers=max_workers) as executor:
            future_map = {
                executor.submit(_crawl_one, res_idx, sku): (res_idx, sku)
                for res_idx, sku in self._targets
            }
            for future in as_completed(future_map):
                res_idx, sku = future_map[future]
                try:
                    _, outcome = future.result()
                except Exception as exc:
                    outcome = CrawlSkuOutcome(
                        sku=sku,
                        samples=[],
                        crawl_status="failed",
                        crawl_errors=[f"抓取线程异常: {exc}"],
                    )
                    self.log_message.emit(f"[{sku.sku_code}] 抓取异常: {exc}", "ERROR")

                with progress_lock:
                    completed += 1
                    cur = completed

                self.sku_completed.emit(res_idx, outcome, cur, total)

        self.finished_all.emit(self._cancel_event.is_set(), completed, total)


class MainWindow(QMainWindow):
    """Enterprise main desktop window for 采购SKU价格合理性比价系统."""

    SKU_COLUMNS: list[tuple[str, int]] = [
        ("序号", 48),
        ("SKU编码", 108),
        ("商品名称", 215),
        ("品牌 / 规格型号", 160),
        ("数量", 68),
        ("采购单价", 92),
        ("市场最低价", 92),
        ("市场中位价", 92),
        ("市场均价", 92),
        ("偏差率", 78),
        ("有效样本", 68),
        ("合理性结论", 112),
        ("操作", 68),
    ]

    def __init__(self, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("采购SKU价格合理性比价系统")
        self.setMinimumSize(1240, 760)
        self.resize(1460, 880)

        # Core state
        self._crawler_config = CrawlerConfig()
        self._analysis_config = AnalysisConfig()
        self._results: list[ComparisonResult] = []
        self._summary: SummaryMetrics = summarize_results([], self._analysis_config)
        self._selected_result_idx: Optional[int] = None
        self._search_text: str = ""
        self._filter_level: str = "ALL"
        self._last_dir: str = str(Path.home() / "Desktop")
        if not Path(self._last_dir).exists():
            self._last_dir = str(Path.home())

        self._crawl_worker: Optional[CrawlWorker] = None
        self._is_crawling: bool = False
        self._updating_explanation: bool = False

        self._init_menu_bar()
        self._init_ui()
        self._refresh_all_views()

    # ------------------------------------------------------------------
    # Menu Bar & UI Construction
    # ------------------------------------------------------------------
    def _init_menu_bar(self) -> None:
        menubar = self.menuBar()

        # File Menu
        file_menu = menubar.addMenu("文件(&F)")

        act_import = QAction("导入采购清单 Excel/CSV...", self)
        act_import.setShortcut(QKeySequence("Ctrl+O"))
        act_import.triggered.connect(self.import_file)
        file_menu.addAction(act_import)

        act_template = QAction("生成示例采购表模板...", self)
        act_template.triggered.connect(self.generate_sample_template)
        file_menu.addAction(act_template)

        act_demo = QAction("加载内置演示数据（含示例市场样本）", self)
        act_demo.triggered.connect(self.load_demo_data)
        file_menu.addAction(act_demo)

        file_menu.addSeparator()

        act_exp_excel = QAction("导出 Excel 比价报告...", self)
        act_exp_excel.setShortcut(QKeySequence("Ctrl+E"))
        act_exp_excel.triggered.connect(self.export_excel)
        file_menu.addAction(act_exp_excel)

        act_exp_word = QAction("导出 Word 合理性说明报告...", self)
        act_exp_word.setShortcut(QKeySequence("Ctrl+W"))
        act_exp_word.triggered.connect(self.export_word)
        file_menu.addAction(act_exp_word)

        file_menu.addSeparator()

        act_exit = QAction("退出", self)
        act_exit.setShortcut(QKeySequence("Ctrl+Q"))
        act_exit.triggered.connect(self.close)
        file_menu.addAction(act_exit)

        # Compare Menu
        cmp_menu = menubar.addMenu("比价(&C)")

        self._act_start_crawl = QAction("开始联网比价", self)
        self._act_start_crawl.setShortcut(QKeySequence("F5"))
        self._act_start_crawl.triggered.connect(self.toggle_crawling)
        cmp_menu.addAction(self._act_start_crawl)

        act_recrawl_one = QAction("重新爬取当前选中 SKU", self)
        act_recrawl_one.triggered.connect(self._recrawl_selected_sku)
        cmp_menu.addAction(act_recrawl_one)

        cmp_menu.addSeparator()

        act_settings = QAction("比价规则与数据源设置...", self)
        act_settings.triggered.connect(self.open_settings_dialog)
        cmp_menu.addAction(act_settings)

        # Help Menu
        help_menu = menubar.addMenu("帮助(&H)")
        act_guide = QAction("快速操作指南", self)
        act_guide.triggered.connect(self._show_quick_guide)
        help_menu.addAction(act_guide)

        act_about = QAction("关于系统", self)
        act_about.triggered.connect(self._show_about_dialog)
        help_menu.addAction(act_about)

    def _init_ui(self) -> None:
        central = QWidget(self)
        self.setCentralWidget(central)

        root = QVBoxLayout(central)
        root.setContentsMargins(14, 10, 14, 10)
        root.setSpacing(10)

        # 1. Top Project Info & Action Bar
        root.addWidget(self._build_top_bar())

        # 2. Executive KPI Dashboard Strip + Overall Conclusion Banner
        root.addLayout(self._build_kpi_strip())
        self._conclusion_banner = ConclusionBanner(self)
        root.addWidget(self._conclusion_banner)

        # 3. Main Horizontal QSplitter (Left: SKU Table, Right: Detail & Audit Drawer)
        splitter = QSplitter(Qt.Orientation.Horizontal, self)
        splitter.setChildrenCollapsible(False)
        splitter.addWidget(self._build_left_table_panel())
        splitter.addWidget(self._build_right_detail_panel())
        splitter.setStretchFactor(0, 62)
        splitter.setStretchFactor(1, 38)
        splitter.setSizes([860, 540])
        root.addWidget(splitter, 1)

        # 4. Bottom Collapsible Progress & Activity Log Bar
        self._log_panel = CollapsibleLogPanel(self)
        root.addWidget(self._log_panel)

    def _build_top_bar(self) -> QFrame:
        bar = QFrame(self)
        bar.setObjectName("TopBar")
        layout = QVBoxLayout(bar)
        layout.setContentsMargins(14, 10, 14, 10)
        layout.setSpacing(10)

        # Row 1: Title + Project Metadata Inputs
        row1 = QHBoxLayout()
        row1.setSpacing(12)

        title_col = QVBoxLayout()
        title_col.setSpacing(1)
        title_lbl = QLabel("采购SKU价格合理性比价系统", bar)
        title_lbl.setObjectName("AppTitle")
        sub_lbl = QLabel("公开市场多源比价 · 异常样本清洗 · 采购审批佐证与一键报告输出", bar)
        sub_lbl.setObjectName("AppSubtitle")
        title_col.addWidget(title_lbl)
        title_col.addWidget(sub_lbl)
        row1.addLayout(title_col)

        row1.addStretch(1)

        proj_lbl = QLabel("项目名称：", bar)
        proj_lbl.setStyleSheet(f"font-weight: 600; color: {COLORS['text_secondary']};")
        self._project_name_edit = QLineEdit("2026年办公及通用物资采购价格合理性比对", bar)
        self._project_name_edit.setMinimumWidth(290)
        self._project_name_edit.setMaximumWidth(400)
        self._project_name_edit.setPlaceholderText("用于导出 Excel 与 Word 报告标题")
        row1.addWidget(proj_lbl)
        row1.addWidget(self._project_name_edit)

        dept_lbl = QLabel("编制部门：", bar)
        dept_lbl.setStyleSheet(f"font-weight: 600; color: {COLORS['text_secondary']};")
        self._department_edit = QLineEdit("采购部", bar)
        self._department_edit.setFixedWidth(115)
        row1.addWidget(dept_lbl)
        row1.addWidget(self._department_edit)

        layout.addLayout(row1)

        # Divider line
        divider = QFrame(bar)
        divider.setFrameShape(QFrame.Shape.HLine)
        divider.setStyleSheet(f"background-color: {COLORS['border']}; max-height: 1px;")
        layout.addWidget(divider)

        # Row 2: Primary Action Toolbar
        row2 = QHBoxLayout()
        row2.setSpacing(8)

        self._btn_import = QPushButton("导入 Excel/CSV", bar)
        self._btn_import.setCursor(Qt.CursorShape.PointingHandCursor)
        self._btn_import.clicked.connect(self.import_file)
        row2.addWidget(self._btn_import)

        self._btn_template = QPushButton("生成示例模板", bar)
        self._btn_template.setCursor(Qt.CursorShape.PointingHandCursor)
        self._btn_template.clicked.connect(self.generate_sample_template)
        row2.addWidget(self._btn_template)

        self._btn_demo = QPushButton("加载演示数据", bar)
        self._btn_demo.setCursor(Qt.CursorShape.PointingHandCursor)
        self._btn_demo.setToolTip("载入内置10条采购SKU及模拟市场参考样本，快速预览比价与报告导出效果")
        self._btn_demo.clicked.connect(self.load_demo_data)
        row2.addWidget(self._btn_demo)

        self._btn_settings = QPushButton("比价规则与数据源设置", bar)
        self._btn_settings.setCursor(Qt.CursorShape.PointingHandCursor)
        self._btn_settings.clicked.connect(self.open_settings_dialog)
        row2.addWidget(self._btn_settings)

        row2.addStretch(1)

        self._btn_crawl = QPushButton("开始联网比价", bar)
        self._btn_crawl.setObjectName("PrimaryButton")
        self._btn_crawl.setMinimumWidth(132)
        self._btn_crawl.setCursor(Qt.CursorShape.PointingHandCursor)
        self._btn_crawl.clicked.connect(self.toggle_crawling)
        row2.addWidget(self._btn_crawl)

        self._btn_export_excel = QPushButton("导出 Excel 比价表", bar)
        self._btn_export_excel.setObjectName("SuccessButton")
        self._btn_export_excel.setCursor(Qt.CursorShape.PointingHandCursor)
        self._btn_export_excel.clicked.connect(self.export_excel)
        row2.addWidget(self._btn_export_excel)

        self._btn_export_word = QPushButton("导出 Word 合理性说明", bar)
        self._btn_export_word.setObjectName("SuccessButton")
        self._btn_export_word.setCursor(Qt.CursorShape.PointingHandCursor)
        self._btn_export_word.clicked.connect(self.export_word)
        row2.addWidget(self._btn_export_word)

        layout.addLayout(row2)
        return bar

    def _build_kpi_strip(self) -> QHBoxLayout:
        strip = QHBoxLayout()
        strip.setSpacing(10)

        self._kpi_total_skus = KpiCard("采购 SKU 总数", "0 项", "尚未导入采购清单", COLORS["primary"])
        self._kpi_reasonable_rate = KpiCard("价格合理率", "--", "优势 + 合理占比", COLORS["info"])
        self._kpi_proc_amount = KpiCard("采购总金额", "¥0.00", "全部采购明细合计", "#334155")
        self._kpi_bench_amount = KpiCard("市场基准总金额", "¥0.00", "基准口径：市场中位价", "#0284C7")
        self._kpi_savings = KpiCard("综合节资额 & 节资率", "--", "低于市场基准为节约", COLORS["success"])

        for card in (
            self._kpi_total_skus,
            self._kpi_reasonable_rate,
            self._kpi_proc_amount,
            self._kpi_bench_amount,
            self._kpi_savings,
        ):
            strip.addWidget(card, 1)

        return strip

    def _build_left_table_panel(self) -> QFrame:
        panel = QFrame(self)
        panel.setObjectName("WorkspacePanel")
        layout = QVBoxLayout(panel)
        layout.setContentsMargins(12, 12, 12, 12)
        layout.setSpacing(10)

        # Filter bar
        self._filter_bar = FilterPillBar(panel)
        self._filter_bar.filter_changed.connect(self._on_filter_changed)
        layout.addWidget(self._filter_bar)

        # Main SKU Comparison Table
        self._sku_table = QTableWidget(panel)
        self._sku_table.setColumnCount(len(self.SKU_COLUMNS))
        self._sku_table.setHorizontalHeaderLabels([col[0] for col in self.SKU_COLUMNS])
        self._sku_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self._sku_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self._sku_table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self._sku_table.setAlternatingRowColors(True)
        self._sku_table.setShowGrid(True)
        self._sku_table.verticalHeader().setVisible(False)
        self._sku_table.verticalHeader().setDefaultSectionSize(38)
        self._sku_table.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self._sku_table.customContextMenuRequested.connect(self._show_sku_context_menu)
        self._sku_table.itemSelectionChanged.connect(self._on_sku_selection_changed)
        self._sku_table.cellDoubleClicked.connect(self._on_sku_double_clicked)

        header = self._sku_table.horizontalHeader()
        header.setHighlightSections(False)
        header.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        header.setStretchLastSection(False)
        for col_idx, (_, width) in enumerate(self.SKU_COLUMNS):
            self._sku_table.setColumnWidth(col_idx, width)
        header.setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)

        layout.addWidget(self._sku_table, 1)
        return panel

    def _build_right_detail_panel(self) -> QFrame:
        panel = QFrame(self)
        panel.setObjectName("DetailPanel")
        layout = QVBoxLayout(panel)
        layout.setContentsMargins(14, 12, 14, 12)
        layout.setSpacing(10)

        # Selected SKU Header
        hdr_row = QHBoxLayout()
        hdr_row.setSpacing(8)
        self._detail_title = QLabel("未选择 SKU", panel)
        self._detail_title.setObjectName("SectionTitle")
        self._detail_title.setWordWrap(True)
        hdr_row.addWidget(self._detail_title, 1)

        self._detail_badge = StatusBadge("PENDING", panel)
        hdr_row.addWidget(self._detail_badge)
        layout.addLayout(hdr_row)

        self._detail_meta = QLabel("点击左侧采购明细行，即可审阅市场比价依据、剔除异常样本或编辑合理性说明。", panel)
        self._detail_meta.setObjectName("MutedLabel")
        self._detail_meta.setWordWrap(True)
        layout.addWidget(self._detail_meta)

        # Price position visual bar
        self._price_visual = PricePositionWidget(panel)
        layout.addWidget(self._price_visual)

        # Market Samples Audit Header + Buttons
        sample_hdr = QHBoxLayout()
        sample_hdr.setSpacing(6)
        self._samples_title = QLabel("市场参考样本核验（勾选计入基准计算）", panel)
        self._samples_title.setStyleSheet(
            f"font-size: 13px; font-weight: 600; color: {COLORS['text_primary']};"
        )
        sample_hdr.addWidget(self._samples_title, 1)

        self._btn_add_manual = QPushButton("+ 手动添加参考价", panel)
        self._btn_add_manual.setObjectName("LinkButton")
        self._btn_add_manual.setCursor(Qt.CursorShape.PointingHandCursor)
        self._btn_add_manual.setEnabled(False)
        self._btn_add_manual.clicked.connect(self._add_manual_sample_for_selected)
        sample_hdr.addWidget(self._btn_add_manual)

        self._btn_recrawl_detail = QPushButton("重新爬取", panel)
        self._btn_recrawl_detail.setObjectName("TableActionButton")
        self._btn_recrawl_detail.setCursor(Qt.CursorShape.PointingHandCursor)
        self._btn_recrawl_detail.setEnabled(False)
        self._btn_recrawl_detail.clicked.connect(self._recrawl_selected_sku)
        sample_hdr.addWidget(self._btn_recrawl_detail)

        layout.addLayout(sample_hdr)

        # Market Samples Table
        self._sample_table = QTableWidget(panel)
        self._sample_table.setColumnCount(6)
        self._sample_table.setHorizontalHeaderLabels(
            ["计入", "平台", "商品标题 / 店铺", "价格", "状态 / 相关性", "链接"]
        )
        self._sample_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self._sample_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self._sample_table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self._sample_table.setAlternatingRowColors(True)
        self._sample_table.verticalHeader().setVisible(False)
        self._sample_table.verticalHeader().setDefaultSectionSize(36)

        s_hdr = self._sample_table.horizontalHeader()
        s_hdr.setHighlightSections(False)
        self._sample_table.setColumnWidth(0, 44)
        self._sample_table.setColumnWidth(1, 74)
        self._sample_table.setColumnWidth(3, 82)
        self._sample_table.setColumnWidth(4, 118)
        self._sample_table.setColumnWidth(5, 58)
        s_hdr.setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)

        layout.addWidget(self._sample_table, 3)

        # Reasonableness Explanation Editor
        exp_hdr = QHBoxLayout()
        exp_lbl = QLabel("合理性说明（可人工编辑，直接写入 Excel / Word 报告）", panel)
        exp_lbl.setStyleSheet(
            f"font-size: 13px; font-weight: 600; color: {COLORS['text_primary']};"
        )
        exp_hdr.addWidget(exp_lbl, 1)

        self._btn_reset_exp = QPushButton("恢复自动生成", panel)
        self._btn_reset_exp.setObjectName("GhostButton")
        self._btn_reset_exp.setCursor(Qt.CursorShape.PointingHandCursor)
        self._btn_reset_exp.setEnabled(False)
        self._btn_reset_exp.clicked.connect(self._reset_selected_explanation)
        exp_hdr.addWidget(self._btn_reset_exp)
        layout.addLayout(exp_hdr)

        self._explanation_edit = QTextEdit(panel)
        self._explanation_edit.setPlaceholderText(
            "选择左侧 SKU 后在此查看系统生成的比价说明，或补充原厂授权、账期、含税运保、定制参数等专项说明..."
        )
        self._explanation_edit.setMinimumHeight(96)
        self._explanation_edit.setMaximumHeight(150)
        self._explanation_edit.setEnabled(False)
        self._explanation_edit.textChanged.connect(self._on_explanation_text_changed)
        layout.addWidget(self._explanation_edit, 1)

        return panel

    # ------------------------------------------------------------------
    # Data Loading & Template Generation
    # ------------------------------------------------------------------
    def import_file(self) -> None:
        if self._is_crawling:
            QMessageBox.information(self, "正在比价", "请先停止当前联网比价任务后再导入新文件。")
            return

        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "选择采购 SKU 清单文件",
            self._last_dir,
            "Excel / CSV 文件 (*.xlsx *.xlsm *.csv);;Excel 文件 (*.xlsx *.xlsm);;CSV 文件 (*.csv)",
        )
        if not file_path:
            return
        self._last_dir = str(Path(file_path).parent)

        try:
            preview = inspect_tabular_file(file_path, preview_rows=5)
        except Exception as exc:
            QMessageBox.critical(self, "读取文件失败", f"无法解析所选文件：\n{exc}")
            return

        dlg = ColumnMappingDialog(file_path=file_path, preview=preview, parent=self)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return

        try:
            skus = load_skus(
                file_path=file_path,
                column_mapping=dlg.selected_mapping(),
                sheet_name=dlg.selected_sheet(),
            )
        except Exception as exc:
            QMessageBox.critical(self, "导入采购清单失败", f"解析 SKU 数据出错：\n{exc}")
            return

        self._results = []
        for sku in skus:
            res = analyze_item(sku, [], config=self._analysis_config)
            res.crawl_status = "pending"
            self._results.append(res)

        # Auto-suggest project name from filename if user still has default
        stem = Path(file_path).stem
        if stem and self._project_name_edit.text().strip().startswith("2026年办公"):
            self._project_name_edit.setText(f"{stem} — 采购价格合理性比对")

        self._selected_result_idx = 0 if self._results else None
        self._filter_bar.reset_filters()
        self._refresh_all_views()
        self._log_panel.append_log(
            f"已成功导入 {len(self._results)} 条采购 SKU（来源：{Path(file_path).name}）",
            "INFO",
        )
        self._log_panel.set_idle(f"已导入 {len(self._results)} 项 SKU，点击「开始联网比价」获取公开市场参考价")

    def generate_sample_template(self) -> None:
        default_path = str(Path(self._last_dir) / "采购SKU清单示例模板.xlsx")
        out_path, _ = QFileDialog.getSaveFileName(
            self,
            "保存示例采购表模板",
            default_path,
            "Excel 工作簿 (*.xlsx)",
        )
        if not out_path:
            return
        if not out_path.lower().endswith(".xlsx"):
            out_path += ".xlsx"
        self._last_dir = str(Path(out_path).parent)

        try:
            saved = create_sample_excel(out_path)
        except Exception as exc:
            QMessageBox.critical(self, "生成模板失败", f"保存示例模板出错：\n{exc}")
            return

        self._log_panel.append_log(f"已生成示例采购表模板：{saved}", "INFO")
        reply = QMessageBox.question(
            self,
            "模板已生成",
            f"示例采购表模板已保存至：\n{saved}\n\n是否立即导入该示例清单到当前工作区？",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.Yes,
        )
        if reply == QMessageBox.StandardButton.Yes:
            try:
                skus = load_skus(saved)
                self._results = []
                for sku in skus:
                    res = analyze_item(sku, [], config=self._analysis_config)
                    res.crawl_status = "pending"
                    self._results.append(res)
                self._selected_result_idx = 0 if self._results else None
                self._filter_bar.reset_filters()
                self._refresh_all_views()
                self._log_panel.set_idle(f"已导入示例模板（{len(self._results)} 项 SKU）")
            except Exception as exc:
                QMessageBox.warning(self, "导入失败", str(exc))

    def load_demo_data(self) -> None:
        """Load realistic offline demo SKUs + pre-populated market samples for quick inspection."""
        if self._is_crawling:
            QMessageBox.information(self, "正在比价", "请先停止当前联网比价任务。")
            return

        self._results = create_demo_comparison_results(config=self._analysis_config)
        self._selected_result_idx = 0 if self._results else None
        self._filter_bar.reset_filters()
        self._refresh_all_views()
        self._log_panel.append_log(
            f"已加载内置演示数据：{len(self._results)} 项采购 SKU（含示例市场参考价与 IQR 离群样本演示）",
            "INFO",
        )
        self._log_panel.set_idle(f"演示数据已就绪（共 {len(self._results)} 项 SKU）— 可勾选样本实时重算或直接导出报告")

    # ------------------------------------------------------------------
    # Settings & Live Re-Analysis
    # ------------------------------------------------------------------
    def open_settings_dialog(self) -> None:
        dlg = SettingsDialog(
            crawler_config=self._crawler_config,
            analysis_config=self._analysis_config,
            parent=self,
        )
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return

        self._crawler_config = dlg.get_crawler_config()
        self._analysis_config = dlg.get_analysis_config()

        if self._results:
            self._results = [
                reanalyze_result(res, config=self._analysis_config)
                for res in self._results
            ]
            self._refresh_all_views()

        bm_name = _BENCHMARK_NAMES.get(self._analysis_config.benchmark_mode, "市场中位价")
        self._log_panel.append_log(
            f"已更新配置：数据源 {len(self._crawler_config.enabled_sources)} 个，"
            f"基准口径={bm_name}，合理上限=+{self._analysis_config.reasonable_upper_pct * 100:g}%，"
            f"IQR={'开启' if self._analysis_config.enable_iqr_filter else '关闭'}",
            "INFO",
        )

    # ------------------------------------------------------------------
    # Background Live Crawling & Single-SKU Recrawl
    # ------------------------------------------------------------------
    def toggle_crawling(self) -> None:
        if self._is_crawling:
            self.stop_crawling()
        else:
            self.start_batch_crawl()

    def start_batch_crawl(self) -> None:
        if not self._results:
            QMessageBox.information(
                self,
                "尚未导入 SKU",
                "请先点击「导入 Excel/CSV」或「生成示例模板」导入采购清单后再开始联网比价。",
            )
            return
        targets = [(idx, res.sku) for idx, res in enumerate(self._results)]
        self._start_crawl_targets(targets, is_single=False)

    def _recrawl_sku_at(self, result_idx: int) -> None:
        if self._is_crawling:
            QMessageBox.information(self, "正在比价", "当前已有联网比价任务正在运行，请等待完成或先停止。")
            return
        if not (0 <= result_idx < len(self._results)):
            return
        targets = [(result_idx, self._results[result_idx].sku)]
        self._start_crawl_targets(targets, is_single=True)

    def _recrawl_selected_sku(self) -> None:
        if self._selected_result_idx is not None:
            self._recrawl_sku_at(self._selected_result_idx)

    def _start_crawl_targets(self, targets: list[tuple[int, SkuItem]], is_single: bool) -> None:
        if not self._crawler_config.enabled_sources:
            QMessageBox.warning(self, "未启用数据源", "请在「比价规则与数据源设置」中至少勾选一个公开数据源。")
            return

        self._is_crawling = True
        for res_idx, _ in targets:
            self._results[res_idx].crawl_status = "crawling"

        self._set_crawling_ui_state(True)
        self._refresh_sku_table()
        self._log_panel.set_progress(
            0,
            len(targets),
            "正在联网比价...",
            f"准备采集 {len(targets)} 项 SKU" if not is_single else f"正在重新采集 {targets[0][1].sku_code}",
        )
        if not is_single:
            self._log_panel.set_expanded(True)

        self._detach_crawl_worker()
        worker = CrawlWorker(
            targets=targets,
            crawler_config=self._crawler_config,
            parent=None,
        )
        _ACTIVE_CRAWL_WORKERS.add(worker)
        worker.sku_started.connect(self._on_crawl_sku_started)
        worker.sku_completed.connect(self._on_crawl_sku_completed)
        worker.log_message.connect(self._on_crawl_log)
        worker.finished_all.connect(self._on_crawl_finished)
        worker.finished.connect(lambda w=worker: _cleanup_crawl_worker(w))
        self._crawl_worker = worker
        worker.start()

    def _detach_crawl_worker(self) -> Optional[CrawlWorker]:
        """Disconnect UI slots from the current CrawlWorker and detach it safely."""
        worker = self._crawl_worker
        self._crawl_worker = None
        if worker is None:
            return None
        for sig, slot in (
            (worker.sku_started, self._on_crawl_sku_started),
            (worker.sku_completed, self._on_crawl_sku_completed),
            (worker.log_message, self._on_crawl_log),
            (worker.finished_all, self._on_crawl_finished),
        ):
            try:
                sig.disconnect(slot)
            except (RuntimeError, TypeError):
                pass
        worker.setParent(None)
        return worker

    def stop_crawling(self) -> None:
        if self._crawl_worker is not None and self._crawl_worker.isRunning():
            self._crawl_worker.request_stop()
            self._btn_crawl.setEnabled(False)
            self._btn_crawl.setText("正在停止...")
            self._log_panel.append_log("已发送停止信号，等待当前进行中的网络请求安全结束...", "WARN")

    def _set_crawling_ui_state(self, crawling: bool) -> None:
        self._btn_import.setEnabled(not crawling)
        self._btn_demo.setEnabled(not crawling)
        self._btn_settings.setEnabled(not crawling)
        self._btn_export_excel.setEnabled(not crawling and bool(self._results))
        self._btn_export_word.setEnabled(not crawling and bool(self._results))

        if crawling:
            self._btn_crawl.setEnabled(True)
            self._btn_crawl.setText("停止比价")
            self._btn_crawl.setObjectName("DangerButton")
            self._act_start_crawl.setText("停止比价")
        else:
            self._btn_crawl.setEnabled(True)
            self._btn_crawl.setText("开始联网比价")
            self._btn_crawl.setObjectName("PrimaryButton")
            self._act_start_crawl.setText("开始联网比价")

        # Re-polish QSS after changing dynamic objectName
        self._btn_crawl.style().unpolish(self._btn_crawl)
        self._btn_crawl.style().polish(self._btn_crawl)
        self._btn_crawl.update()

    def _on_crawl_sku_started(self, res_idx: int, label: str) -> None:
        if 0 <= res_idx < len(self._results):
            self._results[res_idx].crawl_status = "crawling"
        self._log_panel.set_current_sku(f"当前采价：{label}")

    def _on_crawl_sku_completed(
        self,
        res_idx: int,
        outcome: CrawlSkuOutcome,
        done_count: int,
        total_count: int,
    ) -> None:
        if not (0 <= res_idx < len(self._results)):
            return

        old_res = self._results[res_idx]
        # Preserve manually added offline supplier reference samples across recrawls
        manual_samples = [
            s for s in old_res.samples if s.note.startswith("人工补充")
        ]
        if outcome.crawl_status == "cancelled" and not outcome.samples:
            combined_samples = old_res.samples
        else:
            combined_samples = manual_samples + list(outcome.samples)

        updated = analyze_item(old_res.sku, combined_samples, config=self._analysis_config)
        updated.user_explanation = old_res.user_explanation
        updated.crawl_status = outcome.crawl_status
        updated.crawl_errors = list(outcome.crawl_errors)
        self._results[res_idx] = updated

        self._log_panel.set_progress(
            done_count,
            total_count,
            "正在联网比价...",
            f"已完成 [{updated.sku.sku_code}] {updated.sku.name} · 有效样本 {updated.valid_sample_count} 条 · {updated.level.value}",
        )

        # Live refresh KPI, table, and detail drawer if currently selected
        self._refresh_summary_and_filters()
        self._refresh_sku_table()
        if self._selected_result_idx == res_idx:
            self._refresh_detail_drawer()

    def _on_crawl_log(self, msg: str, level: str) -> None:
        self._log_panel.append_log(msg, level)

    def _on_crawl_finished(self, was_cancelled: bool, completed: int, total: int) -> None:
        self._is_crawling = False
        self._set_crawling_ui_state(False)
        self._refresh_all_views()

        if was_cancelled:
            msg = f"联网比价已手动停止（已完成 {completed}/{total} 项）"
            self._log_panel.append_log(msg, "WARN")
            self._log_panel.set_idle(msg)
        else:
            msg = (
                f"联网比价完成：共 {total} 项 SKU，有效比对 {self._summary.evaluated_count} 项，"
                f"价格合理率 {self._summary.reasonable_rate * 100:.1f}%"
            )
            self._log_panel.append_log(msg, "INFO")
            self._log_panel.set_idle(msg)

    # ------------------------------------------------------------------
    # Filtering, Selection & Live Sample Audit Recalculation
    # ------------------------------------------------------------------
    def _on_filter_changed(self, search_text: str, level_key: str) -> None:
        self._search_text = search_text.lower()
        self._filter_level = level_key
        self._refresh_sku_table()

    def _matches_filter(self, res: ComparisonResult) -> bool:
        if self._filter_level != "ALL":
            if normalize_level_key(res.level) != self._filter_level:
                return False
        if self._search_text:
            sku = res.sku
            haystack = " ".join(
                [sku.sku_code, sku.name, sku.brand, sku.spec, sku.supplier, sku.remark]
            ).lower()
            if self._search_text not in haystack:
                return False
        return True

    def _on_sku_selection_changed(self) -> None:
        selected_rows = self._sku_table.selectionModel().selectedRows()
        if not selected_rows:
            return
        row_idx = selected_rows[0].row()
        item = self._sku_table.item(row_idx, 0)
        if item is None:
            return
        res_idx = item.data(Qt.ItemDataRole.UserRole)
        if isinstance(res_idx, int) and 0 <= res_idx < len(self._results):
            self._selected_result_idx = res_idx
            self._refresh_detail_drawer()

    def _on_sku_double_clicked(self, row: int, _column: int) -> None:
        item = self._sku_table.item(row, 0)
        if item is None:
            return
        res_idx = item.data(Qt.ItemDataRole.UserRole)
        if isinstance(res_idx, int) and 0 <= res_idx < len(self._results):
            self._selected_result_idx = res_idx
            self._refresh_detail_drawer()

    def _show_sku_context_menu(self, pos: QPoint) -> None:
        row = self._sku_table.rowAt(pos.y())
        if row < 0:
            return
        item = self._sku_table.item(row, 0)
        if item is None:
            return
        res_idx = item.data(Qt.ItemDataRole.UserRole)
        if not isinstance(res_idx, int) or not (0 <= res_idx < len(self._results)):
            return

        self._sku_table.selectRow(row)
        self._selected_result_idx = res_idx
        res = self._results[res_idx]

        menu = QMenu(self)
        act_inspect = menu.addAction("查看右侧样本明细")
        act_recrawl = menu.addAction("重新爬取该 SKU")
        act_recrawl.setEnabled(not self._is_crawling)
        act_add_manual = menu.addAction("手动添加参考价 / 线下报价...")
        menu.addSeparator()
        act_copy = menu.addAction("复制商品名称")

        chosen = menu.exec(self._sku_table.viewport().mapToGlobal(pos))
        if chosen == act_inspect:
            self._refresh_detail_drawer()
        elif chosen == act_recrawl:
            self._recrawl_sku_at(res_idx)
        elif chosen == act_add_manual:
            self._selected_result_idx = res_idx
            self._add_manual_sample_for_selected()
        elif chosen == act_copy:
            clipboard = QGuiApplication.clipboard()
            if clipboard is not None:
                clipboard.setText(res.sku.name)

    def _on_sample_toggled(self, sample_idx: int, checked: bool) -> None:
        if self._selected_result_idx is None:
            return
        res = self._results[self._selected_result_idx]
        if not (0 <= sample_idx < len(res.samples)):
            return

        res.samples[sample_idx].excluded_by_user = not checked
        updated = reanalyze_result(res, config=self._analysis_config)
        self._results[self._selected_result_idx] = updated

        action_str = "纳入计算" if checked else "人工剔除"
        self._log_panel.append_log(
            f"[{updated.sku.sku_code}] 已将样本「{updated.samples[sample_idx].platform} ¥{updated.samples[sample_idx].price:,.2f}」设为{action_str}，实时重算完成（结论：{updated.level.value}）",
            "INFO",
        )
        # Defer table/widget rebuild to next event loop tick to avoid destroying the active checkbox mid-signal
        QTimer.singleShot(0, self._refresh_all_views)

    def _add_manual_sample_for_selected(self) -> None:
        if self._selected_result_idx is None:
            return
        res = self._results[self._selected_result_idx]
        dlg = AddManualSampleDialog(
            sku_name=res.sku.name,
            default_price=res.sku.procurement_price,
            parent=self,
        )
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return

        new_sample = dlg.build_sample()
        res.samples.append(new_sample)
        updated = reanalyze_result(res, config=self._analysis_config)
        if updated.crawl_status in ("pending", "no_samples"):
            updated.crawl_status = "partial"
        self._results[self._selected_result_idx] = updated

        self._log_panel.append_log(
            f"[{updated.sku.sku_code}] 已手动补充参考价：{new_sample.platform} ¥{new_sample.price:,.2f}（重算结论：{updated.level.value}）",
            "INFO",
        )
        self._refresh_all_views()

    def _on_explanation_text_changed(self) -> None:
        if self._updating_explanation or self._selected_result_idx is None:
            return
        if not (0 <= self._selected_result_idx < len(self._results)):
            return
        res = self._results[self._selected_result_idx]
        text = self._explanation_edit.toPlainText().strip()
        if text == res.auto_explanation.strip():
            res.user_explanation = ""
        else:
            res.user_explanation = text

    def _reset_selected_explanation(self) -> None:
        if self._selected_result_idx is None:
            return
        res = self._results[self._selected_result_idx]
        res.user_explanation = ""
        self._updating_explanation = True
        self._explanation_edit.setPlainText(res.auto_explanation)
        self._updating_explanation = False

    # ------------------------------------------------------------------
    # View Refresh Methods
    # ------------------------------------------------------------------
    def _refresh_all_views(self) -> None:
        self._refresh_summary_and_filters()
        self._refresh_sku_table()
        self._refresh_detail_drawer()

        has_data = bool(self._results)
        self._btn_export_excel.setEnabled(has_data and not self._is_crawling)
        self._btn_export_word.setEnabled(has_data and not self._is_crawling)

    def _refresh_summary_and_filters(self) -> None:
        self._summary = summarize_results(self._results, config=self._analysis_config)
        s = self._summary
        bm_name = _BENCHMARK_NAMES.get(self._analysis_config.benchmark_mode, "市场中位价")

        # Update 5 KPI cards
        self._kpi_total_skus.set_data(
            f"{s.total_skus} 项",
            f"有效比对 {s.evaluated_count} 项 · 样本不足 {s.insufficient_count} 项"
            if s.total_skus > 0
            else "请导入采购清单 Excel/CSV",
        )

        if s.total_skus > 0 and s.evaluated_count > 0:
            rate_color = (
                COLORS["success"]
                if s.reasonable_rate >= 0.80
                else (COLORS["warning"] if s.reasonable_rate >= 0.60 else COLORS["danger"])
            )
            self._kpi_reasonable_rate.set_data(
                format_pct(s.reasonable_rate, signed=False, decimals=1),
                f"优势 {s.advantage_count} 项 · 合理 {s.reasonable_count} 项 · 偏高 {s.slightly_high_count + s.too_high_count} 项",
                value_color=rate_color,
                accent_color=rate_color,
            )
        else:
            self._kpi_reasonable_rate.set_data("--", "待完成市场比对", value_color=COLORS["text_muted"])

        self._kpi_proc_amount.set_data(
            format_currency(s.total_procurement_amount),
            f"共 {s.total_skus} 条采购明细合计",
        )

        self._kpi_bench_amount.set_data(
            format_currency(s.total_benchmark_amount) if s.total_benchmark_amount > 0 else "--",
            f"基准口径：{bm_name}",
        )

        if s.total_benchmark_amount > 0:
            sav_color = COLORS["success"] if s.total_savings_amount >= 0 else COLORS["danger"]
            prefix = "节约 " if s.total_savings_amount >= 0 else "超支 "
            self._kpi_savings.set_data(
                f"{prefix}{format_currency(abs(s.total_savings_amount))}",
                f"综合节资率 {format_pct(s.savings_rate, signed=True, decimals=2)}",
                value_color=sav_color,
                accent_color=sav_color,
            )
        else:
            self._kpi_savings.set_data("--", "低于市场基准为节约", value_color=COLORS["text_muted"])

        # Update Conclusion Banner
        if s.total_skus == 0:
            self._conclusion_banner.set_status(
                "info",
                "待导入",
                "请导入采购清单 Excel/CSV（或点击「加载演示数据」），随后点击「开始联网比价」生成市场价格合理性分析结论。",
            )
        elif s.evaluated_count == 0:
            self._conclusion_banner.set_status("info", "待比价", s.overall_conclusion)
        elif s.too_high_count > 0:
            self._conclusion_banner.set_status("danger", "需专项说明", s.overall_conclusion)
        elif s.slightly_high_count > 0 or s.abnormally_low_count > 0 or s.insufficient_count > 0:
            self._conclusion_banner.set_status("warning", "基本合理·有差异项", s.overall_conclusion)
        else:
            self._conclusion_banner.set_status("success", "价格公允合理", s.overall_conclusion)

        # Update Filter Pill counts
        counts: dict[str, int] = {
            "ALL": s.total_skus,
            "ADVANTAGE": s.advantage_count,
            "REASONABLE": s.reasonable_count,
            "SLIGHTLY_HIGH": s.slightly_high_count,
            "TOO_HIGH": s.too_high_count,
            "ABNORMALLY_LOW": s.abnormally_low_count,
            "INSUFFICIENT_DATA": s.insufficient_count,
        }
        self._filter_bar.update_counts(counts)

    def _refresh_sku_table(self) -> None:
        visible_indices = [
            idx for idx, res in enumerate(self._results) if self._matches_filter(res)
        ]

        self._sku_table.blockSignals(True)
        self._sku_table.setRowCount(len(visible_indices))

        row_to_select: Optional[int] = None
        bold_font = QFont("Microsoft YaHei UI", 9, QFont.Weight.Bold)

        for visual_row, res_idx in enumerate(visible_indices):
            res = self._results[res_idx]
            sku = res.sku
            if res_idx == self._selected_result_idx:
                row_to_select = visual_row

            # Col 0: Seq + store real result index
            it_seq = QTableWidgetItem(str(res_idx + 1))
            it_seq.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            it_seq.setData(Qt.ItemDataRole.UserRole, res_idx)
            self._sku_table.setItem(visual_row, 0, it_seq)

            # Col 1: SKU Code
            it_code = QTableWidgetItem(sku.sku_code)
            it_code.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            self._sku_table.setItem(visual_row, 1, it_code)

            # Col 2: Name
            it_name = QTableWidgetItem(sku.name)
            it_name.setToolTip(f"{sku.name}\n供应商：{sku.supplier or '未填写'}\n备注：{sku.remark or '无'}")
            self._sku_table.setItem(visual_row, 2, it_name)

            # Col 3: Brand / Spec
            brand_spec = " / ".join(p for p in (sku.brand, sku.spec) if p) or "--"
            it_spec = QTableWidgetItem(brand_spec)
            it_spec.setToolTip(brand_spec)
            self._sku_table.setItem(visual_row, 3, it_spec)

            # Col 4: Quantity
            qty_txt = f"{format_quantity(sku.quantity)}{sku.unit}" if sku.unit else format_quantity(sku.quantity)
            it_qty = QTableWidgetItem(qty_txt)
            it_qty.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
            self._sku_table.setItem(visual_row, 4, it_qty)

            # Col 5: Procurement Price
            it_proc = QTableWidgetItem(format_currency(sku.procurement_price))
            it_proc.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
            it_proc.setFont(bold_font)
            self._sku_table.setItem(visual_row, 5, it_proc)

            # Col 6-8: Market min / median / mean
            for col_i, val in (
                (6, res.market_min),
                (7, res.market_median),
                (8, res.market_mean),
            ):
                it_val = QTableWidgetItem(format_currency(val))
                it_val.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
                if val is None:
                    it_val.setForeground(QColor(COLORS["text_muted"]))
                self._sku_table.setItem(visual_row, col_i, it_val)

            # Col 9: Deviation %
            it_dev = QTableWidgetItem(format_pct(res.deviation_pct))
            it_dev.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
            if res.deviation_pct is not None:
                lvl_style = get_level_style(res.level)
                it_dev.setForeground(QColor(lvl_style.fg))
                it_dev.setFont(bold_font)
            else:
                it_dev.setForeground(QColor(COLORS["text_muted"]))
            self._sku_table.setItem(visual_row, 9, it_dev)

            # Col 10: Valid Samples / Total Samples
            total_s = len(res.samples)
            sample_str = f"{res.valid_sample_count}/{total_s}" if total_s > 0 else "0"
            it_cnt = QTableWidgetItem(sample_str)
            it_cnt.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            if res.valid_sample_count < self._analysis_config.min_samples_required:
                it_cnt.setForeground(QColor(COLORS["text_muted"]))
            self._sku_table.setItem(visual_row, 10, it_cnt)

            # Col 11: Reasonableness Conclusion Badge
            badge_level = "PENDING" if res.crawl_status == "pending" and not res.samples else res.level
            badge_wrap = QWidget(self._sku_table)
            badge_wrap.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground)
            b_lay = QHBoxLayout(badge_wrap)
            b_lay.setContentsMargins(4, 2, 4, 2)
            b_lay.setAlignment(Qt.AlignmentFlag.AlignCenter)
            b_lay.addWidget(StatusBadge(badge_level, badge_wrap))
            self._sku_table.setCellWidget(visual_row, 11, badge_wrap)

            # Col 12: Status / Action button
            act_wrap = QWidget(self._sku_table)
            act_wrap.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground)
            a_lay = QHBoxLayout(act_wrap)
            a_lay.setContentsMargins(4, 2, 4, 2)
            a_lay.setAlignment(Qt.AlignmentFlag.AlignCenter)
            btn_retry = QPushButton(
                "采价中" if res.crawl_status == "crawling" else "重爬",
                act_wrap,
            )
            btn_retry.setObjectName("TableActionButton")
            btn_retry.setCursor(Qt.CursorShape.PointingHandCursor)
            btn_retry.setEnabled(not self._is_crawling)
            btn_retry.setToolTip(
                f"当前状态：{_STATUS_LABELS.get(res.crawl_status, res.crawl_status)} — 点击重新联网采价"
            )
            btn_retry.clicked.connect(
                lambda checked=False, idx=res_idx: QTimer.singleShot(
                    0, lambda i=idx: self._recrawl_sku_at(i)
                )
            )
            a_lay.addWidget(btn_retry)
            self._sku_table.setCellWidget(visual_row, 12, act_wrap)

        if row_to_select is not None:
            self._sku_table.selectRow(row_to_select)
        self._sku_table.blockSignals(False)

    def _refresh_detail_drawer(self) -> None:
        if self._selected_result_idx is None or not (
            0 <= self._selected_result_idx < len(self._results)
        ):
            self._detail_title.setText("未选择 SKU")
            self._detail_badge.set_level("PENDING")
            self._detail_meta.setText(
                "点击左侧采购明细行，即可审阅市场比价依据、剔除异常样本或编辑合理性说明。"
            )
            self._price_visual.clear_prices()
            self._sample_table.setRowCount(0)
            self._btn_add_manual.setEnabled(False)
            self._btn_recrawl_detail.setEnabled(False)
            self._btn_reset_exp.setEnabled(False)
            self._explanation_edit.setEnabled(False)
            self._updating_explanation = True
            self._explanation_edit.clear()
            self._updating_explanation = False
            return

        res = self._results[self._selected_result_idx]
        sku = res.sku

        self._detail_title.setText(f"[{sku.sku_code}] {sku.name}")
        badge_level = "PENDING" if res.crawl_status == "pending" and not res.samples else res.level
        self._detail_badge.set_level(badge_level)

        meta_parts = [
            f"品牌：{sku.brand or '未注明'}",
            f"规格：{sku.spec or '未注明'}",
            f"数量：{format_quantity(sku.quantity)}{sku.unit}",
            f"采购单价：{format_currency(sku.procurement_price)}",
            f"小计：{format_currency(res.total_procurement_amount)}",
        ]
        if sku.supplier:
            meta_parts.append(f"供应商：{sku.supplier}")
        if res.crawl_errors:
            meta_parts.append(f"采价提示：{'；'.join(res.crawl_errors[:2])}")
        self._detail_meta.setText("  |  ".join(meta_parts))

        bm_name = _BENCHMARK_NAMES.get(self._analysis_config.benchmark_mode, "市场中位价")
        self._price_visual.set_prices(
            procurement_price=sku.procurement_price,
            market_min=res.market_min,
            market_benchmark=res.benchmark_price,
            market_max=res.market_max,
            deviation_pct=res.deviation_pct,
            level=badge_level,
            benchmark_label=bm_name,
        )

        # Samples header & buttons
        self._samples_title.setText(
            f"市场参考样本核验（有效 {res.valid_sample_count} / 共 {len(res.samples)} 条）"
        )
        self._btn_add_manual.setEnabled(True)
        self._btn_recrawl_detail.setEnabled(not self._is_crawling)
        self._btn_reset_exp.setEnabled(True)
        self._explanation_edit.setEnabled(True)

        # Populate sample table
        self._sample_table.setRowCount(len(res.samples))
        for s_idx, sample in enumerate(res.samples):
            # Col 0: Include checkbox
            chk_wrap = QWidget(self._sample_table)
            chk_wrap.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground)
            c_lay = QHBoxLayout(chk_wrap)
            c_lay.setContentsMargins(0, 0, 0, 0)
            c_lay.setAlignment(Qt.AlignmentFlag.AlignCenter)
            chk = QCheckBox(chk_wrap)
            chk.setChecked(not sample.excluded_by_user)
            chk.setToolTip("取消勾选可立即将该样本从市场基准价计算中剔除")
            chk.toggled.connect(lambda checked, idx=s_idx: self._on_sample_toggled(idx, checked))
            c_lay.addWidget(chk)
            self._sample_table.setCellWidget(s_idx, 0, chk_wrap)

            # Col 1: Platform
            it_plat = QTableWidgetItem(sample.platform or "未知")
            it_plat.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            self._sample_table.setItem(s_idx, 1, it_plat)

            # Col 2: Title + Shop
            title_display = sample.title
            if sample.shop_name and sample.shop_name != sample.platform:
                title_display = f"{sample.title} ({sample.shop_name})"
            it_title = QTableWidgetItem(title_display)
            it_title.setToolTip(
                f"商品标题：{sample.title}\n店铺：{sample.shop_name or '未注明'}\n"
                f"采集时间：{sample.fetched_at}\n备注：{sample.note or '无'}\n链接：{sample.url or '无'}"
            )
            if not sample.is_valid:
                it_title.setForeground(QColor(COLORS["text_muted"]))
            self._sample_table.setItem(s_idx, 2, it_title)

            # Col 3: Price
            it_price = QTableWidgetItem(format_currency(sample.price))
            it_price.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
            if sample.is_valid:
                it_price.setFont(QFont("Microsoft YaHei UI", 9, QFont.Weight.Bold))
            else:
                it_price.setForeground(QColor(COLORS["text_muted"]))
            self._sample_table.setItem(s_idx, 3, it_price)

            # Col 4: Status / Relevance
            if sample.excluded_by_user:
                status_text = "人工剔除"
                status_color = COLORS["text_muted"]
            elif sample.is_outlier:
                short_note = sample.note.replace("[系统剔除]", "").strip() or "异常离群"
                status_text = f"剔除·{short_note[:10]}"
                status_color = COLORS["danger"]
            else:
                tag = "人工" if sample.note.startswith("人工补充") else "有效"
                status_text = f"{tag} ({sample.relevance_score:.2f})"
                status_color = COLORS["success"]
            it_status = QTableWidgetItem(status_text)
            it_status.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            it_status.setForeground(QColor(status_color))
            it_status.setToolTip(sample.note or status_text)
            self._sample_table.setItem(s_idx, 4, it_status)

            # Col 5: Open URL button
            url_str = (sample.url or "").strip()
            has_http = url_str.lower().startswith(("http://", "https://"))
            btn_wrap = QWidget(self._sample_table)
            btn_wrap.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground)
            u_lay = QHBoxLayout(btn_wrap)
            u_lay.setContentsMargins(3, 2, 3, 2)
            u_lay.setAlignment(Qt.AlignmentFlag.AlignCenter)
            open_btn = QPushButton("打开" if has_http else "无链", btn_wrap)
            open_btn.setObjectName("LinkButton" if has_http else "GhostButton")
            open_btn.setEnabled(has_http)
            if has_http:
                open_btn.setCursor(Qt.CursorShape.PointingHandCursor)
                open_btn.setToolTip(f"在默认浏览器中打开：\n{url_str}")
                open_btn.clicked.connect(lambda checked=False, u=url_str: self._open_external_url(u))
            u_lay.addWidget(open_btn)
            self._sample_table.setCellWidget(s_idx, 5, btn_wrap)

        # Populate explanation box without triggering user_explanation overwrite
        self._updating_explanation = True
        self._explanation_edit.setPlainText(res.effective_explanation)
        self._updating_explanation = False

    def _open_external_url(self, url: str) -> None:
        QDesktopServices.openUrl(QUrl(url))

    # ------------------------------------------------------------------
    # Report Export (Excel & Word)
    # ------------------------------------------------------------------
    def _build_report_metadata(self) -> ReportMetadata:
        project_name = self._project_name_edit.text().strip() or "采购项目SKU价格合理性比价分析"
        department = self._department_edit.text().strip() or "采购部"
        source_map = {info.source_id: info.display_name for info in list_available_sources()}
        enabled_names = [source_map.get(sid, sid) for sid in self._crawler_config.enabled_sources]
        source_desc = (
            f"公开市场比价平台（{'、'.join(enabled_names)}）及采购人工核验"
            if enabled_names
            else "公开市场价格采集及人工询价核验"
        )
        return ReportMetadata(
            project_name=project_name,
            department=department,
            data_source_desc=source_desc,
        )

    def _safe_filename(self, prefix: str, ext: str) -> str:
        raw_proj = self._project_name_edit.text().strip() or "采购比价报告"
        cleaned = "".join(ch if ch not in r'\/:*?"<>|' else "_" for ch in raw_proj)[:40].strip("_")
        date_tag = datetime.now().strftime("%Y%m%d")
        return f"{cleaned}_{prefix}_{date_tag}.{ext}"

    def export_excel(self) -> None:
        if not self._results:
            QMessageBox.information(self, "无数据可导出", "请先导入采购清单数据。")
            return

        default_path = str(Path(self._last_dir) / self._safe_filename("比价分析表", "xlsx"))
        out_path, _ = QFileDialog.getSaveFileName(
            self,
            "导出 Excel 价格合理性比价报告",
            default_path,
            "Excel 工作簿 (*.xlsx)",
        )
        if not out_path:
            return
        if not out_path.lower().endswith(".xlsx"):
            out_path += ".xlsx"
        self._last_dir = str(Path(out_path).parent)

        try:
            meta = self._build_report_metadata()
            saved = export_excel_report(
                results=self._results,
                output_path=out_path,
                summary=self._summary,
                config=self._analysis_config,
                metadata=meta,
            )
        except Exception as exc:
            QMessageBox.critical(self, "导出 Excel 失败", f"保存 Excel 报告时发生错误：\n{exc}")
            return

        self._log_panel.append_log(f"已导出 Excel 比价报告：{saved}", "INFO")
        self._ask_open_exported_file("Excel 比价分析报告导出成功", saved)

    def export_word(self) -> None:
        if not self._results:
            QMessageBox.information(self, "无数据可导出", "请先导入采购清单数据。")
            return

        default_path = str(Path(self._last_dir) / self._safe_filename("价格合理性说明报告", "docx"))
        out_path, _ = QFileDialog.getSaveFileName(
            self,
            "导出 Word 价格合理性说明报告",
            default_path,
            "Word 文档 (*.docx)",
        )
        if not out_path:
            return
        if not out_path.lower().endswith(".docx"):
            out_path += ".docx"
        self._last_dir = str(Path(out_path).parent)

        try:
            meta = self._build_report_metadata()
            saved = export_word_report(
                results=self._results,
                output_path=out_path,
                summary=self._summary,
                config=self._analysis_config,
                metadata=meta,
            )
        except Exception as exc:
            QMessageBox.critical(self, "导出 Word 失败", f"保存 Word 报告时发生错误：\n{exc}")
            return

        self._log_panel.append_log(f"已导出 Word 合理性说明报告：{saved}", "INFO")
        self._ask_open_exported_file("Word 合理性说明报告导出成功", saved)

    def _ask_open_exported_file(self, title: str, file_path: Path) -> None:
        reply = QMessageBox.question(
            self,
            title,
            f"报告已成功保存至：\n{file_path}\n\n是否立即打开查看？",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.Yes,
        )
        if reply == QMessageBox.StandardButton.Yes:
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(file_path)))

    # ------------------------------------------------------------------
    # Help & Window Lifecycle
    # ------------------------------------------------------------------
    def _show_quick_guide(self) -> None:
        QMessageBox.information(
            self,
            "快速操作指南",
            "1. 导入清单：点击「导入 Excel/CSV」选择采购明细表，在弹窗中确认列映射（或点击「生成示例模板」）。\n"
            "2. 配置规则：点击「比价规则与数据源设置」可选择公开数据源、测试连通性并调整合理性容差阈值（默认中位价+5%合理、+15%偏高）。\n"
            "3. 联网比价：点击「开始联网比价」后台并发抓取公开市场参考价，实时计算偏差率与节资指标。\n"
            "4. 人工核验：点击左侧任一 SKU，在右侧勾选/剔除异常样本、点击「手动添加参考价」补充线下报价单，并直接编辑「合理性说明」。\n"
            "5. 一键出表：点击「导出 Excel 比价表」与「导出 Word 合理性说明」生成可直接用于审批留档的正式文档。",
        )

    def _show_about_dialog(self) -> None:
        QMessageBox.about(
            self,
            "关于采购SKU价格合理性比价系统",
            "<h3>采购SKU价格合理性比价系统</h3>"
            "<p>面向企业采购审批与审计合规的 Windows 桌面工具。</p>"
            "<p>支持 Excel/CSV 智能导入、多公开渠道实时比价、IQR 离群值自动清洗、"
            "人工核验实时重算，以及一键生成审计级 Excel 比价明细表与 Word 合理性说明报告。</p>",
        )

    def closeEvent(self, event: QCloseEvent) -> None:  # noqa: N802
        if self._crawl_worker is not None and self._crawl_worker.isRunning():
            reply = QMessageBox.question(
                self,
                "确认退出",
                "当前仍有联网比价任务正在后台运行，是否停止任务并退出程序？",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No,
            )
            if reply != QMessageBox.StandardButton.Yes:
                event.ignore()
                return
            worker = self._detach_crawl_worker()
            if worker is not None:
                worker.request_stop()
                worker.wait(5000)
        else:
            self._detach_crawl_worker()
        event.accept()
