"""End-to-end verification tests for 采购SKU价格合理性比价系统.

Covers:
1. Full offline E2E pipeline:
   generate sample Excel -> inspect preview -> load SKUs -> multi-source crawler engine
   (parsed from realistic HTML/JSON fixtures across all 5 sources) -> reasonableness analysis
   -> manual audit actions (toggle exclusion, add offline supplier quote, edit explanation)
   -> reanalyze & summarize -> export Excel (.xlsx) & Word (.docx) -> deep structural inspection.
2. Packaging & asset generation verification (`build_exe.py`, `assets/app_icon.svg`, `get_resource_path`).
3. Headless PySide6 GUI smoke tests (`MainWindow`, dialogs, live recalculation) under offscreen mode.
4. Optional live-network E2E test (`@pytest.mark.live`, opt-in via `RUN_LIVE_E2E_TESTS=1`).
"""

from __future__ import annotations

import os
from pathlib import Path
from typing import Optional

import pytest
from docx import Document
from docx.oxml.ns import qn
from openpyxl import load_workbook

from src.core.analyzer import analyze_item, reanalyze_result, summarize_results
from src.core.excel_io import inspect_tabular_file, load_skus
from src.core.report_excel import export_excel_report
from src.core.report_word import export_word_report
from src.core.sample_data import create_sample_excel
from src.core.schemas import (
    AnalysisConfig,
    ComparisonResult,
    MarketSample,
    ReasonablenessLevel,
    ReportMetadata,
    SkuItem,
)
from src.crawler import (
    BaiduB2BSource,
    BingShoppingSource,
    CrawlerConfig,
    DangdangSource,
    PriceCrawlerEngine,
    SmzdmSource,
    SourceConfig,
    SuningSource,
)


# ---------------------------------------------------------------------------
# Offline Fixture-Backed Multi-Source Crawlers (exercise real HTML/JSON parsers)
# ---------------------------------------------------------------------------

class _FixtureSmzdmSource(SmzdmSource):
    """Uses the real SmzdmSource.parse_html() against realistic offline HTML."""

    def search(self, sku: SkuItem, query: Optional[str] = None, client=None) -> list[MarketSample]:
        base_price = max(10.0, round(sku.procurement_price * 1.08, 2))
        acc_price = round(max(5.0, sku.procurement_price * 0.12), 2)
        html = f"""
        <html><body>
        <ul id="feed-main-list">
          <li class="feed-row-wide">
            <h5 class="feed-block-title">
              <a href="https://www.smzdm.com/p/{sku.row_index}01/" title="{sku.brand} {sku.name} {sku.spec}">
                {sku.brand} {sku.name} {sku.spec}
              </a>
              <span class="z-highlight">¥{base_price:.2f}</span>
            </h5>
            <div class="feed-block-extras"><a href="#">京东</a></div>
          </li>
          <li class="feed-row-wide">
            <h5 class="feed-block-title">
              <a href="https://www.smzdm.com/p/{sku.row_index}02/" title="{sku.brand} {sku.spec} 保护套 配件">
                {sku.brand} {sku.spec} 保护套 配件
              </a>
              <span class="z-highlight">¥{acc_price:.2f}</span>
            </h5>
            <div class="feed-block-extras"><a href="#">淘宝</a></div>
          </li>
        </ul>
        </body></html>
        """
        return self.parse_html(html, sku=sku, query=query or "")


class _FixtureBaiduB2BSource(BaiduB2BSource):
    """Uses the real BaiduB2BSource.parse_html() embedded JSON layer."""

    def search(self, sku: SkuItem, query: Optional[str] = None, client=None) -> list[MarketSample]:
        # Simulate SKU-2026-007 priced higher than market (TOO_HIGH) and SKU-2026-004 slightly higher
        if sku.sku_code == "SKU-2026-007":
            price = 3350.00
        elif sku.sku_code == "SKU-2026-004":
            price = 398.00
        else:
            price = max(10.0, round(sku.procurement_price * 1.03, 2))

        safe_title = f"{sku.brand} {sku.name} {sku.spec}".replace('"', "")
        html = f"""
        <html><body><script>
        window.pageData = {{
            "disp_data": {{
                "productList": [
                    {{
                        "id": "b2b_{sku.row_index}",
                        "fullName": "{safe_title}",
                        "formatPrice": "¥{price:.2f}",
                        "providerName": "华东办公集采供应链有限公司",
                        "jumpUrl": "https://b2b.baidu.com/land?id=b2b_{sku.row_index}"
                    }}
                ]
            }}
        }};
        </script></body></html>
        """
        return self.parse_html(html, sku=sku, query=query or "")


class _FixtureDangdangSource(DangdangSource):
    """Uses the real DangdangSource.parse_html() against SSR HTML."""

    def search(self, sku: SkuItem, query: Optional[str] = None, client=None) -> list[MarketSample]:
        if sku.sku_code == "SKU-2026-007":
            price = 3420.00
        elif sku.sku_code == "SKU-2026-004":
            price = 402.00
        else:
            price = max(10.0, round(sku.procurement_price * 1.10, 2))

        html = f"""
        <html><body>
        <ul class="bigimg">
          <li class="line1" ddt-pit="1">
            <p class="name">
              <a href="//product.dangdang.com/9000{sku.row_index}.html" title="{sku.brand} {sku.name} {sku.spec}">
                {sku.brand} {sku.name}
              </a>
            </p>
            <p class="price"><span class="search_now_price">&yen;{price:.2f}</span></p>
            <p class="search_shangjia"><a name="itemlist-shop-name">官方旗舰店</a></p>
          </li>
        </ul>
        </body></html>
        """
        return self.parse_html(html, sku=sku, query=query or "")


class _FixtureSuningSource(SuningSource):
    """Uses the real SuningSource.parse_html() JSON-LD + card layers."""

    def search(self, sku: SkuItem, query: Optional[str] = None, client=None) -> list[MarketSample]:
        if sku.sku_code == "SKU-2026-007":
            price = 3399.00
        elif sku.sku_code == "SKU-2026-004":
            price = 395.00
        else:
            price = max(10.0, round(sku.procurement_price * 1.06, 2))

        html = f"""
        <html><body>
        <ul class="general">
          <li class="item-wrap">
            <div class="title-selling-point">
              <a href="//product.suning.com/0000000000/800{sku.row_index}.html">{sku.brand} {sku.name} {sku.spec}</a>
            </div>
            <div class="price-box"><span class="def-price">¥{price:.2f}</span></div>
            <div class="store-stock"><a href="#">苏宁自营旗舰店</a></div>
          </li>
        </ul>
        </body></html>
        """
        return self.parse_html(html, sku=sku, query=query or "")


class _FixtureBingSource(BingShoppingSource):
    """Uses the real BingShoppingSource.parse_html() snippet price extractor."""

    def search(self, sku: SkuItem, query: Optional[str] = None, client=None) -> list[MarketSample]:
        # Inject one extreme outlier for SKU-2026-004 to verify IQR filtering across pipeline
        if sku.sku_code == "SKU-2026-004":
            price = 49.00
        elif sku.sku_code == "SKU-2026-007":
            price = 3380.00
        else:
            price = max(10.0, round(sku.procurement_price * 1.05, 2))

        html = f"""
        <html><body>
        <ol id="b_results">
          <li class="b_algo">
            <h2><a href="https://item.jd.com/1000{sku.row_index}99.html">{sku.brand} {sku.name} {sku.spec}</a></h2>
            <div class="b_caption"><p>满99元减10元，京东官方现价¥{price:.2f}，正品保障。</p></div>
          </li>
        </ol>
        </body></html>
        """
        return self.parse_html(html, sku=sku, query=query or "")


# ---------------------------------------------------------------------------
# 1. Full Offline End-to-End Pipeline Test
# ---------------------------------------------------------------------------

def test_full_pipeline_offline_e2e(tmp_path: Path) -> None:
    """Verify full workflow: sample Excel -> read -> crawl -> analyze -> manual audit -> Excel & Word export."""
    # Step 1: Generate sample procurement Excel
    input_xlsx = tmp_path / "2026采购清单示例.xlsx"
    created_input = create_sample_excel(input_xlsx)
    assert created_input.exists()

    # Step 2: Inspect preview & load SKUs
    preview = inspect_tabular_file(created_input, preview_rows=5)
    assert preview.total_rows == 10
    assert len(preview.rows) == 5
    assert preview.detected_mapping["name"] == "商品名称"
    assert preview.detected_mapping["procurement_price"] == "采购单价(元)"

    skus = load_skus(created_input, column_mapping=preview.detected_mapping)
    assert len(skus) == 10

    # Step 3: Run multi-source crawler engine with fixture-backed real parsers
    crawler_cfg = CrawlerConfig(
        max_concurrency=3,
        request_delay_sec=0.0,
        min_relevance_score=0.25,
    )
    fixture_sources = [
        _FixtureSmzdmSource(SourceConfig(enabled=True)),
        _FixtureBaiduB2BSource(SourceConfig(enabled=True)),
        _FixtureDangdangSource(SourceConfig(enabled=True)),
        _FixtureSuningSource(SourceConfig(enabled=True)),
        _FixtureBingSource(SourceConfig(enabled=True)),
    ]
    engine = PriceCrawlerEngine(config=crawler_cfg, sources=fixture_sources)

    progress_log: list[tuple[int, int]] = []
    outcomes = engine.crawl_batch(
        skus,
        on_progress=lambda cur, tot, _sku, _samples, _msg: progress_log.append((cur, tot)),
    )
    assert len(outcomes) == 10
    assert len(progress_log) == 10
    assert all(o.crawl_status == "success" for o in outcomes)

    # Step 4: Analyze all SKUs
    analysis_cfg = AnalysisConfig(
        benchmark_mode="median",
        reasonable_upper_pct=0.05,
        warning_upper_pct=0.15,
        enable_iqr_filter=True,
    )
    results: list[ComparisonResult] = []
    for outcome in outcomes:
        res = analyze_item(outcome.sku, outcome.samples, config=analysis_cfg)
        res.crawl_status = outcome.crawl_status
        res.crawl_errors = list(outcome.crawl_errors)
        results.append(res)

    # Verify SKU-2026-007 (3980 vs ~3399) is flagged TOO_HIGH or SLIGHTLY_HIGH
    dell_res = next(r for r in results if r.sku.sku_code == "SKU-2026-007")
    assert dell_res.level in (ReasonablenessLevel.TOO_HIGH, ReasonablenessLevel.SLIGHTLY_HIGH)
    assert dell_res.deviation_pct is not None and dell_res.deviation_pct > 0.05

    # Verify SKU-2026-004 filtered the 49.00 extreme outlier via IQR or relevance
    hp_res = next(r for r in results if r.sku.sku_code == "SKU-2026-004")
    assert any(s.price == 49.0 and s.is_outlier for s in hp_res.samples)
    assert hp_res.benchmark_price is not None and hp_res.benchmark_price > 350.0

    # Step 5: Simulate buyer audit interactions:
    #   (a) toggle exclusion on first sample of SKU-2026-001
    #   (b) add a manual offline supplier quote
    #   (c) write custom justification note on SKU-2026-007
    first_res = results[0]
    orig_valid = first_res.valid_sample_count
    first_res.samples[0].excluded_by_user = True
    results[0] = reanalyze_result(first_res, config=analysis_cfg)
    assert results[0].valid_sample_count == orig_valid - 1

    results[0].samples.append(
        MarketSample(
            platform="线下询价",
            title=f"{results[0].sku.name} 供应商书面报价",
            price=152.0,
            url="",
            shop_name="华东纸业批发部",
            relevance_score=1.0,
            note="人工补充: 含13%增值税专票",
        )
    )
    results[0] = reanalyze_result(results[0], config=analysis_cfg)
    assert results[0].valid_sample_count == orig_valid

    dell_idx = next(i for i, r in enumerate(results) if r.sku.sku_code == "SKU-2026-007")
    custom_note = "该戴尔显示器含原厂5年次日上门换新维保及定制人体工学支架，已核实代理商底价。"
    results[dell_idx].user_explanation = custom_note
    results[dell_idx] = reanalyze_result(results[dell_idx], config=analysis_cfg)
    assert results[dell_idx].effective_explanation == custom_note

    summary = summarize_results(results, config=analysis_cfg)
    assert summary.total_skus == 10
    assert summary.evaluated_count == 10
    assert summary.total_procurement_amount > 0
    assert summary.total_benchmark_amount > 0
    assert "市场中位价" in summary.overall_conclusion

    # Step 6: Export Excel & Word reports
    metadata = ReportMetadata(
        project_name="2026年Q4办公与IT物资端到端验收测试",
        department="供应链采购管理部",
        preparer="测试经办人",
        reviewer="测试审核人",
        approver="测试审批人",
    )
    out_xlsx = tmp_path / "比价汇总报告.xlsx"
    out_docx = tmp_path / "采购价格合理性说明报告.docx"

    export_excel_report(results, out_xlsx, summary=summary, config=analysis_cfg, metadata=metadata)
    export_word_report(results, out_docx, summary=summary, config=analysis_cfg, metadata=metadata)

    # Step 7: Programmatically inspect exported Excel (.xlsx)
    assert out_xlsx.exists() and out_xlsx.stat().st_size > 5_000
    wb = load_workbook(out_xlsx)
    assert wb.sheetnames == ["价格合理性汇总", "SKU比价明细", "市场采集原始样本"]

    ws_sum = wb["价格合理性汇总"]
    assert "2026年Q4办公与IT物资端到端验收测试" in str(ws_sum["A1"].value)
    assert ws_sum["B9"].value == 10
    assert ws_sum["B26"].value == "=SUM(B20:B25)"
    assert len(ws_sum._charts) == 1

    ws_det = wb["SKU比价明细"]
    assert ws_det.freeze_panes == "D2"
    # Verify custom explanation persisted into Sheet 2
    dell_row = dell_idx + 2
    assert ws_det.cell(row=dell_row, column=21).value == custom_note
    # Verify clickable hyperlinks on Sheet 2
    link_cell = ws_det.cell(row=2, column=22)
    assert link_cell.hyperlink is not None
    assert link_cell.hyperlink.target.startswith(("http://", "https://"))
    # Verify SUM formulas in totals row
    total_row = len(results) + 2
    assert str(ws_det.cell(row=total_row, column=17).value).startswith("=SUM(")
    assert str(ws_det.cell(row=total_row, column=18).value).startswith("=SUM(")
    assert str(ws_det.cell(row=total_row, column=19).value).startswith("=SUM(")

    ws_raw = wb["市场采集原始样本"]
    assert ws_raw.max_row > 30
    has_manual_row = any(
        ws_raw.cell(row=r, column=5).value == "线下询价" for r in range(2, ws_raw.max_row + 1)
    )
    assert has_manual_row
    has_raw_link = any(
        ws_raw.cell(row=r, column=13).hyperlink is not None for r in range(2, ws_raw.max_row + 1)
    )
    assert has_raw_link
    wb.close()

    # Step 8: Programmatically inspect exported Word (.docx)
    assert out_docx.exists() and out_docx.stat().st_size > 10_000
    doc = Document(out_docx)
    all_para_text = "\n".join(p.text for p in doc.paragraphs)
    assert "采购价格合理性说明报告" in all_para_text
    assert "2026年Q4办公与IT物资端到端验收测试" in all_para_text
    assert "一、采购概况与总体合理性结论" in all_para_text
    assert "二、市场比价方法与数据来源说明" in all_para_text
    assert "三、各SKU市场价格比对明细表" in all_para_text
    assert "四、重点及差异项价格合理性专项说明" in all_para_text
    assert "五、结语与签批栏" in all_para_text
    assert custom_note in all_para_text

    assert len(doc.tables) >= 4
    # Detail table should have header + 10 SKU rows + 1 totals row = 12 rows
    detail_table = doc.tables[2]
    assert len(detail_table.rows) == 12
    assert "SKU-2026-001" in detail_table.cell(1, 1).text
    # Signature table check
    sign_table = doc.tables[-1]
    assert sign_table.cell(1, 0).text == "测试经办人"
    assert sign_table.cell(1, 1).text == "测试审核人"
    assert sign_table.cell(1, 2).text == "测试审批人"
    # Verify w:eastAsia font attribute for proper Chinese rendering
    r_fonts = doc.paragraphs[0].runs[0]._r.find(qn("w:rPr")).find(qn("w:rFonts"))
    assert r_fonts is not None
    assert r_fonts.get(qn("w:eastAsia")) == "微软雅黑"


# ---------------------------------------------------------------------------
# 2. Packaging & Icon Asset Verification
# ---------------------------------------------------------------------------

def test_packaging_files_and_icon_generator(tmp_path: Path) -> None:
    """Verify packaging configuration exists and build_exe icon generation works cleanly."""
    import build_exe

    root = Path(__file__).resolve().parents[1]
    assert (root / "requirements.txt").exists()
    assert (root / "pyproject.toml").exists()
    assert (root / "build.spec").exists()
    assert (root / "build_exe.py").exists()
    assert (root / "assets" / "app_icon.svg").exists()

    # Test pure-Python fallback ICO generator directly into tmp_path
    test_ico = tmp_path / "test_icon.ico"
    build_exe._generate_fallback_ico(test_ico)
    raw = test_ico.read_bytes()
    # Standard ICO header starts with 00 00 01 00 (reserved=0, type=1 icon)
    assert raw[:4] == b"\x00\x00\x01\x00"
    assert len(raw) > 100


# ---------------------------------------------------------------------------
# 3. Headless PySide6 GUI Smoke Test
# ---------------------------------------------------------------------------

@pytest.mark.gui
def test_gui_main_window_and_dialogs_offscreen(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """Verify MainWindow and all 3 modal dialogs instantiate and recalculate cleanly offscreen."""
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")

    from src.ui.app import create_application, get_resource_path
    from src.ui.dialogs import AddManualSampleDialog, ColumnMappingDialog, SettingsDialog
    from src.ui.main_window import MainWindow

    assert get_resource_path("assets/app_icon.svg").exists()

    app = create_application(["pytest"])
    window = MainWindow()
    try:
        # Load built-in demo data
        window.load_demo_data()
        assert len(window._results) == 10
        assert window._sku_table.rowCount() == 10
        assert window._summary.total_skus == 10
        assert window._btn_export_excel.isEnabled()
        assert window._btn_export_word.isEnabled()

        # Filter pills narrow table rows
        window._on_filter_changed("戴尔", "ALL")
        assert window._sku_table.rowCount() == 1
        window._on_filter_changed("", "ALL")
        assert window._sku_table.rowCount() == 10

        # Editing explanation updates user_explanation on selected SKU
        window._selected_result_idx = 0
        window._refresh_detail_drawer()
        window._explanation_edit.setPlainText("人工复核：纸张克重与品牌一致，价格合理。")
        assert window._results[0].user_explanation == "人工复核：纸张克重与品牌一致，价格合理。"

        # ColumnMappingDialog on sample Excel
        sample_xlsx = tmp_path / "gui_sample.xlsx"
        create_sample_excel(sample_xlsx)
        map_dlg = ColumnMappingDialog(sample_xlsx, parent=window)
        mapping = map_dlg.selected_mapping()
        assert mapping["name"] == "商品名称"
        assert mapping["procurement_price"] == "采购单价(元)"
        map_dlg.close()

        # SettingsDialog roundtrip
        set_dlg = SettingsDialog(window._crawler_config, window._analysis_config, parent=window)
        assert len(set_dlg.get_crawler_config().enabled_sources) >= 1
        assert set_dlg.get_analysis_config().benchmark_mode == "median"
        set_dlg.close()

        # AddManualSampleDialog sample construction
        manual_dlg = AddManualSampleDialog(sku_name="得力A4打印纸", default_price=142.0, parent=window)
        manual_sample = manual_dlg.build_sample()
        assert manual_sample.price == 142.0
        assert manual_sample.note.startswith("人工补充")
        manual_dlg.close()
    finally:
        window.close()
        app.processEvents()


# ---------------------------------------------------------------------------
# 4. Optional Live Network End-to-End Test (opt-in via RUN_LIVE_E2E_TESTS=1)
# ---------------------------------------------------------------------------

@pytest.mark.live
@pytest.mark.skipif(
    os.environ.get("RUN_LIVE_E2E_TESTS") != "1",
    reason="Set RUN_LIVE_E2E_TESTS=1 to run full live-network E2E crawl + report export test.",
)
def test_full_pipeline_live_e2e(tmp_path: Path) -> None:
    """Run live market price crawling on 3 common SKUs and export verified Excel & Word reports."""
    input_xlsx = tmp_path / "live_sample.xlsx"
    create_sample_excel(input_xlsx)
    skus = load_skus(input_xlsx)[:3]

    engine = PriceCrawlerEngine(
        config=CrawlerConfig(
            max_concurrency=2,
            request_delay_sec=0.6,
            timeout_sec=12.0,
            max_samples_per_source=4,
        )
    )
    outcomes = engine.crawl_batch(skus)
    assert len(outcomes) == 3

    cfg = AnalysisConfig()
    results: list[ComparisonResult] = []
    for outcome in outcomes:
        res = analyze_item(outcome.sku, outcome.samples, config=cfg)
        res.crawl_status = outcome.crawl_status
        res.crawl_errors = list(outcome.crawl_errors)
        results.append(res)

    out_xlsx = tmp_path / "live_report.xlsx"
    out_docx = tmp_path / "live_report.docx"
    export_excel_report(results, out_xlsx, config=cfg, project_name="实时联网比价冒烟测试")
    export_word_report(results, out_docx, config=cfg, project_name="实时联网比价冒烟测试")

    assert out_xlsx.exists() and out_xlsx.stat().st_size > 5_000
    assert out_docx.exists() and out_docx.stat().st_size > 10_000
