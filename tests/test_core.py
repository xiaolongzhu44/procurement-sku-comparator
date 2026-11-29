"""Comprehensive unit tests for src.core modules (schemas, excel_io, sample_data, analyzer, reports)."""

from __future__ import annotations

import csv
from pathlib import Path

import pytest
from docx import Document
from docx.oxml.ns import qn
from openpyxl import Workbook, load_workbook

from src.core.analyzer import analyze_item, reanalyze_result, summarize_results
from src.core.excel_io import (
    detect_column_mapping,
    inspect_tabular_file,
    load_skus,
    parse_number,
)
from src.core.report_excel import export_excel_report
from src.core.report_word import export_word_report
from src.core.sample_data import (
    create_demo_comparison_results,
    create_sample_excel,
    get_sample_skus,
)
from src.core.schemas import (
    AnalysisConfig,
    ComparisonResult,
    MarketSample,
    ReasonablenessLevel,
    ReportMetadata,
    SkuItem,
)


# ---------------------------------------------------------------------------
# 1. Schemas & Sample Data Tests
# ---------------------------------------------------------------------------
def test_sku_item_helpers():
    sku = SkuItem(
        row_index=2,
        sku_code="SKU-001",
        name="罗技M330无线鼠标",
        brand="罗技",
        spec="M330 黑色",
        unit="个",
        quantity=10,
        procurement_price=85.5,
    )
    assert sku.model == "M330 黑色"
    assert sku.total_amount == 855.0
    # Brand already inside name should not be duplicated
    kw = sku.search_keywords()
    assert kw.count("罗技") == 1
    assert "M330 黑色" in kw


def test_sample_excel_roundtrip(tmp_path: Path):
    xlsx_path = tmp_path / "sample_procurement.xlsx"
    created = create_sample_excel(xlsx_path)
    assert created.exists()

    preview = inspect_tabular_file(created, preview_rows=5)
    assert len(preview.rows) == 5
    assert preview.total_rows == 10
    assert preview.detected_mapping["sku_code"] == "SKU编码"
    assert preview.detected_mapping["name"] == "商品名称"
    assert preview.detected_mapping["procurement_price"] == "采购单价(元)"

    skus = load_skus(created)
    assert len(skus) == 10
    assert skus[0].sku_code == "SKU-2026-001"
    assert skus[0].procurement_price == 142.0
    assert skus[0].quantity == 30.0
    assert skus[0].row_index == 2


# ---------------------------------------------------------------------------
# 2. Excel / CSV I/O & Column Detection Tests
# ---------------------------------------------------------------------------
def test_detect_column_mapping_chinese_and_english():
    cn_headers = ["序号", "物料编码", "采购品名", "厂商", "型号", "计量单位", "数量", "含税单价(元)", "总金额", "报价单位", "说明"]
    m = detect_column_mapping(cn_headers)
    assert m["sku_code"] == "物料编码"  # must not pick 序号
    assert m["name"] == "采购品名"
    assert m["brand"] == "厂商"
    assert m["spec"] == "型号"
    assert m["unit"] == "计量单位"
    assert m["quantity"] == "数量"
    assert m["procurement_price"] == "含税单价(元)"  # must not pick 总金额
    assert m["supplier"] == "报价单位"
    assert m["remark"] == "说明"

    en_headers = ["SKU Code", "Product Name", "Brand", "Spec", "Unit", "Qty", "Unit Price", "Total Amount", "Supplier"]
    m_en = detect_column_mapping(en_headers)
    assert m_en["sku_code"] == "SKU Code"
    assert m_en["name"] == "Product Name"
    assert m_en["procurement_price"] == "Unit Price"


def test_csv_gbk_and_utf8_sig_with_currency_parsing(tmp_path: Path):
    utf8_rows = [
        ["商品名称", "采购数量", "采购单价", "品牌", "规格型号"],
        ["得力A4打印纸", "10", "¥145.50元", "得力", "70g 8包"],
        ["罗技无线鼠标", "5", "￥89,000.00", "罗技", "M330"],
        ["合计", "15", "90455.00", "", ""],
    ]
    gbk_rows = [
        ["商品名称", "采购数量", "采购单价", "品牌", "规格型号"],
        ["得力A4打印纸", "10", "￥145.50元", "得力", "70g 8包"],
        ["罗技无线鼠标", "5", "89,000.00元", "罗技", "M330"],
        ["合计", "15", "90455.00", "", ""],
    ]

    for enc, fname, rows in (
        ("utf-8-sig", "utf8.csv", utf8_rows),
        ("gbk", "gbk.csv", gbk_rows),
    ):
        csv_path = tmp_path / fname
        with csv_path.open("w", encoding=enc, newline="") as f:
            writer = csv.writer(f)
            writer.writerows(rows)

        skus = load_skus(csv_path)
        # Summary row "合计" must be skipped
        assert len(skus) == 2
        assert skus[0].sku_code == "SKU-001"  # auto-generated when missing
        assert skus[0].procurement_price == 145.5
        assert skus[1].procurement_price == 89000.0


def test_excel_with_title_banner_and_explicit_mapping(tmp_path: Path):
    wb = Workbook()
    ws = wb.active
    ws.append(["2026年度行政物资采购明细表"])  # title banner in row 1
    ws.append(["自定编号", "物资条目", "报价数值", "采购件数"])  # actual headers in row 2
    ws.append(["A01", "公牛插线板", "45.5", "20"])
    ws.append(["A02", "晨光中性笔", "26.0", "50"])
    path = tmp_path / "custom_headers.xlsx"
    wb.save(path)

    custom_map = {
        "sku_code": "自定编号",
        "name": "物资条目",
        "procurement_price": "报价数值",
        "quantity": "采购件数",
    }
    skus = load_skus(path, column_mapping=custom_map)
    assert len(skus) == 2
    assert skus[0].sku_code == "A01"
    assert skus[0].row_index == 3
    assert skus[1].procurement_price == 26.0


def test_parse_number_edge_cases():
    assert parse_number("¥1,234.56") == 1234.56
    assert parse_number("99.5元/台") == 99.5
    assert parse_number("-", default=None) is None
    assert parse_number(float("nan"), default=0.0) == 0.0
    assert parse_number(True, default=None) is None


# ---------------------------------------------------------------------------
# 3. Analyzer, IQR Outlier Removal & Summary Tests
# ---------------------------------------------------------------------------
def _make_sku(price: float, qty: float = 10.0) -> SkuItem:
    return SkuItem(
        row_index=2,
        sku_code="TEST-001",
        name="惠普CF283A原装硒鼓",
        brand="惠普",
        spec="CF283A",
        unit="支",
        quantity=qty,
        procurement_price=price,
    )


def test_iqr_outlier_and_relevance_filtering():
    sku = _make_sku(price=400.0, qty=10)
    samples = [
        MarketSample(platform="京东", title="惠普CF283A原装硒鼓", price=399.0, relevance_score=0.95),
        MarketSample(platform="天猫", title="惠普83A原装碳粉盒", price=405.0, relevance_score=0.92),
        MarketSample(platform="苏宁", title="HP CF283A 原装硒鼓", price=389.0, relevance_score=0.90),
        MarketSample(platform="1688", title="惠普83A非原装低价兼容鼓", price=45.0, relevance_score=0.80),
        MarketSample(platform="某平台", title="打印机防尘罩配件", price=12.0, relevance_score=0.10),
    ]
    res = analyze_item(sku, samples)
    assert res.valid_sample_count == 3
    assert samples[3].is_outlier is True  # IQR outlier
    assert samples[4].is_outlier is True  # low relevance
    assert res.market_median == 399.0
    assert res.benchmark_price == 399.0
    assert res.level == ReasonablenessLevel.REASONABLE
    assert "自动剔除异常/低相关样本2条" in res.auto_explanation


def test_all_reasonableness_levels():
    base_samples = [
        MarketSample(platform="京东", title="商品A", price=100.0),
        MarketSample(platform="天猫", title="商品A", price=100.0),
        MarketSample(platform="苏宁", title="商品A", price=100.0),
    ]

    # ADVANTAGE (-10%)
    r_adv = analyze_item(_make_sku(90.0), [MarketSample(**s.__dict__) for s in base_samples])
    assert r_adv.level == ReasonablenessLevel.ADVANTAGE
    assert r_adv.savings_amount == 100.0

    # REASONABLE (+3%)
    r_ok = analyze_item(_make_sku(103.0), [MarketSample(**s.__dict__) for s in base_samples])
    assert r_ok.level == ReasonablenessLevel.REASONABLE

    # SLIGHTLY_HIGH (+10%)
    r_sh = analyze_item(_make_sku(110.0), [MarketSample(**s.__dict__) for s in base_samples])
    assert r_sh.level == ReasonablenessLevel.SLIGHTLY_HIGH

    # TOO_HIGH (+25%)
    r_th = analyze_item(_make_sku(125.0), [MarketSample(**s.__dict__) for s in base_samples])
    assert r_th.level == ReasonablenessLevel.TOO_HIGH

    # ABNORMALLY_LOW (-50%)
    r_low = analyze_item(_make_sku(50.0), [MarketSample(**s.__dict__) for s in base_samples])
    assert r_low.level == ReasonablenessLevel.ABNORMALLY_LOW

    # INSUFFICIENT_DATA (only 1 sample, requires 2)
    r_ins = analyze_item(_make_sku(100.0), [MarketSample(platform="京东", title="商品A", price=100.0)])
    assert r_ins.level == ReasonablenessLevel.INSUFFICIENT_DATA
    assert r_ins.valid_sample_count == 1
    assert r_ins.benchmark_price is None


def test_user_exclusion_and_reanalyze_preserves_notes():
    sku = _make_sku(price=100.0, qty=5)
    samples = [
        MarketSample(platform="京东", title="A", price=100.0),
        MarketSample(platform="天猫", title="A", price=102.0),
        MarketSample(platform="苏宁", title="A", price=140.0),
    ]
    res = analyze_item(sku, samples)
    res.user_explanation = "供应商含三年上门维保"
    res.crawl_status = "success"

    # User excludes the 140 sample
    samples[2].excluded_by_user = True
    updated = reanalyze_result(res)
    assert updated.valid_sample_count == 2
    assert updated.market_max == 102.0
    assert updated.user_explanation == "供应商含三年上门维保"
    assert updated.effective_explanation == "供应商含三年上门维保"
    assert updated.crawl_status == "success"


def test_benchmark_modes():
    sku = _make_sku(price=105.0, qty=2)
    samples = [
        MarketSample(platform="A", title="X", price=100.0),
        MarketSample(platform="B", title="X", price=110.0),
        MarketSample(platform="C", title="X", price=150.0),
    ]
    r_med = analyze_item(sku, [MarketSample(**s.__dict__) for s in samples], AnalysisConfig(benchmark_mode="median"))
    r_mean = analyze_item(sku, [MarketSample(**s.__dict__) for s in samples], AnalysisConfig(benchmark_mode="mean"))
    r_min = analyze_item(sku, [MarketSample(**s.__dict__) for s in samples], AnalysisConfig(benchmark_mode="min"))

    assert r_med.benchmark_price == 110.0
    assert r_mean.benchmark_price == 120.0
    assert r_min.benchmark_price == 100.0


def test_summarize_results_excludes_insufficient_from_savings():
    demo_results = create_demo_comparison_results()
    # Add one SKU with insufficient samples so we verify savings aren't distorted
    extra_sku = SkuItem(row_index=99, sku_code="SKU-NO-DATA", name="定制工装件", quantity=10, procurement_price=500.0)
    demo_results.append(analyze_item(extra_sku, []))

    summary = summarize_results(demo_results)
    assert summary.total_skus == 11
    assert summary.insufficient_count == 1
    assert summary.evaluated_count == 10
    assert summary.advantage_count >= 3
    assert summary.slightly_high_count >= 1
    assert summary.too_high_count >= 1
    assert summary.total_procurement_amount > summary.total_benchmark_amount - summary.total_savings_amount
    # Verify total_savings_amount matches sum of evaluated item savings exactly
    expected_savings = round(sum(r.savings_amount for r in demo_results if r.savings_amount is not None), 2)
    assert summary.total_savings_amount == expected_savings
    assert "采购总金额" in summary.overall_conclusion


# ---------------------------------------------------------------------------
# 4. Excel & Word Report Exporter Tests
# ---------------------------------------------------------------------------
def test_export_excel_report_structure_and_hyperlinks(tmp_path: Path):
    results = create_demo_comparison_results()
    results[6].user_explanation = "含三年原厂次日上门更换服务及定制支架"
    # Inject an illegal XML control character into one sample title to test sanitization
    results[0].samples[0].title = "得力佳铂A4\x0b打印纸70g 8包整箱"

    out_xlsx = tmp_path / "price_report.xlsx"
    meta = ReportMetadata(project_name="2026年Q4办公设备采购比价", department="采购管理部")
    export_excel_report(results, out_xlsx, metadata=meta)

    assert out_xlsx.exists()
    wb = load_workbook(out_xlsx)
    assert wb.sheetnames == ["价格合理性汇总", "SKU比价明细", "市场采集原始样本"]

    # Sheet 1 assertions
    ws1 = wb["价格合理性汇总"]
    assert "2026年Q4办公设备采购比价" in str(ws1["A1"].value)
    assert len(ws1._charts) == 1
    assert ws1["B9"].value == 10  # total_skus

    # Sheet 2 assertions
    ws2 = wb["SKU比价明细"]
    assert ws2.freeze_panes == "D2"
    # Row 8 corresponds to results[6] (row_idx = 2 + 6 = 8)
    assert ws2.cell(row=8, column=21).value == "含三年原厂次日上门更换服务及定制支架"
    # Check clickable hyperlink in Sheet 2
    link_cell = ws2.cell(row=2, column=22)
    assert link_cell.hyperlink is not None
    assert link_cell.hyperlink.target.startswith("https://")
    # Check SUM formula in totals row (row 12)
    assert str(ws2.cell(row=12, column=17).value).startswith("=SUM(")

    # Sheet 3 assertions
    ws3 = wb["市场采集原始样本"]
    assert ws3.freeze_panes == "A2"
    raw_link = ws3.cell(row=2, column=13)
    assert raw_link.hyperlink is not None
    assert raw_link.hyperlink.target.startswith("https://")


def test_export_word_report_structure_and_eastasia_fonts(tmp_path: Path):
    results = create_demo_comparison_results()
    results[6].user_explanation = "戴尔显示器含原厂5年亮点包换服务，报价已低于代理商指导价。"

    out_docx = tmp_path / "采购价格合理性说明报告.docx"
    meta = ReportMetadata(
        project_name="2026年Q4综合采购项目",
        department="供应链采购部",
        preparer="张明",
        reviewer="李华",
        approver="王强",
    )
    export_word_report(results, out_docx, metadata=meta)

    assert out_docx.exists()
    doc = Document(out_docx)
    full_text = "\n".join(p.text for p in doc.paragraphs)
    assert "采购价格合理性说明报告" in full_text
    assert "一、采购概况与总体合理性结论" in full_text
    assert "二、市场比价方法与数据来源说明" in full_text
    assert "三、各SKU市场价格比对明细表" in full_text
    assert "四、重点及差异项价格合理性专项说明" in full_text
    assert "五、结语与签批栏" in full_text
    assert "戴尔显示器含原厂5年亮点包换服务" in full_text

    # Verify at least 4 tables exist (metadata, KPI, detail comparison, signature block)
    assert len(doc.tables) >= 4
    sign_table = doc.tables[-1]
    assert sign_table.cell(0, 0).text == "经办人"
    assert sign_table.cell(1, 0).text == "张明"

    # Verify w:eastAsia XML attribute is properly set for Chinese font rendering
    title_run = doc.paragraphs[0].runs[0]
    rFonts = title_run._r.find(qn("w:rPr")).find(qn("w:rFonts"))
    assert rFonts is not None
    assert rFonts.get(qn("w:eastAsia")) == "微软雅黑"
