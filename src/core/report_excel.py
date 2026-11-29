"""Audit-ready Excel (.xlsx) report exporter with 3 formatted sheets and embedded chart."""

from __future__ import annotations

from pathlib import Path
import re
from typing import Optional

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .analyzer import summarize_results
from .schemas import (
    AnalysisConfig,
    ComparisonResult,
    ReasonablenessLevel,
    ReportMetadata,
    SummaryMetrics,
)

_FONT_NAME = "微软雅黑"
_BENCHMARK_LABELS = {
    "median": "市场中位价",
    "mean": "市场均价",
    "min": "市场最低价",
}


_ILLEGAL_XML_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def _clean_text(value: str) -> str:
    """Strip ASCII control characters illegal in OOXML."""
    return _ILLEGAL_XML_RE.sub("", value) if value else ""


def _display_width(text: str) -> int:
    """Estimate Excel column width accounting for CJK double-width characters."""
    width = 0
    for ch in text:
        width += 2 if ord(ch) > 127 else 1
    return width


def _style_border(color: str = "D0D7DE") -> Border:
    side = Side(style="thin", color=color)
    return Border(left=side, right=side, top=side, bottom=side)


def _apply_range_border(ws, min_row: int, max_row: int, min_col: int, max_col: int, border: Border) -> None:
    for r in range(min_row, max_row + 1):
        for c in range(min_col, max_col + 1):
            ws.cell(row=r, column=c).border = border


def _is_http_url(url: str) -> bool:
    u = (url or "").strip().lower()
    return u.startswith("http://") or u.startswith("https://")


def _select_top_valid_urls(result: ComparisonResult, limit: int = 2) -> list[tuple[str, str]]:
    """Return up to `limit` (label, url) pairs from valid samples nearest to benchmark."""
    valid = [s for s in result.samples if s.is_valid and _is_http_url(s.url)]
    if not valid:
        valid = [s for s in result.samples if not s.excluded_by_user and _is_http_url(s.url)]
    if not valid:
        return []

    if result.benchmark_price is not None:
        valid.sort(key=lambda s: abs(s.price - result.benchmark_price))

    picked: list[tuple[str, str]] = []
    seen_urls: set[str] = set()
    for sample in valid:
        url = sample.url.strip()
        if url in seen_urls:
            continue
        seen_urls.add(url)
        label = f"{sample.platform or '参考'} ¥{sample.price:,.2f}"
        picked.append((label, url))
        if len(picked) >= limit:
            break
    return picked


def _build_summary_sheet(
    wb: Workbook,
    results: list[ComparisonResult],
    summary: SummaryMetrics,
    config: AnalysisConfig,
    meta: ReportMetadata,
) -> None:
    ws = wb.active
    ws.title = "价格合理性汇总"
    ws.views.sheetView[0].showGridLines = True

    thin_border = _style_border("D0D7DE")
    navy_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    section_fill = PatternFill(start_color="E8EEF5", end_color="E8EEF5", fill_type="solid")
    label_fill = PatternFill(start_color="F5F8FC", end_color="F5F8FC", fill_type="solid")
    narrative_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")

    # Title banner
    ws.merge_cells("A1:I2")
    title_cell = ws["A1"]
    title_cell.value = f"{meta.project_name} — 价格合理性比价汇总报告"
    title_cell.font = Font(name=_FONT_NAME, size=16, bold=True, color="FFFFFF")
    title_cell.fill = navy_fill
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 24

    # Report metadata block (rows 4-6)
    benchmark_label = _BENCHMARK_LABELS.get(config.benchmark_mode, "市场中位价")
    rules_text = (
        f"基准：{benchmark_label} | 合理上限：+{config.reasonable_upper_pct * 100:g}% | "
        f"偏高预警：+{config.warning_upper_pct * 100:g}% | 异常低价：{config.low_price_alert_pct * 100:g}% | "
        f"最低样本：{config.min_samples_required}条 | IQR剔除：{'开启' if config.enable_iqr_filter else '关闭'}"
    )
    meta_rows = [
        ("项目名称", meta.project_name, "编制部门", meta.department, "生成时间", summary.generated_at),
        ("编制日期", meta.report_date, "数据来源", meta.data_source_desc, "比价规则", rules_text),
    ]
    for offset, (k1, v1, k2, v2, k3, v3) in enumerate(meta_rows, start=4):
        ws.row_dimensions[offset].height = 22
        ws.cell(row=offset, column=1, value=k1).font = Font(name=_FONT_NAME, size=10, bold=True, color="1F4E78")
        ws.cell(row=offset, column=1).fill = label_fill
        ws.cell(row=offset, column=1).alignment = Alignment(horizontal="center", vertical="center")

        ws.merge_cells(start_row=offset, start_column=2, end_row=offset, end_column=3)
        ws.cell(row=offset, column=2, value=v1).font = Font(name=_FONT_NAME, size=10, color="222222")
        ws.cell(row=offset, column=2).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

        ws.cell(row=offset, column=4, value=k2).font = Font(name=_FONT_NAME, size=10, bold=True, color="1F4E78")
        ws.cell(row=offset, column=4).fill = label_fill
        ws.cell(row=offset, column=4).alignment = Alignment(horizontal="center", vertical="center")

        ws.merge_cells(start_row=offset, start_column=5, end_row=offset, end_column=6)
        ws.cell(row=offset, column=5, value=v2).font = Font(name=_FONT_NAME, size=10, color="222222")
        ws.cell(row=offset, column=5).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

        ws.cell(row=offset, column=7, value=k3).font = Font(name=_FONT_NAME, size=10, bold=True, color="1F4E78")
        ws.cell(row=offset, column=7).fill = label_fill
        ws.cell(row=offset, column=7).alignment = Alignment(horizontal="center", vertical="center")

        ws.merge_cells(start_row=offset, start_column=8, end_row=offset, end_column=9)
        ws.cell(row=offset, column=8, value=v3).font = Font(name=_FONT_NAME, size=10, color="222222")
        ws.cell(row=offset, column=8).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        _apply_range_border(ws, offset, offset, 1, 9, thin_border)
    ws.row_dimensions[5].height = 30

    # Section 1: KPI Summary Table (A7:D16)
    ws.merge_cells("A7:D7")
    s1 = ws["A7"]
    s1.value = "一、采购价格合理性核心指标（KPI）"
    s1.font = Font(name=_FONT_NAME, size=11, bold=True, color="1F4E78")
    s1.fill = section_fill
    s1.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[7].height = 24
    _apply_range_border(ws, 7, 7, 1, 4, thin_border)

    kpi_headers = ["核心指标", "统计数值", "说明"]
    ws.row_dimensions[8].height = 22
    ws.cell(row=8, column=1, value=kpi_headers[0])
    ws.cell(row=8, column=2, value=kpi_headers[1])
    ws.merge_cells("C8:D8")
    ws.cell(row=8, column=3, value=kpi_headers[2])
    for col in range(1, 5):
        c = ws.cell(row=8, column=col)
        c.font = Font(name=_FONT_NAME, size=10, bold=True, color="FFFFFF")
        c.fill = navy_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = thin_border

    kpi_rows = [
        ("采购SKU总数", summary.total_skus, "#,##0", "本次纳入比价分析的SKU总条目数", None),
        ("有效比对SKU数", summary.evaluated_count, "#,##0", f"有效市场样本≥{config.min_samples_required}条的SKU数", None),
        ("合理及优势SKU数", summary.passing_count, "#,##0", "评定为“价格优势”或“价格合理”的合计项数", None),
        ("价格合理率", summary.reasonable_rate, "0.00%", "合理及优势SKU数 / 采购SKU总数", "1E7E34" if summary.reasonable_rate >= 0.8 else "856404"),
        ("采购总金额", summary.total_procurement_amount, "¥#,##0.00", "全部采购SKU单价×数量合计", None),
        ("市场基准总金额", summary.total_benchmark_amount, "¥#,##0.00", "已完成有效比对SKU对应的市场基准总额", None),
        (
            "综合节约金额",
            summary.total_savings_amount,
            "¥#,##0.00",
            "正数表示低于市场基准节约资金，负数表示高于基准",
            "0F5132" if summary.total_savings_amount >= 0 else "B02A37",
        ),
        (
            "综合节资率",
            summary.savings_rate,
            "0.00%",
            "综合节约金额 / 市场基准总金额",
            "0F5132" if summary.savings_rate >= 0 else "B02A37",
        ),
    ]
    for idx, (label, value, num_fmt, desc, accent_color) in enumerate(kpi_rows, start=9):
        ws.row_dimensions[idx].height = 22
        c1 = ws.cell(row=idx, column=1, value=label)
        c1.font = Font(name=_FONT_NAME, size=10, bold=True, color="222222")
        c1.fill = label_fill
        c1.alignment = Alignment(horizontal="left", vertical="center")

        c2 = ws.cell(row=idx, column=2, value=value)
        c2.font = Font(name=_FONT_NAME, size=11, bold=True, color=accent_color or "1F4E78")
        c2.number_format = num_fmt
        c2.alignment = Alignment(horizontal="right", vertical="center")

        ws.merge_cells(start_row=idx, start_column=3, end_row=idx, end_column=4)
        c3 = ws.cell(row=idx, column=3, value=desc)
        c3.font = Font(name=_FONT_NAME, size=9.5, color="555555")
        c3.alignment = Alignment(horizontal="left", vertical="center")
        _apply_range_border(ws, idx, idx, 1, 4, thin_border)

    # Section 2: Rating Distribution Table (A18:D26)
    ws.merge_cells("A18:D18")
    s2 = ws["A18"]
    s2.value = "二、价格合理性等级分布统计"
    s2.font = Font(name=_FONT_NAME, size=11, bold=True, color="1F4E78")
    s2.fill = section_fill
    s2.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[18].height = 24
    _apply_range_border(ws, 18, 18, 1, 4, thin_border)

    dist_headers = ["合理性等级", "SKU数量", "占比", "判定标准说明"]
    ws.row_dimensions[19].height = 22
    for col, text in enumerate(dist_headers, start=1):
        c = ws.cell(row=19, column=col, value=text)
        c.font = Font(name=_FONT_NAME, size=10, bold=True, color="FFFFFF")
        c.fill = navy_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = thin_border

    dist_rows = [
        (
            ReasonablenessLevel.ADVANTAGE,
            summary.advantage_count,
            f"低于基准价 {abs(config.advantage_upper_pct) * 100:g}%~{abs(config.low_price_alert_pct) * 100:g}%",
        ),
        (
            ReasonablenessLevel.REASONABLE,
            summary.reasonable_count,
            f"处于基准价 {config.advantage_upper_pct * 100:g}% ~ +{config.reasonable_upper_pct * 100:g}% 区间",
        ),
        (
            ReasonablenessLevel.SLIGHTLY_HIGH,
            summary.slightly_high_count,
            f"高于基准价 +{config.reasonable_upper_pct * 100:g}% ~ +{config.warning_upper_pct * 100:g}%",
        ),
        (
            ReasonablenessLevel.TOO_HIGH,
            summary.too_high_count,
            f"高于基准价 +{config.warning_upper_pct * 100:g}% 以上，需专项说明",
        ),
        (
            ReasonablenessLevel.ABNORMALLY_LOW,
            summary.abnormally_low_count,
            f"低于基准价 {abs(config.low_price_alert_pct) * 100:g}% 以上，需核验规格",
        ),
        (
            ReasonablenessLevel.INSUFFICIENT_DATA,
            summary.insufficient_count,
            f"有效市场样本不足 {config.min_samples_required} 条",
        ),
    ]

    total_skus = summary.total_skus
    for idx, (level, count, rule_desc) in enumerate(dist_rows, start=20):
        ws.row_dimensions[idx].height = 22
        c1 = ws.cell(row=idx, column=1, value=level.value)
        c1.font = Font(name=_FONT_NAME, size=10, bold=True, color=level.text_color_hex)
        c1.fill = PatternFill(start_color=level.color_hex, end_color=level.color_hex, fill_type="solid")
        c1.alignment = Alignment(horizontal="center", vertical="center")

        c2 = ws.cell(row=idx, column=2, value=count)
        c2.font = Font(name=_FONT_NAME, size=10, color="222222")
        c2.number_format = "#,##0"
        c2.alignment = Alignment(horizontal="right", vertical="center")

        ratio = (count / total_skus) if total_skus > 0 else 0.0
        c3 = ws.cell(row=idx, column=3, value=ratio)
        c3.font = Font(name=_FONT_NAME, size=10, color="222222")
        c3.number_format = "0.0%"
        c3.alignment = Alignment(horizontal="right", vertical="center")

        c4 = ws.cell(row=idx, column=4, value=rule_desc)
        c4.font = Font(name=_FONT_NAME, size=9.5, color="555555")
        c4.alignment = Alignment(horizontal="left", vertical="center")
        _apply_range_border(ws, idx, idx, 1, 4, thin_border)

    # Total row for distribution
    ws.row_dimensions[26].height = 22
    ws.cell(row=26, column=1, value="合计").font = Font(name=_FONT_NAME, size=10, bold=True, color="1F4E78")
    ws.cell(row=26, column=1).alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(row=26, column=1).fill = label_fill

    tot_cnt = ws.cell(row=26, column=2, value="=SUM(B20:B25)")
    tot_cnt.font = Font(name=_FONT_NAME, size=10, bold=True, color="1F4E78")
    tot_cnt.number_format = "#,##0"
    tot_cnt.alignment = Alignment(horizontal="right", vertical="center")
    tot_cnt.fill = label_fill

    tot_pct = ws.cell(row=26, column=3, value=1.0 if total_skus > 0 else 0.0)
    tot_pct.font = Font(name=_FONT_NAME, size=10, bold=True, color="1F4E78")
    tot_pct.number_format = "0.0%"
    tot_pct.alignment = Alignment(horizontal="right", vertical="center")
    tot_pct.fill = label_fill

    ws.cell(row=26, column=4, value="按全部采购SKU统计").font = Font(name=_FONT_NAME, size=9.5, color="555555")
    ws.cell(row=26, column=4).fill = label_fill
    _apply_range_border(ws, 26, 26, 1, 4, thin_border)

    # Embedded BarChart positioned neatly at E7:I26
    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.title = "各合理性等级SKU数量分布"
    chart.y_axis.title = "SKU数量"
    chart.x_axis.title = "合理性等级"
    chart.legend = None
    data_ref = Reference(ws, min_col=2, min_row=19, max_row=25)
    cats_ref = Reference(ws, min_col=1, min_row=20, max_row=25)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    chart.width = 16.5
    chart.height = 10.8
    ws.add_chart(chart, "E7")

    # Section 3: Overall Reasonableness Narrative (A28:I32)
    ws.merge_cells("A28:I28")
    s3 = ws["A28"]
    s3.value = "三、采购价格合理性总体结论"
    s3.font = Font(name=_FONT_NAME, size=11, bold=True, color="1F4E78")
    s3.fill = section_fill
    s3.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[28].height = 24
    _apply_range_border(ws, 28, 28, 1, 9, thin_border)

    ws.merge_cells("A29:I32")
    nar = ws["A29"]
    nar.value = summary.overall_conclusion
    nar.font = Font(name=_FONT_NAME, size=10.5, color="222222")
    nar.fill = narrative_fill
    nar.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
    for r in range(29, 33):
        ws.row_dimensions[r].height = 22
    _apply_range_border(ws, 29, 32, 1, 9, thin_border)

    # Column widths for Sheet 1
    col_widths = {
        1: 20,
        2: 16,
        3: 14,
        4: 28,
        5: 14,
        6: 14,
        7: 14,
        8: 18,
        9: 24,
    }
    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def _build_detail_sheet(wb: Workbook, results: list[ComparisonResult], config: AnalysisConfig) -> None:
    ws = wb.create_sheet(title="SKU比价明细")
    ws.views.sheetView[0].showGridLines = True

    thin_border = _style_border("D0D7DE")
    navy_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    zebra_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    total_fill = PatternFill(start_color="E8EEF5", end_color="E8EEF5", fill_type="solid")

    headers = [
        "序号",
        "SKU编码",
        "商品名称",
        "品牌",
        "规格型号",
        "单位",
        "采购数量",
        "采购单价",
        "市场最低价",
        "市场中位价",
        "市场均价",
        "市场最高价",
        "比价基准价",
        "有效样本数",
        "偏差率",
        "合理性结论",
        "采购总额",
        "市场基准总额",
        "节约金额",
        "供应商",
        "合理性说明",
        "主参考链接",
        "次参考链接",
    ]

    ws.row_dimensions[1].height = 28
    for col_idx, text in enumerate(headers, start=1):
        c = ws.cell(row=1, column=col_idx, value=text)
        c.font = Font(name=_FONT_NAME, size=10, bold=True, color="FFFFFF")
        c.fill = navy_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = thin_border

    money_cols = {8, 9, 10, 11, 12, 13, 17, 18, 19}
    center_cols = {1, 2, 4, 6, 14, 16}

    for row_idx, res in enumerate(results, start=2):
        sku = res.sku
        explanation = res.effective_explanation
        top_urls = _select_top_valid_urls(res, limit=2)
        is_zebra = row_idx % 2 == 1

        row_values = [
            row_idx - 1,
            _clean_text(sku.sku_code),
            _clean_text(sku.name),
            _clean_text(sku.brand),
            _clean_text(sku.spec),
            _clean_text(sku.unit),
            sku.quantity,
            sku.procurement_price,
            res.market_min,
            res.market_median,
            res.market_mean,
            res.market_max,
            res.benchmark_price,
            res.valid_sample_count,
            res.deviation_pct,
            res.level.value,
            res.total_procurement_amount,
            res.total_benchmark_amount,
            res.savings_amount,
            _clean_text(sku.supplier),
            _clean_text(explanation),
            _clean_text(top_urls[0][0]) if len(top_urls) >= 1 else "",
            _clean_text(top_urls[1][0]) if len(top_urls) >= 2 else "",
        ]

        # Estimate row height based on explanation wrap
        est_lines = max(1, (len(explanation) // 26) + 1)
        ws.row_dimensions[row_idx].height = max(22, min(84, est_lines * 15 + 6))

        for col_idx, val in enumerate(row_values, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            cell.font = Font(name=_FONT_NAME, size=9.5, color="222222")
            cell.border = thin_border
            if is_zebra:
                cell.fill = zebra_fill

            if col_idx in money_cols:
                if val is not None:
                    cell.number_format = "¥#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif col_idx == 7:
                cell.number_format = "#,##0.##"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif col_idx == 15:
                if val is not None:
                    cell.number_format = "0.00%"
                    if val > config.warning_upper_pct:
                        cell.font = Font(name=_FONT_NAME, size=9.5, bold=True, color="B02A37")
                    elif val <= config.advantage_upper_pct and val > config.low_price_alert_pct:
                        cell.font = Font(name=_FONT_NAME, size=9.5, bold=True, color="0F5132")
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif col_idx == 16:
                cell.fill = PatternFill(
                    start_color=res.level.color_hex,
                    end_color=res.level.color_hex,
                    fill_type="solid",
                )
                cell.font = Font(name=_FONT_NAME, size=9.5, bold=True, color=res.level.text_color_hex)
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif col_idx == 19 and val is not None:
                color = "0F5132" if val >= 0 else "B02A37"
                cell.font = Font(name=_FONT_NAME, size=9.5, bold=True, color=color)
                cell.number_format = "¥#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif col_idx == 21:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            elif col_idx in (22, 23):
                url_idx = col_idx - 22
                if url_idx < len(top_urls):
                    cell.hyperlink = top_urls[url_idx][1]
                    cell.font = Font(name=_FONT_NAME, size=9.5, color="0563C1", underline="single")
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif col_idx in center_cols:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=(col_idx in (3, 5)))

    # Totals row at bottom
    if results:
        total_row = len(results) + 2
        ws.row_dimensions[total_row].height = 25
        for col_idx in range(1, len(headers) + 1):
            c = ws.cell(row=total_row, column=col_idx)
            c.fill = total_fill
            c.border = thin_border
            c.font = Font(name=_FONT_NAME, size=10, bold=True, color="1F4E78")

        ws.cell(row=total_row, column=1, value="合计").alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(row=total_row, column=2, value=f"{len(results)}项").alignment = Alignment(horizontal="center", vertical="center")

        last_data_row = len(results) + 1
        for col_idx in (17, 18, 19):
            col_letter = get_column_letter(col_idx)
            c = ws.cell(row=total_row, column=col_idx, value=f"=SUM({col_letter}2:{col_letter}{last_data_row})")
            c.number_format = "¥#,##0.00"
            c.alignment = Alignment(horizontal="right", vertical="center")

    # Auto-adjust column widths with sensible min/max caps
    fixed_caps = {
        1: (7, 9),
        2: (14, 18),
        3: (24, 34),
        4: (10, 14),
        5: (18, 26),
        6: (7, 9),
        7: (10, 12),
        8: (12, 15),
        9: (12, 15),
        10: (12, 15),
        11: (12, 15),
        12: (12, 15),
        13: (12, 15),
        14: (11, 13),
        15: (10, 12),
        16: (18, 22),
        17: (14, 17),
        18: (14, 17),
        19: (14, 17),
        20: (18, 24),
        21: (42, 52),
        22: (16, 22),
        23: (16, 22),
    }
    for col_idx in range(1, len(headers) + 1):
        min_w, max_w = fixed_caps.get(col_idx, (10, 24))
        max_seen = _display_width(headers[col_idx - 1]) + 3
        for r in range(2, len(results) + 2):
            v = ws.cell(row=r, column=col_idx).value
            if v is not None:
                max_seen = max(max_seen, _display_width(str(v)) + 2)
        ws.column_dimensions[get_column_letter(col_idx)].width = max(min_w, min(max_w, max_seen))

    ws.freeze_panes = "D2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{max(1, len(results) + 1)}"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def _build_raw_samples_sheet(wb: Workbook, results: list[ComparisonResult]) -> None:
    ws = wb.create_sheet(title="市场采集原始样本")
    ws.views.sheetView[0].showGridLines = True

    thin_border = _style_border("D0D7DE")
    navy_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    zebra_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    valid_fill = PatternFill(start_color="E6F4EA", end_color="E6F4EA", fill_type="solid")
    excluded_fill = PatternFill(start_color="FDE7E9", end_color="FDE7E9", fill_type="solid")

    headers = [
        "序号",
        "SKU编码",
        "采购商品名称",
        "采购单价",
        "采价平台",
        "参考商品标题",
        "店铺/渠道",
        "参考价格",
        "相关性评分",
        "是否有效",
        "状态/剔除原因",
        "采集时间",
        "来源链接",
    ]

    ws.row_dimensions[1].height = 26
    for col_idx, text in enumerate(headers, start=1):
        c = ws.cell(row=1, column=col_idx, value=text)
        c.font = Font(name=_FONT_NAME, size=10, bold=True, color="FFFFFF")
        c.fill = navy_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = thin_border

    row_idx = 2
    seq = 0
    for res in results:
        for sample in res.samples:
            seq += 1
            ws.row_dimensions[row_idx].height = 22
            is_zebra = row_idx % 2 == 1

            if sample.excluded_by_user:
                status_flag = "已剔除"
                reason = f"人工剔除{('：' + sample.note) if sample.note else ''}"
            elif sample.is_outlier:
                status_flag = "已剔除"
                reason = sample.note or "系统判定离群/异常样本"
            elif sample.price <= 0:
                status_flag = "已剔除"
                reason = "无效价格"
            else:
                status_flag = "有效"
                reason = sample.note or "有效参与基准计算"

            url_str = _clean_text((sample.url or "").strip())
            row_values = [
                seq,
                _clean_text(res.sku.sku_code),
                _clean_text(res.sku.name),
                res.sku.procurement_price,
                _clean_text(sample.platform),
                _clean_text(sample.title),
                _clean_text(sample.shop_name),
                sample.price,
                sample.relevance_score,
                status_flag,
                _clean_text(reason),
                _clean_text(sample.fetched_at),
                url_str,
            ]

            for col_idx, val in enumerate(row_values, start=1):
                cell = ws.cell(row=row_idx, column=col_idx, value=val)
                cell.font = Font(name=_FONT_NAME, size=9.5, color="222222")
                cell.border = thin_border
                if is_zebra:
                    cell.fill = zebra_fill

                if col_idx in (4, 8):
                    cell.number_format = "¥#,##0.00"
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                elif col_idx == 9:
                    cell.number_format = "0.00"
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                elif col_idx == 10:
                    if status_flag == "有效":
                        cell.fill = valid_fill
                        cell.font = Font(name=_FONT_NAME, size=9.5, bold=True, color="1E7E34")
                    else:
                        cell.fill = excluded_fill
                        cell.font = Font(name=_FONT_NAME, size=9.5, bold=True, color="B02A37")
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif col_idx == 13:
                    if _is_http_url(url_str):
                        cell.hyperlink = url_str
                        cell.value = "打开商品链接"
                        cell.font = Font(name=_FONT_NAME, size=9.5, color="0563C1", underline="single")
                        cell.alignment = Alignment(horizontal="center", vertical="center")
                    else:
                        cell.alignment = Alignment(horizontal="left", vertical="center")
                elif col_idx in (1, 2, 5, 12):
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="center")
            row_idx += 1

    widths = [7, 15, 28, 12, 12, 38, 18, 12, 11, 10, 24, 20, 16]
    for col_idx, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(col_idx)].width = w

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{max(1, row_idx - 1)}"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def export_excel_report(
    results: list[ComparisonResult],
    output_path: str | Path,
    summary: Optional[SummaryMetrics] = None,
    config: Optional[AnalysisConfig] = None,
    metadata: Optional[ReportMetadata] = None,
    project_name: Optional[str] = None,
) -> Path:
    """Export an audit-ready 3-sheet Excel (.xlsx) comparison report.

    Sheets:
        1. 价格合理性汇总: Executive metadata, KPI summary, rating distribution, BarChart, conclusion.
        2. SKU比价明细: Per-SKU benchmarks, deviations, color-coded ratings, totals, explanations, hyperlinks.
        3. 市场采集原始样本: Complete audit trail of every collected sample with exclusion reasons & links.
    """
    cfg = config or AnalysisConfig()
    effective_summary = summary or summarize_results(results, config=cfg)
    meta = metadata or ReportMetadata()
    if project_name:
        meta = ReportMetadata(
            project_name=project_name,
            department=meta.department,
            preparer=meta.preparer,
            reviewer=meta.reviewer,
            approver=meta.approver,
            report_date=meta.report_date,
            data_source_desc=meta.data_source_desc,
        )

    path = Path(output_path)
    path.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    _build_summary_sheet(wb, results, effective_summary, cfg, meta)
    _build_detail_sheet(wb, results, cfg)
    _build_raw_samples_sheet(wb, results)

    wb.save(path)
    return path
