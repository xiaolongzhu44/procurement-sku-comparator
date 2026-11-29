"""Formal Chinese corporate Word (.docx) report exporter for procurement price justification."""

from __future__ import annotations

from pathlib import Path
import re
from typing import Optional

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

from .analyzer import summarize_results
from .schemas import (
    AnalysisConfig,
    ComparisonResult,
    ReasonablenessLevel,
    ReportMetadata,
    SummaryMetrics,
)

_FONT_CN = "微软雅黑"
_FONT_BODY = "宋体"
_BENCHMARK_LABELS = {
    "median": "市场中位价",
    "mean": "市场均价",
    "min": "市场最低价",
}


_ILLEGAL_XML_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def _clean_text(value: str) -> str:
    """Strip ASCII control characters incompatible with OOXML."""
    return _ILLEGAL_XML_RE.sub("", value) if value else ""


def _hex_to_rgb(hex_str: str) -> RGBColor:
    clean = hex_str.lstrip("#")
    return RGBColor(int(clean[0:2], 16), int(clean[2:4], 16), int(clean[4:6], 16))


def _set_run_font(
    run,
    font_name: str = _FONT_CN,
    size_pt: float = 10.5,
    bold: bool = False,
    color_hex: Optional[str] = None,
) -> None:
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.bold = bold
    if color_hex:
        run.font.color.rgb = _hex_to_rgb(color_hex)

    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), font_name)
    rFonts.set(qn("w:hAnsi"), font_name)
    rFonts.set(qn("w:eastAsia"), font_name)
    rFonts.set(qn("w:cs"), font_name)


def _set_cell_shading(cell, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    existing = tcPr.find(qn("w:shd"))
    if existing is not None:
        tcPr.remove(existing)
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex.lstrip("#")}"/>')
    tcPr.append(shading)


def _set_cell_margins(cell, top: int = 80, bottom: int = 80, left: int = 110, right: int = 110) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    existing = tcPr.find(qn("w:tcMar"))
    if existing is not None:
        tcPr.remove(existing)
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def _set_table_borders(table, color: str = "BFBFBF", sz: str = "4") -> None:
    tblPr = table._tbl.tblPr
    existing = tblPr.find(qn("w:tblBorders"))
    if existing is not None:
        tblPr.remove(existing)
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def _set_repeat_header(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def _prevent_row_split(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def _set_row_height(row, cm_height: float) -> None:
    trPr = row._tr.get_or_add_trPr()
    trHeight = OxmlElement("w:trHeight")
    trHeight.set(qn("w:val"), str(int(cm_height * 567)))
    trHeight.set(qn("w:hRule"), "atLeast")
    trPr.append(trHeight)


def _write_cell(
    cell,
    text: str,
    *,
    font_name: str = _FONT_CN,
    size_pt: float = 9.0,
    bold: bool = False,
    color_hex: str = "222222",
    fill_hex: Optional[str] = None,
    align: WD_ALIGN_PARAGRAPH = WD_ALIGN_PARAGRAPH.LEFT,
) -> None:
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    _set_cell_margins(cell)
    if fill_hex:
        _set_cell_shading(cell, fill_hex)
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(1.5)
    p.paragraph_format.space_after = Pt(1.5)
    p.paragraph_format.line_spacing = 1.15
    run = p.add_run(_clean_text(text))
    _set_run_font(run, font_name=font_name, size_pt=size_pt, bold=bold, color_hex=color_hex)


def _add_section_heading(doc: Document, title: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    # Bottom accent border under heading
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:bottom w:val="single" w:sz="8" w:space="3" w:color="1F4E78"/>'
        f"</w:pBdr>"
    )
    pPr.append(pBdr)
    run = p.add_run(title)
    _set_run_font(run, font_name=_FONT_CN, size_pt=13, bold=True, color_hex="1F4E78")


def _add_sub_heading(doc: Document, title: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(title)
    _set_run_font(run, font_name=_FONT_CN, size_pt=11, bold=True, color_hex="2B547E")


def _add_body_paragraph(
    doc: Document,
    text: str,
    *,
    indent_first_line: bool = True,
    bold_prefix: str = "",
    size_pt: float = 10.5,
) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.line_spacing = 1.35
    if indent_first_line:
        p.paragraph_format.first_line_indent = Cm(0.74)
    if bold_prefix:
        r_pre = p.add_run(_clean_text(bold_prefix))
        _set_run_font(r_pre, font_name=_FONT_CN, size_pt=size_pt, bold=True, color_hex="1F4E78")
    run = p.add_run(_clean_text(text))
    _set_run_font(run, font_name=_FONT_BODY, size_pt=size_pt, bold=False, color_hex="222222")


def _configure_document(doc: Document, project_name: str) -> None:
    # Configure page setup (A4)
    for section in doc.sections:
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)
        section.top_margin = Cm(2.2)
        section.bottom_margin = Cm(2.2)
        section.left_margin = Cm(2.0)
        section.right_margin = Cm(2.0)

        # Header & Footer
        header_p = section.header.paragraphs[0]
        header_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = header_p.add_run(f"{project_name} · 采购价格合理性说明报告")
        _set_run_font(hr, font_name=_FONT_CN, size_pt=8.5, color_hex="777777")

        footer_p = section.footer.paragraphs[0]
        footer_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr = footer_p.add_run("内部采购审核文件 · 由采购SKU价格合理性比价系统生成")
        _set_run_font(fr, font_name=_FONT_CN, size_pt=8.5, color_hex="888888")

    # Configure Normal style eastAsia font (safe across python-docx 0.8.x and 1.x)
    normal_style = doc.styles["Normal"]
    normal_style.font.name = _FONT_CN
    normal_style.font.size = Pt(10.5)
    rPr = normal_style.element.find(qn("w:rPr"))
    if rPr is None:
        rPr = OxmlElement("w:rPr")
        normal_style.element.append(rPr)
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), _FONT_CN)
    rFonts.set(qn("w:hAnsi"), _FONT_CN)
    rFonts.set(qn("w:eastAsia"), _FONT_CN)
    rFonts.set(qn("w:cs"), _FONT_CN)


def _fmt_money(val: Optional[float]) -> str:
    return f"¥{val:,.2f}" if val is not None else "—"


def _fmt_pct(val: Optional[float]) -> str:
    if val is None:
        return "—"
    sign = "+" if val > 0 else ""
    return f"{sign}{val * 100:.2f}%"


def export_word_report(
    results: list[ComparisonResult],
    output_path: str | Path,
    summary: Optional[SummaryMetrics] = None,
    config: Optional[AnalysisConfig] = None,
    metadata: Optional[ReportMetadata] = None,
    project_name: Optional[str] = None,
) -> Path:
    """Export a formal Chinese procurement price reasonableness Word (.docx) report."""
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

    doc = Document()
    _configure_document(doc, meta.project_name)

    # Document Title Banner
    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_p.paragraph_format.space_before = Pt(4)
    title_p.paragraph_format.space_after = Pt(4)
    title_run = title_p.add_run("采购价格合理性说明报告")
    _set_run_font(title_run, font_name=_FONT_CN, size_pt=20, bold=True, color_hex="1F4E78")

    sub_p = doc.add_paragraph()
    sub_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub_p.paragraph_format.space_before = Pt(0)
    sub_p.paragraph_format.space_after = Pt(12)
    sub_run = sub_p.add_run(meta.project_name)
    _set_run_font(sub_run, font_name=_FONT_CN, size_pt=12, bold=False, color_hex="44546A")

    # Document Metadata Table
    benchmark_label = _BENCHMARK_LABELS.get(cfg.benchmark_mode, "市场中位价")
    meta_table = doc.add_table(rows=3, cols=4)
    meta_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(meta_table, color="C5D0DC")
    meta_entries = [
        ("项目名称", meta.project_name, "编制部门", meta.department),
        ("编制日期", meta.report_date, "报告生成时间", effective_summary.generated_at),
        ("比价基准", f"{benchmark_label}（合理上限+{cfg.reasonable_upper_pct * 100:g}%）", "比价依据", meta.data_source_desc),
    ]
    meta_widths = [Cm(2.8), Cm(5.7), Cm(2.8), Cm(5.7)]
    for r_idx, (k1, v1, k2, v2) in enumerate(meta_entries):
        row = meta_table.rows[r_idx]
        _prevent_row_split(row)
        vals = [(k1, True, "EEF3F8", "1F4E78"), (v1, False, None, "222222"), (k2, True, "EEF3F8", "1F4E78"), (v2, False, None, "222222")]
        for c_idx, (txt, is_bold, bg, fg) in enumerate(vals):
            row.cells[c_idx].width = meta_widths[c_idx]
            _write_cell(
                row.cells[c_idx],
                txt,
                size_pt=9.5,
                bold=is_bold,
                color_hex=fg,
                fill_hex=bg,
                align=WD_ALIGN_PARAGRAPH.CENTER if is_bold else WD_ALIGN_PARAGRAPH.LEFT,
            )

    # =========================================================================
    # 一、采购概况与总体合理性结论
    # =========================================================================
    _add_section_heading(doc, "一、采购概况与总体合理性结论")
    _add_body_paragraph(doc, effective_summary.overall_conclusion, indent_first_line=True)

    # Executive KPI Table
    kpi_table = doc.add_table(rows=4, cols=4)
    kpi_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(kpi_table, color="B8C7D9")
    savings_color = "0F5132" if effective_summary.total_savings_amount >= 0 else "B02A37"
    rate_color = "1E7E34" if effective_summary.reasonable_rate >= 0.8 else "856404"
    kpi_grid = [
        ("采购SKU总数", f"{effective_summary.total_skus} 项", "有效比对SKU数", f"{effective_summary.evaluated_count} 项"),
        ("价格合理及优势项数", f"{effective_summary.passing_count} 项", "综合价格合理率", f"{effective_summary.reasonable_rate * 100:.2f}%"),
        ("采购总金额", _fmt_money(effective_summary.total_procurement_amount), "市场基准总金额", _fmt_money(effective_summary.total_benchmark_amount)),
        ("综合节约采购金额", _fmt_money(effective_summary.total_savings_amount), "综合节资率", f"{effective_summary.savings_rate * 100:.2f}%"),
    ]
    for r_idx, (k1, v1, k2, v2) in enumerate(kpi_grid):
        row = kpi_table.rows[r_idx]
        _prevent_row_split(row)
        c1_color = savings_color if r_idx == 3 else "1F4E78"
        c2_color = rate_color if r_idx == 1 else (savings_color if r_idx == 3 else "1F4E78")
        entries = [
            (k1, True, "F4F7FB", "333333", WD_ALIGN_PARAGRAPH.CENTER),
            (v1, True, None, c1_color, WD_ALIGN_PARAGRAPH.RIGHT),
            (k2, True, "F4F7FB", "333333", WD_ALIGN_PARAGRAPH.CENTER),
            (v2, True, None, c2_color, WD_ALIGN_PARAGRAPH.RIGHT),
        ]
        for c_idx, (txt, is_bold, bg, fg, align) in enumerate(entries):
            row.cells[c_idx].width = meta_widths[c_idx]
            _write_cell(row.cells[c_idx], txt, size_pt=9.5, bold=is_bold, color_hex=fg, fill_hex=bg, align=align)

    # =========================================================================
    # 二、市场比价方法与数据来源说明
    # =========================================================================
    _add_section_heading(doc, "二、市场比价方法与数据来源说明")

    # Summarize actual platforms observed
    platforms: list[str] = []
    seen_p: set[str] = set()
    total_samples = 0
    valid_samples_total = 0
    for res in results:
        for s in res.samples:
            total_samples += 1
            if s.is_valid:
                valid_samples_total += 1
            if s.platform and s.platform not in seen_p:
                seen_p.add(s.platform)
                platforms.append(s.platform)
    platform_str = "、".join(platforms) if platforms else "主流公开电商平台及供应商市场询价"

    _add_body_paragraph(
        doc,
        f"本次市场价格调研覆盖 {platform_str} 等公开市场渠道，累计采集市场参考样本 {total_samples} 条，"
        f"经有效性清洗后实际纳入基准计算的有效样本 {valid_samples_total} 条。所有原始样本及对应商品链接均已留存备查（详见配套Excel报告《市场采集原始样本》工作表）。",
        bold_prefix="1. 数据来源与采集范围：",
        indent_first_line=False,
    )
    iqr_desc = (
        "对有效样本数达到4条及以上的SKU启用IQR四分位距法（1.5倍四分位距）自动识别并剔除异常低价配件、引流标价及虚高离群值"
        if cfg.enable_iqr_filter
        else "已按配置关闭IQR离群值自动过滤，采用全部通过相关性审核的样本"
    )
    _add_body_paragraph(
        doc,
        f"系统首先过滤相关性评分低于 {cfg.min_relevance_score:.2f} 的非同款/配件噪音，尊重人工复核剔除标记；{iqr_desc}。"
        f"当有效样本数满足最低要求（≥{cfg.min_samples_required}条）时，以{benchmark_label}作为市场比价基准价，测算偏差率 =（采购单价 - 比价基准价）/ 比价基准价。",
        bold_prefix="2. 异常值清洗与基准计算规则：",
        indent_first_line=False,
    )
    _add_body_paragraph(
        doc,
        f"本次价格合理性等级划分标准如下：低于基准价{abs(cfg.advantage_upper_pct) * 100:g}%~{abs(cfg.low_price_alert_pct) * 100:g}%评定为“价格优势”；"
        f"处于{cfg.advantage_upper_pct * 100:g}%~+{cfg.reasonable_upper_pct * 100:g}%区间评定为“价格合理”；"
        f"高于基准价+{cfg.reasonable_upper_pct * 100:g}%~+{cfg.warning_upper_pct * 100:g}%评定为“略高于市场价”；"
        f"高于基准价+{cfg.warning_upper_pct * 100:g}%以上评定为“价格偏高需说明”；"
        f"低于基准价{abs(cfg.low_price_alert_pct) * 100:g}%以上评定为“价格异常偏低需核验”；"
        f"有效样本不足{cfg.min_samples_required}条评定为“市场样本不足待核验”。",
        bold_prefix="3. 合理性等级判定标准：",
        indent_first_line=False,
    )

    # =========================================================================
    # 三、各SKU市场价格比对明细表
    # =========================================================================
    _add_section_heading(doc, "三、各SKU市场价格比对明细表")

    detail_headers = [
        ("序号", Cm(1.0)),
        ("SKU编码", Cm(2.1)),
        ("商品名称/规格", Cm(4.0)),
        ("数量", Cm(1.1)),
        ("采购单价", Cm(1.8)),
        ("市场基准价", Cm(1.8)),
        ("偏差率", Cm(1.5)),
        ("节约金额", Cm(1.8)),
        ("合理性结论", Cm(1.9)),
    ]

    detail_table = doc.add_table(rows=1, cols=len(detail_headers))
    detail_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(detail_table, color="BFBFBF")

    hdr_row = detail_table.rows[0]
    _set_repeat_header(hdr_row)
    _prevent_row_split(hdr_row)
    for c_idx, (title, width) in enumerate(detail_headers):
        hdr_row.cells[c_idx].width = width
        _write_cell(
            hdr_row.cells[c_idx],
            title,
            size_pt=8.5,
            bold=True,
            color_hex="FFFFFF",
            fill_hex="1F4E78",
            align=WD_ALIGN_PARAGRAPH.CENTER,
        )

    for idx, res in enumerate(results, start=1):
        row = detail_table.add_row()
        _prevent_row_split(row)
        bg = "F8FAFC" if idx % 2 == 0 else None
        sku = res.sku
        name_spec = f"{sku.name}\n({sku.spec})" if sku.spec else sku.name
        qty_str = f"{sku.quantity:g}{sku.unit}" if sku.unit else f"{sku.quantity:g}"

        row_cells = [
            (str(idx), WD_ALIGN_PARAGRAPH.CENTER, bg, "222222", False),
            (sku.sku_code, WD_ALIGN_PARAGRAPH.CENTER, bg, "222222", False),
            (name_spec, WD_ALIGN_PARAGRAPH.LEFT, bg, "222222", False),
            (qty_str, WD_ALIGN_PARAGRAPH.RIGHT, bg, "222222", False),
            (_fmt_money(sku.procurement_price), WD_ALIGN_PARAGRAPH.RIGHT, bg, "222222", False),
            (_fmt_money(res.benchmark_price), WD_ALIGN_PARAGRAPH.RIGHT, bg, "222222", False),
            (
                _fmt_pct(res.deviation_pct),
                WD_ALIGN_PARAGRAPH.RIGHT,
                bg,
                "B02A37" if (res.deviation_pct is not None and res.deviation_pct > cfg.warning_upper_pct) else "222222",
                False,
            ),
            (
                _fmt_money(res.savings_amount),
                WD_ALIGN_PARAGRAPH.RIGHT,
                bg,
                ("0F5132" if (res.savings_amount or 0) >= 0 else "B02A37") if res.savings_amount is not None else "666666",
                False,
            ),
            (res.level.value, WD_ALIGN_PARAGRAPH.CENTER, res.level.color_hex, res.level.text_color_hex, True),
        ]

        for c_idx, (txt, align, cell_bg, fg, is_bold) in enumerate(row_cells):
            row.cells[c_idx].width = detail_headers[c_idx][1]
            _write_cell(
                row.cells[c_idx],
                txt,
                size_pt=8.2,
                bold=is_bold,
                color_hex=fg,
                fill_hex=cell_bg,
                align=align,
            )

    # Totals row
    if results:
        tot_row = detail_table.add_row()
        _prevent_row_split(tot_row)
        tot_cells = [
            ("合计", WD_ALIGN_PARAGRAPH.CENTER),
            (f"{len(results)}项", WD_ALIGN_PARAGRAPH.CENTER),
            (f"采购总额：{_fmt_money(effective_summary.total_procurement_amount)}", WD_ALIGN_PARAGRAPH.LEFT),
            ("", WD_ALIGN_PARAGRAPH.RIGHT),
            ("", WD_ALIGN_PARAGRAPH.RIGHT),
            (f"基准：{_fmt_money(effective_summary.total_benchmark_amount)}", WD_ALIGN_PARAGRAPH.RIGHT),
            (f"节资率{effective_summary.savings_rate * 100:.1f}%", WD_ALIGN_PARAGRAPH.RIGHT),
            (_fmt_money(effective_summary.total_savings_amount), WD_ALIGN_PARAGRAPH.RIGHT),
            (f"合理率{effective_summary.reasonable_rate * 100:.1f}%", WD_ALIGN_PARAGRAPH.CENTER),
        ]
        for c_idx, (txt, align) in enumerate(tot_cells):
            tot_row.cells[c_idx].width = detail_headers[c_idx][1]
            _write_cell(
                tot_row.cells[c_idx],
                txt,
                size_pt=8.2,
                bold=True,
                color_hex="1F4E78",
                fill_hex="E8EEF5",
                align=align,
            )

    # =========================================================================
    # 四、重点及差异项价格合理性专项说明
    # =========================================================================
    _add_section_heading(doc, "四、重点及差异项价格合理性专项说明")

    attention_levels = {
        ReasonablenessLevel.TOO_HIGH,
        ReasonablenessLevel.SLIGHTLY_HIGH,
        ReasonablenessLevel.ABNORMALLY_LOW,
        ReasonablenessLevel.INSUFFICIENT_DATA,
    }
    attention_items = [r for r in results if r.level in attention_levels]

    _add_sub_heading(doc, "（一）差异及待核验项目专项说明")
    if not attention_items:
        _add_body_paragraph(
            doc,
            "本次比对范围内全部SKU采购单价均处于市场合理或优势区间，未发现显著偏高、异常偏低或样本不足项目，无需额外提交差异专项说明。",
            indent_first_line=True,
        )
    else:
        for idx, res in enumerate(attention_items, start=1):
            sku = res.sku
            header_line = (
                f"{idx}. [{res.level.value}] {sku.sku_code} {sku.name}"
                f"（规格：{sku.spec or '未注明'}，采购单价：{_fmt_money(sku.procurement_price)}，"
                f"市场基准价：{_fmt_money(res.benchmark_price)}，偏差率：{_fmt_pct(res.deviation_pct)}）"
            )
            p_item = doc.add_paragraph()
            p_item.paragraph_format.space_before = Pt(6)
            p_item.paragraph_format.space_after = Pt(2)
            p_item.paragraph_format.keep_with_next = True
            r_hdr = p_item.add_run(header_line)
            _set_run_font(r_hdr, font_name=_FONT_CN, size_pt=10.0, bold=True, color_hex=res.level.text_color_hex)

            if res.user_explanation.strip():
                _add_body_paragraph(
                    doc,
                    res.user_explanation.strip(),
                    bold_prefix="采购专项说明：",
                    indent_first_line=False,
                    size_pt=9.8,
                )
                _add_body_paragraph(
                    doc,
                    res.auto_explanation,
                    bold_prefix="系统比价依据：",
                    indent_first_line=False,
                    size_pt=9.2,
                )
            else:
                _add_body_paragraph(
                    doc,
                    res.auto_explanation,
                    bold_prefix="系统核查意见：",
                    indent_first_line=False,
                    size_pt=9.8,
                )
                _add_body_paragraph(
                    doc,
                    "（请采购经办人结合供应商报价单、含税账期、送货安装、原厂质保或技术规格差异补充说明：____________________________________）",
                    bold_prefix="经办人补充说明：",
                    indent_first_line=False,
                    size_pt=9.5,
                )

    _add_sub_heading(doc, "（二）主要降本增效（节资）项目亮点")
    savings_items = [r for r in results if r.savings_amount is not None and r.savings_amount > 0]
    savings_items.sort(key=lambda r: r.savings_amount or 0.0, reverse=True)
    top_savings = savings_items[:5]

    if not top_savings:
        _add_body_paragraph(doc, "本次比对暂未统计到显著低于市场基准的单项节资记录。", indent_first_line=True)
    else:
        for idx, res in enumerate(top_savings, start=1):
            sku = res.sku
            text = (
                f"{sku.sku_code} {sku.name}：采购单价 {_fmt_money(sku.procurement_price)}，"
                f"低于市场基准价 {_fmt_money(res.benchmark_price)}（偏差 {_fmt_pct(res.deviation_pct)}），"
                f"按采购数量 {sku.quantity:g}{sku.unit or '件'} 测算，预计节约采购资金 {_fmt_money(res.savings_amount)}。"
            )
            _add_body_paragraph(doc, text, bold_prefix=f"{idx}. ", indent_first_line=False, size_pt=9.8)

    # =========================================================================
    # 五、结语与签批栏
    # =========================================================================
    _add_section_heading(doc, "五、结语与签批栏")
    if not attention_items and effective_summary.total_skus > 0:
        closing = (
            "综上所述，本次采购清单经公开市场多平台抽样比价及统计学异常值剔除核验，"
            "整体采购价格处于市场公允合理水平并具备良好成本控制效果，特此出具合理性说明报告，呈请审批。"
        )
    else:
        closing = (
            "综上所述，本次采购已完成公开市场多平台价格比对与合理性评估。"
            "对于上述标示的差异及待核验项目，请在完成供应商复核或补充商务合理性说明后，一并呈请审批。"
        )
    _add_body_paragraph(doc, closing, indent_first_line=True)

    sign_table = doc.add_table(rows=2, cols=4)
    sign_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(sign_table, color="99A8B8")
    sign_headers = ["经办人", "审核人", "审批人", "签批日期"]
    sign_values = [
        meta.preparer or "",
        meta.reviewer or "",
        meta.approver or "",
        meta.report_date or "",
    ]
    sign_col_w = Cm(4.25)
    for c_idx in range(4):
        sign_table.rows[0].cells[c_idx].width = sign_col_w
        sign_table.rows[1].cells[c_idx].width = sign_col_w
        _write_cell(
            sign_table.rows[0].cells[c_idx],
            sign_headers[c_idx],
            size_pt=9.5,
            bold=True,
            color_hex="1F4E78",
            fill_hex="EEF3F8",
            align=WD_ALIGN_PARAGRAPH.CENTER,
        )
        _write_cell(
            sign_table.rows[1].cells[c_idx],
            sign_values[c_idx],
            size_pt=10.0,
            bold=False,
            color_hex="222222",
            align=WD_ALIGN_PARAGRAPH.CENTER,
        )
    _set_row_height(sign_table.rows[1], 1.4)
    _prevent_row_split(sign_table.rows[0])
    _prevent_row_split(sign_table.rows[1])

    doc.save(path)
    return path
