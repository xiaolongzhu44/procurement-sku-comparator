"""Excel (.xlsx) and CSV reader with Chinese/English procurement header auto-detection."""

from __future__ import annotations

import csv
import math
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Optional

from openpyxl import load_workbook

from .schemas import SkuItem

# Canonical internal fields: (field_key, Chinese display label, required)
CANONICAL_FIELDS: tuple[tuple[str, str, bool], ...] = (
    ("sku_code", "SKU编码", False),
    ("name", "商品名称", True),
    ("brand", "品牌", False),
    ("spec", "规格型号", False),
    ("unit", "单位", False),
    ("quantity", "采购数量", False),
    ("procurement_price", "采购单价", True),
    ("supplier", "供应商", False),
    ("remark", "备注", False),
)

# Priority-ordered keyword rules per canonical field (exact matches rank higher than substring matches)
_HEADER_KEYWORDS: dict[str, list[str]] = {
    "sku_code": [
        "sku编码",
        "sku编号",
        "sku",
        "物料编码",
        "物料编号",
        "商品编码",
        "产品编码",
        "货号",
        "编码",
        "编号",
        "item code",
        "sku code",
        "part no",
        "material code",
        "code",
    ],
    "name": [
        "商品名称",
        "物料名称",
        "产品名称",
        "物资名称",
        "货品名称",
        "采购品名",
        "品名",
        "名称",
        "item name",
        "product name",
        "sku name",
        "description",
        "name",
    ],
    "brand": [
        "品牌",
        "厂商",
        "厂家",
        "制造商",
        "生产厂家",
        "brand",
        "manufacturer",
        "make",
    ],
    "spec": [
        "规格型号",
        "型号规格",
        "规格/型号",
        "型号",
        "规格",
        "参数",
        "技术参数",
        "配置",
        "spec",
        "specification",
        "model",
    ],
    "unit": [
        "计量单位",
        "采购单位",
        "单位",
        "unit",
        "uom",
    ],
    "quantity": [
        "采购数量",
        "计划数量",
        "申购数量",
        "需求数量",
        "数量",
        "qty",
        "quantity",
        "count",
    ],
    "procurement_price": [
        "采购单价",
        "含税单价",
        "不含税单价",
        "含税报价",
        "成交单价",
        "协议单价",
        "投标单价",
        "核定单价",
        "单价",
        "报价",
        "采购价",
        "unit price",
        "procurement price",
        "price",
        "quote",
    ],
    "supplier": [
        "供应商名称",
        "供应商",
        "报价单位",
        "供货商",
        "中标单位",
        "supplier",
        "vendor",
    ],
    "remark": [
        "备注",
        "说明",
        "附注",
        "采购说明",
        "remark",
        "remarks",
        "note",
        "notes",
        "comment",
    ],
}

# Negative keywords to avoid matching total amount columns as unit price, or sequence numbers as SKU codes
_NEGATIVE_KEYWORDS: dict[str, tuple[str, ...]] = {
    "procurement_price": ("总价", "总额", "总金额", "合计", "小计", "金额", "市场", "参考", "基准", "total", "amount"),
    "sku_code": ("序号", "行号", "index", "no."),
    "quantity": ("单价", "金额", "总价", "价格"),
    "name": ("供应商", "厂家", "品牌", "项目", "部门"),
}

_SUMMARY_ROW_MARKERS = ("合计", "总计", "小计", "汇总", "total", "subtotal", "grand total")
_CSV_ENCODINGS = ("utf-8-sig", "utf-8", "gb18030", "gbk", "utf-16")


@dataclass
class FilePreview:
    """Preview payload for UI ColumnMappingDialog."""

    file_path: str
    headers: list[str]
    rows: list[list[Any]]
    total_rows: int
    detected_mapping: dict[str, Optional[str]]
    sheet_names: list[str] = field(default_factory=list)
    active_sheet: str = ""
    header_row_index: int = 1
    encoding: str = ""


def _normalize_header(text: Any) -> str:
    if text is None:
        return ""
    s = str(text).strip().lower()
    # Remove parenthetical unit annotations like (元), （含税）, [RMB]
    s_clean = re.sub(r"[\(（\[【].*?[\)）\]】]", "", s)
    s_clean = re.sub(r"[\s_\-:：/\\]+", " ", s_clean).strip()
    return s_clean or s


def _score_header(header: str, field_key: str) -> int:
    norm = _normalize_header(header)
    if not norm:
        return 0
    raw_lower = str(header).strip().lower()

    for neg in _NEGATIVE_KEYWORDS.get(field_key, ()):
        if neg in norm or neg in raw_lower:
            return 0

    keywords = _HEADER_KEYWORDS.get(field_key, [])
    best_score = 0
    for idx, kw in enumerate(keywords):
        priority_bonus = max(1, len(keywords) - idx)
        if norm == kw or raw_lower == kw:
            score = 1000 + priority_bonus * 10
        elif kw in norm or kw in raw_lower:
            # Prefer longer keyword matches
            score = 500 + len(kw) * 10 + priority_bonus
        else:
            score = 0
        if score > best_score:
            best_score = score
    return best_score


def detect_column_mapping(headers: list[str]) -> dict[str, Optional[str]]:
    """Auto-detect canonical procurement column mappings from header names."""
    mapping: dict[str, Optional[str]] = {field_key: None for field_key, _, _ in CANONICAL_FIELDS}
    candidates: list[tuple[int, str, str]] = []

    for header in headers:
        if not header or not str(header).strip():
            continue
        for field_key, _, _ in CANONICAL_FIELDS:
            score = _score_header(header, field_key)
            if score > 0:
                candidates.append((score, field_key, header))

    # Greedy assignment by highest score first so each header maps to at most one field
    candidates.sort(key=lambda item: item[0], reverse=True)
    used_headers: set[str] = set()
    for _, field_key, header in candidates:
        if mapping[field_key] is None and header not in used_headers:
            mapping[field_key] = header
            used_headers.add(header)

    return mapping


def _find_header_row(raw_rows: list[list[Any]]) -> int:
    """Locate the most likely header row index (0-based) within the first 10 rows."""
    scan_limit = min(len(raw_rows), 10)
    best_idx = 0
    best_score = -1

    for idx in range(scan_limit):
        row = raw_rows[idx]
        str_cells = [str(c).strip() for c in row if c is not None and str(c).strip()]
        if len(str_cells) < 2:
            continue
        mapping = detect_column_mapping(str_cells)
        matched_fields = sum(1 for v in mapping.values() if v is not None)
        required_bonus = (3 if mapping.get("name") else 0) + (3 if mapping.get("procurement_price") else 0)
        score = matched_fields * 10 + required_bonus * 10
        if score > best_score:
            best_score = score
            best_idx = idx

    return best_idx


def _make_unique_headers(row: list[Any]) -> list[str]:
    seen: dict[str, int] = {}
    headers: list[str] = []
    for col_idx, cell in enumerate(row):
        base = str(cell).strip() if cell is not None and str(cell).strip() else f"列{col_idx + 1}"
        if base in seen:
            seen[base] += 1
            headers.append(f"{base}_{seen[base]}")
        else:
            seen[base] = 1
            headers.append(base)
    return headers


def _read_raw_csv(path: Path) -> tuple[list[list[Any]], str]:
    last_error: Optional[Exception] = None
    for enc in _CSV_ENCODINGS:
        try:
            with path.open("r", encoding=enc, newline="") as f:
                first_lines = [f.readline() for _ in range(5)]
                f.seek(0)
                non_empty = next((ln for ln in first_lines if ln.strip()), "")
                if "\t" in non_empty and "," not in non_empty:
                    delimiter = "\t"
                elif ";" in non_empty and "," not in non_empty:
                    delimiter = ";"
                else:
                    delimiter = ","
                reader = csv.reader(f, delimiter=delimiter)
                rows = [list(r) for r in reader]
                return rows, enc
        except UnicodeDecodeError as exc:
            last_error = exc
            continue
    raise ValueError(f"无法识别CSV文件编码（已尝试 UTF-8/GBK/GB18030）: {path.name}") from last_error


def _read_raw_xlsx(path: Path, sheet_name: Optional[str] = None) -> tuple[list[list[Any]], list[str], str]:
    wb = load_workbook(filename=path, read_only=True, data_only=True)
    try:
        sheet_names = list(wb.sheetnames)
        if not sheet_names:
            raise ValueError(f"Excel文件不包含任何工作表: {path.name}")
        target_sheet = sheet_name if (sheet_name and sheet_name in sheet_names) else sheet_names[0]
        ws = wb[target_sheet]
        rows = [list(row) for row in ws.iter_rows(values_only=True)]
        return rows, sheet_names, target_sheet
    finally:
        wb.close()


def _read_tabular_raw(
    file_path: str | Path,
    sheet_name: Optional[str] = None,
) -> tuple[list[str], list[tuple[int, list[Any]]], int, list[str], str, str]:
    path = Path(file_path)
    if not path.exists():
        raise FileNotFoundError(f"文件不存在: {path}")

    suffix = path.suffix.lower()
    if suffix in (".xlsx", ".xlsm", ".xltx", ".xltm"):
        raw_rows, sheet_names, active_sheet = _read_raw_xlsx(path, sheet_name=sheet_name)
        encoding = "xlsx"
    elif suffix == ".csv":
        raw_rows, encoding = _read_raw_csv(path)
        sheet_names, active_sheet = [], ""
    else:
        raise ValueError(f"不支持的文件格式 '{suffix}'，请导入 .xlsx 或 .csv 文件。")

    # Trim completely empty trailing rows
    non_empty_rows = [r for r in raw_rows if any(c is not None and str(c).strip() != "" for c in r)]
    if not non_empty_rows:
        raise ValueError(f"文件内容为空: {path.name}")

    header_idx = _find_header_row(raw_rows)
    header_raw = raw_rows[header_idx]
    headers = _make_unique_headers(header_raw)

    data_rows: list[tuple[int, list[Any]]] = []
    for offset, row in enumerate(raw_rows[header_idx + 1 :], start=header_idx + 2):
        if not any(c is not None and str(c).strip() != "" for c in row):
            continue
        padded = list(row) + [None] * max(0, len(headers) - len(row))
        data_rows.append((offset, padded[: len(headers)]))

    return headers, data_rows, header_idx + 1, sheet_names, active_sheet, encoding


def inspect_tabular_file(
    file_path: str | Path,
    preview_rows: int = 5,
    sheet_name: Optional[str] = None,
) -> FilePreview:
    """Inspect an Excel/CSV file and return headers, sample rows, and auto-detected column mappings."""
    headers, data_rows, header_row_index, sheet_names, active_sheet, encoding = _read_tabular_raw(
        file_path, sheet_name=sheet_name
    )
    detected = detect_column_mapping(headers)
    return FilePreview(
        file_path=str(Path(file_path)),
        headers=headers,
        rows=[row for _, row in data_rows[:preview_rows]],
        total_rows=len(data_rows),
        detected_mapping=detected,
        sheet_names=sheet_names,
        active_sheet=active_sheet,
        header_row_index=header_row_index,
        encoding=encoding,
    )


def parse_number(value: Any, default: Optional[float] = None) -> Optional[float]:
    """Parse numeric values tolerating currency symbols, commas, spaces, and Chinese units."""
    if value is None:
        return default
    if isinstance(value, bool):
        return default
    if isinstance(value, (int, float)):
        num = float(value)
        if math.isnan(num) or math.isinf(num):
            return default
        return num

    text = str(value).strip()
    if not text or text in ("-", "--", "N/A", "n/a", "无", "暂无"):
        return default

    # Strip currency symbols, thousand separators, and trailing units like 元/台/个
    cleaned = re.sub(r"[¥￥$€,，\s]", "", text)
    cleaned = re.sub(r"(人民币|rmb|cny|usd|元/[a-zA-Z\u4e00-\u9fff]+|元)$", "", cleaned, flags=re.IGNORECASE)
    match = re.search(r"[-+]?\d+(?:\.\d+)?", cleaned)
    if not match:
        return default
    try:
        return float(match.group(0))
    except ValueError:
        return default


def _is_summary_row(raw_dict: dict[str, Any], name_val: str, sku_val: str) -> bool:
    check_targets = [name_val.strip().lower(), sku_val.strip().lower()]
    if raw_dict:
        first_vals = [str(v).strip().lower() for v in list(raw_dict.values())[:3] if v is not None]
        check_targets.extend(first_vals)
    for text in check_targets:
        if text in _SUMMARY_ROW_MARKERS:
            return True
    return False


def _clean_str(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    return str(val).strip()


def load_skus(
    file_path: str | Path,
    column_mapping: Optional[dict[str, Optional[str]]] = None,
    sheet_name: Optional[str] = None,
) -> list[SkuItem]:
    """Load procurement SKU line items from an Excel (.xlsx) or CSV file.

    Args:
        file_path: Path to `.xlsx` or `.csv`.
        column_mapping: Optional dict mapping canonical keys (sku_code, name, brand,
            spec, unit, quantity, procurement_price, supplier, remark) to header names.
            Any omitted keys fall back to auto-detection.
        sheet_name: Optional Excel worksheet name (defaults to first sheet).

    Returns:
        List of parsed `SkuItem` instances.
    """
    headers, data_rows, header_row_index, _, _, _ = _read_tabular_raw(file_path, sheet_name=sheet_name)
    detected = detect_column_mapping(headers)

    effective_mapping: dict[str, Optional[str]] = dict(detected)
    if column_mapping is not None:
        for key, _, _ in CANONICAL_FIELDS:
            if key in column_mapping:
                effective_mapping[key] = column_mapping[key] or None

    missing_required: list[str] = []
    for field_key, label, required in CANONICAL_FIELDS:
        if required and not effective_mapping.get(field_key):
            missing_required.append(label)
    if missing_required:
        raise ValueError(
            f"未能自动识别必填列：{', '.join(missing_required)}。请在列映射对话框中手动指定对应列。"
        )

    header_index_map = {h: i for i, h in enumerate(headers)}
    for field_key, mapped_header in effective_mapping.items():
        if mapped_header and mapped_header not in header_index_map:
            raise ValueError(f"列映射配置错误：字段 '{field_key}' 指向的列 '{mapped_header}' 不存在于文件中。")

    def _get(row: list[Any], field_key: str) -> Any:
        col_name = effective_mapping.get(field_key)
        if not col_name:
            return None
        return row[header_index_map[col_name]]

    items: list[SkuItem] = []
    seq_counter = 0
    for orig_row_num, row in data_rows:
        raw_row = {headers[i]: row[i] for i in range(len(headers))}
        name = _clean_str(_get(row, "name"))
        sku_code = _clean_str(_get(row, "sku_code"))

        if _is_summary_row(raw_row, name, sku_code):
            continue
        if not name:
            continue

        price = parse_number(_get(row, "procurement_price"), default=None)
        if price is None or price < 0:
            # Skip non-data footer notes where price is missing/invalid
            continue

        quantity = parse_number(_get(row, "quantity"), default=1.0)
        if quantity is None or quantity <= 0:
            quantity = 1.0

        seq_counter += 1
        if not sku_code:
            sku_code = f"SKU-{seq_counter:03d}"

        items.append(
            SkuItem(
                row_index=orig_row_num,
                sku_code=sku_code,
                name=name,
                brand=_clean_str(_get(row, "brand")),
                spec=_clean_str(_get(row, "spec")),
                unit=_clean_str(_get(row, "unit")) or "件",
                quantity=quantity,
                procurement_price=round(price, 2),
                supplier=_clean_str(_get(row, "supplier")),
                remark=_clean_str(_get(row, "remark")),
                raw_row=raw_row,
            )
        )

    if not items:
        raise ValueError("未解析到任何有效的采购SKU数据，请检查商品名称和采购单价列内容。")

    return items
