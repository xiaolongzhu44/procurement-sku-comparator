"""Realistic Chinese corporate procurement sample data generator."""

from __future__ import annotations

from pathlib import Path
from typing import Optional

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .analyzer import analyze_item
from .schemas import AnalysisConfig, ComparisonResult, MarketSample, SkuItem

# 10 realistic corporate procurement SKUs covering 办公耗材 / IT设备 / MRO工业品
SAMPLE_PROCUREMENT_ROWS: list[dict[str, object]] = [
    {
        "sku_code": "SKU-2026-001",
        "name": "得力佳铂A4复印纸70g 500张/包 8包/箱",
        "brand": "得力",
        "spec": "70g A4 8包/箱",
        "unit": "箱",
        "quantity": 30,
        "procurement_price": 142.00,
        "supplier": "华东办公耗材集采有限公司",
        "remark": "行政部季度常备耗材",
    },
    {
        "sku_code": "SKU-2026-002",
        "name": "罗技M330静音无线鼠标",
        "brand": "罗技",
        "spec": "M330 黑色 2.4G",
        "unit": "个",
        "quantity": 25,
        "procurement_price": 85.00,
        "supplier": "盛世数码企业购",
        "remark": "新员工入职标配",
    },
    {
        "sku_code": "SKU-2026-003",
        "name": "联想ThinkPad E14 14英寸商务笔记本电脑",
        "brand": "联想",
        "spec": "i5-13420H 16G 512G",
        "unit": "台",
        "quantity": 5,
        "procurement_price": 4850.00,
        "supplier": "联想政企金牌代理商",
        "remark": "研发及业务岗位扩容",
    },
    {
        "sku_code": "SKU-2026-004",
        "name": "惠普CF283A黑色原装硒鼓",
        "brand": "惠普",
        "spec": "CF283A (83A)",
        "unit": "支",
        "quantity": 12,
        "procurement_price": 438.00,
        "supplier": "宏达打印耗材商贸",
        "remark": "财务部激光打印机专用",
    },
    {
        "sku_code": "SKU-2026-005",
        "name": "公牛新国标插线板 6位分控 3米",
        "brand": "公牛",
        "spec": "GN-B6060 3米",
        "unit": "个",
        "quantity": 40,
        "procurement_price": 45.00,
        "supplier": "公牛华南渠道分销中心",
        "remark": "工位改造电源配件",
    },
    {
        "sku_code": "SKU-2026-006",
        "name": "3M 9501+ KN95防护口罩 50只/盒",
        "brand": "3M",
        "spec": "9501+ 耳带式 50只/盒",
        "unit": "盒",
        "quantity": 60,
        "procurement_price": 72.00,
        "supplier": "震坤行工业品供应",
        "remark": "车间劳保防护物资",
    },
    {
        "sku_code": "SKU-2026-007",
        "name": "戴尔U2723QE 27英寸4K Type-C显示器",
        "brand": "戴尔",
        "spec": "U2723QE 27英寸4K IPS",
        "unit": "台",
        "quantity": 4,
        "procurement_price": 3980.00,
        "supplier": "创智商用IT服务有限公司",
        "remark": "设计团队显示器升级",
    },
    {
        "sku_code": "SKU-2026-008",
        "name": "世达9件套加长球头内六角扳手组套",
        "brand": "世达",
        "spec": "09107 公制加长",
        "unit": "套",
        "quantity": 15,
        "procurement_price": 64.00,
        "supplier": "固安捷MRO工业超市",
        "remark": "设备维修班组工具",
    },
    {
        "sku_code": "SKU-2026-009",
        "name": "博世GSR120-LI 12V锂电充电式手电钻",
        "brand": "博世",
        "spec": "GSR120-LI 双电塑盒装",
        "unit": "套",
        "quantity": 6,
        "procurement_price": 395.00,
        "supplier": "博世授权工业品经销商",
        "remark": "工程维保常备电动工具",
    },
    {
        "sku_code": "SKU-2026-010",
        "name": "晨光K35 0.5mm按动中性笔黑色 12支/盒",
        "brand": "晨光",
        "spec": "K35 0.5mm 黑色 12支/盒",
        "unit": "盒",
        "quantity": 50,
        "procurement_price": 26.50,
        "supplier": "华东办公耗材集采有限公司",
        "remark": "日常办公文具补货",
    },
]

_SAMPLE_HEADERS = [
    ("SKU编码", "sku_code", 16),
    ("商品名称", "name", 36),
    ("品牌", "brand", 12),
    ("规格型号", "spec", 24),
    ("单位", "unit", 8),
    ("采购数量", "quantity", 11),
    ("采购单价(元)", "procurement_price", 15),
    ("供应商", "supplier", 26),
    ("备注", "remark", 22),
]


def get_sample_skus() -> list[SkuItem]:
    """Return sample procurement SKUs directly as SkuItem objects."""
    skus: list[SkuItem] = []
    for idx, row in enumerate(SAMPLE_PROCUREMENT_ROWS, start=2):
        skus.append(
            SkuItem(
                row_index=idx,
                sku_code=str(row["sku_code"]),
                name=str(row["name"]),
                brand=str(row["brand"]),
                spec=str(row["spec"]),
                unit=str(row["unit"]),
                quantity=float(row["quantity"]),
                procurement_price=float(row["procurement_price"]),
                supplier=str(row["supplier"]),
                remark=str(row["remark"]),
                raw_row=dict(row),
            )
        )
    return skus


def create_sample_excel(output_path: str | Path) -> Path:
    """Create a realistic, cleanly formatted Chinese procurement sample Excel workbook."""
    path = Path(output_path)
    path.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "采购SKU清单"

    header_font = Font(name="微软雅黑", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    data_font = Font(name="微软雅黑", size=10, color="222222")
    zebra_fill = PatternFill(start_color="F5F8FC", end_color="F5F8FC", fill_type="solid")
    thin_side = Side(style="thin", color="D0D7DE")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    # Header row
    ws.row_dimensions[1].height = 28
    for col_idx, (title, _, width) in enumerate(_SAMPLE_HEADERS, start=1):
        cell = ws.cell(row=1, column=col_idx, value=title)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    # Data rows
    for row_offset, row_data in enumerate(SAMPLE_PROCUREMENT_ROWS, start=2):
        ws.row_dimensions[row_offset].height = 22
        is_zebra = row_offset % 2 == 1
        for col_idx, (_, key, _) in enumerate(_SAMPLE_HEADERS, start=1):
            val = row_data[key]
            cell = ws.cell(row=row_offset, column=col_idx, value=val)
            cell.font = data_font
            cell.border = border
            if is_zebra:
                cell.fill = zebra_fill

            if key == "procurement_price":
                cell.number_format = "¥#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif key == "quantity":
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif key in ("sku_code", "brand", "unit"):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(_SAMPLE_HEADERS))}{len(SAMPLE_PROCUREMENT_ROWS) + 1}"
    wb.save(path)
    return path


def create_demo_comparison_results(config: Optional[AnalysisConfig] = None) -> list[ComparisonResult]:
    """Generate realistic offline demo ComparisonResult objects for preview/testing."""
    demo_market_prices: dict[str, list[tuple[str, str, float, str]]] = {
        "SKU-2026-001": [
            ("京东", "得力佳铂A4打印纸70g 500张/包 8包整箱", 159.0, "https://item.jd.com/100011223344.html"),
            ("苏宁易购", "得力(deli) 佳铂70g A4复印纸 8包/箱", 155.0, "https://product.suning.com/0000000000/123456.html"),
            ("1688", "得力70g A4复印纸整箱8包办公用纸批发", 149.0, "https://detail.1688.com/offer/66001122.html"),
            ("天猫", "得力官方旗舰店 佳铂A4纸70g 8包/箱", 162.0, "https://detail.tmall.com/item.htm?id=55001122"),
        ],
        "SKU-2026-002": [
            ("京东", "罗技（Logitech）M330 静音无线鼠标 黑色", 99.0, "https://item.jd.com/100022334455.html"),
            ("天猫", "罗技官方旗舰店 M330无线静音鼠标", 105.0, "https://detail.tmall.com/item.htm?id=55002233"),
            ("苏宁易购", "罗技M330无线鼠标 黑色 办公静音", 98.0, "https://product.suning.com/0000000000/223456.html"),
        ],
        "SKU-2026-003": [
            ("京东", "联想ThinkPad E14 i5-13420H 16G 512G 14英寸", 4899.0, "https://item.jd.com/100033445566.html"),
            ("天猫", "ThinkPad官方旗舰店 E14 酷睿i5 16G 512G", 4949.0, "https://detail.tmall.com/item.htm?id=55003344"),
            ("苏宁易购", "联想ThinkPad E14 14英寸轻薄商务本", 4799.0, "https://product.suning.com/0000000000/323456.html"),
        ],
        "SKU-2026-004": [
            ("京东", "惠普（HP）CF283A 83A 黑色原装硒鼓", 399.0, "https://item.jd.com/100044556677.html"),
            ("天猫", "惠普官方旗舰店 83A原装碳粉盒 CF283A", 405.0, "https://detail.tmall.com/item.htm?id=55004455"),
            ("苏宁易购", "HP惠普 CF283A 原装硒鼓黑色", 389.0, "https://product.suning.com/0000000000/423456.html"),
            ("1688", "惠普83A通用兼容硒鼓（非原装）", 48.0, "https://detail.1688.com/offer/66004455.html"),
        ],
        "SKU-2026-005": [
            ("京东", "公牛（BULL）新国标插线板 6位分控 3米 GN-B6060", 46.9, "https://item.jd.com/100055667788.html"),
            ("天猫", "公牛官方旗舰店 插排6位3米 GN-B6060", 48.0, "https://detail.tmall.com/item.htm?id=55005566"),
            ("苏宁易购", "公牛GN-B6060 6位3米分控插座", 44.5, "https://product.suning.com/0000000000/523456.html"),
        ],
        "SKU-2026-006": [
            ("京东", "3M 9501+ KN95防颗粒物口罩 耳带式 50只/盒", 85.0, "https://item.jd.com/100066778899.html"),
            ("天猫", "3M官方旗舰店 9501+ KN95口罩 50只盒装", 89.0, "https://detail.tmall.com/item.htm?id=55006677"),
            ("1688", "3M 9501+ KN95口罩50只/盒 工业防尘批发", 79.0, "https://detail.1688.com/offer/66006677.html"),
        ],
        "SKU-2026-007": [
            ("京东", "戴尔（DELL）U2723QE 27英寸4K Type-C 90W显示器", 3399.0, "https://item.jd.com/100077889900.html"),
            ("天猫", "戴尔官方旗舰店 U2723QE 27英寸4K显示器", 3449.0, "https://detail.tmall.com/item.htm?id=55007788"),
            ("苏宁易购", "DELL戴尔 U2723QE 27英寸4K IPS黑技术显示器", 3299.0, "https://product.suning.com/0000000000/723456.html"),
        ],
        "SKU-2026-008": [
            ("京东", "世达（SATA）09107 9件套加长球头内六角扳手", 65.0, "https://item.jd.com/100088990011.html"),
            ("天猫", "世达工具旗舰店 09107 公制加长内六角扳手", 68.0, "https://detail.tmall.com/item.htm?id=55008899"),
            ("1688", "世达09107 9件套球头内六角扳手组套", 62.0, "https://detail.1688.com/offer/66008899.html"),
        ],
        "SKU-2026-009": [
            ("京东", "博世（BOSCH）GSR120-LI 12V锂电充电手电钻双电", 439.0, "https://item.jd.com/100099001122.html"),
            ("天猫", "博世电动工具旗舰店 GSR120-LI 双电塑盒装", 449.0, "https://detail.tmall.com/item.htm?id=55009900"),
            ("苏宁易购", "博世GSR120-LI 12V锂电钻双电装", 425.0, "https://product.suning.com/0000000000/923456.html"),
        ],
        "SKU-2026-010": [
            ("京东", "晨光（M&G）K35 0.5mm按动中性笔黑色 12支/盒", 27.5, "https://item.jd.com/100010101010.html"),
            ("天猫", "晨光官方旗舰店 K35按动中性笔12支盒装", 28.0, "https://detail.tmall.com/item.htm?id=55001010"),
            ("1688", "晨光K35黑色0.5mm中性笔12支/盒办公文具", 25.5, "https://detail.1688.com/offer/66001010.html"),
        ],
    }

    results: list[ComparisonResult] = []
    for sku in get_sample_skus():
        raw_samples = demo_market_prices.get(sku.sku_code, [])
        samples = [
            MarketSample(platform=p, title=t, price=price, url=url, shop_name=f"{p}参考店铺", relevance_score=0.92)
            for p, t, price, url in raw_samples
        ]
        res = analyze_item(sku, samples, config=config)
        res.crawl_status = "success"
        results.append(res)
    return results
