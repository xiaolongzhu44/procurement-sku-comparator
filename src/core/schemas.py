"""Core data schemas for 采购SKU价格合理性比价系统.

Pure Python standard library dataclasses (no pandas/numpy) to keep
packaged Windows executables lightweight and fast to start.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime
from enum import Enum
from typing import Any, Literal, Optional


def _now_str() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


class ReasonablenessLevel(str, Enum):
    """Price reasonableness classification levels."""

    ADVANTAGE = "价格优势"
    REASONABLE = "价格合理"
    SLIGHTLY_HIGH = "略高于市场价"
    TOO_HIGH = "价格偏高需说明"
    ABNORMALLY_LOW = "价格异常偏低需核验"
    INSUFFICIENT_DATA = "市场样本不足待核验"

    @property
    def is_passing(self) -> bool:
        """Return True if the price is considered reasonable or advantageous."""
        return self in (ReasonablenessLevel.ADVANTAGE, ReasonablenessLevel.REASONABLE)

    @property
    def color_hex(self) -> str:
        """Recommended background hex color (without #) for reports/UI."""
        mapping = {
            ReasonablenessLevel.ADVANTAGE: "D9F2E6",
            ReasonablenessLevel.REASONABLE: "E6F4EA",
            ReasonablenessLevel.SLIGHTLY_HIGH: "FFF4CE",
            ReasonablenessLevel.TOO_HIGH: "FDE7E9",
            ReasonablenessLevel.ABNORMALLY_LOW: "E8EAF6",
            ReasonablenessLevel.INSUFFICIENT_DATA: "F1F3F4",
        }
        return mapping[self]

    @property
    def text_color_hex(self) -> str:
        """Recommended foreground hex color (without #) for reports/UI."""
        mapping = {
            ReasonablenessLevel.ADVANTAGE: "0F5132",
            ReasonablenessLevel.REASONABLE: "1E7E34",
            ReasonablenessLevel.SLIGHTLY_HIGH: "856404",
            ReasonablenessLevel.TOO_HIGH: "B02A37",
            ReasonablenessLevel.ABNORMALLY_LOW: "3949AB",
            ReasonablenessLevel.INSUFFICIENT_DATA: "5F6368",
        }
        return mapping[self]


@dataclass
class SkuItem:
    """Single SKU procurement line item parsed from Excel/CSV."""

    row_index: int
    sku_code: str
    name: str
    brand: str = ""
    spec: str = ""
    unit: str = ""
    quantity: float = 1.0
    procurement_price: float = 0.0
    supplier: str = ""
    remark: str = ""
    raw_row: dict[str, Any] = field(default_factory=dict)

    @property
    def model(self) -> str:
        """Alias for spec/model."""
        return self.spec

    @property
    def total_amount(self) -> float:
        """Total procurement amount for this SKU line."""
        return round(self.procurement_price * self.quantity, 2)

    def search_keywords(self) -> str:
        """Build deduplicated search query combining brand, name, and spec."""
        parts: list[str] = []
        brand = self.brand.strip()
        name = self.name.strip()
        spec = self.spec.strip()
        if brand and brand.lower() not in name.lower():
            parts.append(brand)
        if name:
            parts.append(name)
        if spec and spec.lower() not in name.lower():
            parts.append(spec)
        return " ".join(parts).strip()


@dataclass
class MarketSample:
    """Single market price sample collected from an e-commerce platform or manual entry."""

    platform: str
    title: str
    price: float
    url: str = ""
    shop_name: str = ""
    fetched_at: str = field(default_factory=_now_str)
    relevance_score: float = 1.0
    is_outlier: bool = False
    excluded_by_user: bool = False
    note: str = ""

    @property
    def is_valid(self) -> bool:
        """Whether this sample is currently active and valid for benchmark calculation."""
        return (not self.excluded_by_user) and (not self.is_outlier) and self.price > 0


@dataclass
class AnalysisConfig:
    """Configuration for price reasonableness evaluation and outlier filtering."""

    reasonable_upper_pct: float = 0.05
    warning_upper_pct: float = 0.15
    low_price_alert_pct: float = -0.40
    advantage_upper_pct: float = -0.05
    min_samples_required: int = 2
    benchmark_mode: Literal["median", "mean", "min"] = "median"
    enable_iqr_filter: bool = True
    min_relevance_score: float = 0.25


@dataclass
class ComparisonResult:
    """Complete price comparison analysis result for a single SKU."""

    sku: SkuItem
    samples: list[MarketSample] = field(default_factory=list)
    valid_sample_count: int = 0
    market_min: Optional[float] = None
    market_median: Optional[float] = None
    market_mean: Optional[float] = None
    market_max: Optional[float] = None
    benchmark_price: Optional[float] = None
    deviation_amount: Optional[float] = None
    deviation_pct: Optional[float] = None
    total_procurement_amount: float = 0.0
    total_benchmark_amount: Optional[float] = None
    savings_amount: Optional[float] = None
    level: ReasonablenessLevel = ReasonablenessLevel.INSUFFICIENT_DATA
    auto_explanation: str = ""
    user_explanation: str = ""
    crawl_status: str = "pending"
    crawl_errors: list[str] = field(default_factory=list)

    @property
    def effective_explanation(self) -> str:
        """Return user explanation if provided, otherwise the auto-generated explanation."""
        return self.user_explanation.strip() if self.user_explanation.strip() else self.auto_explanation


@dataclass
class SummaryMetrics:
    """Aggregate procurement price reasonableness statistics across all SKUs."""

    total_skus: int = 0
    reasonable_count: int = 0
    advantage_count: int = 0
    slightly_high_count: int = 0
    too_high_count: int = 0
    abnormally_low_count: int = 0
    insufficient_count: int = 0
    reasonable_rate: float = 0.0
    total_procurement_amount: float = 0.0
    total_benchmark_amount: float = 0.0
    total_savings_amount: float = 0.0
    savings_rate: float = 0.0
    overall_conclusion: str = ""
    generated_at: str = field(default_factory=_now_str)

    @property
    def passing_count(self) -> int:
        """Total SKUs rated ADVANTAGE or REASONABLE."""
        return self.advantage_count + self.reasonable_count

    @property
    def evaluated_count(self) -> int:
        """Total SKUs with sufficient market samples."""
        return self.total_skus - self.insufficient_count


@dataclass
class ReportMetadata:
    """Optional metadata for exported Excel/Word audit reports."""

    project_name: str = "采购项目SKU价格合理性比价分析"
    department: str = "采购部"
    preparer: str = ""
    reviewer: str = ""
    approver: str = ""
    report_date: str = field(default_factory=lambda: datetime.now().strftime("%Y-%m-%d"))
    data_source_desc: str = "公开电商平台实时采集及市场询价核验"
