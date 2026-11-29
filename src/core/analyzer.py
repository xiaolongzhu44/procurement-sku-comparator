"""Price reasonableness analyzer with IQR outlier removal and Chinese audit narratives."""

from __future__ import annotations

import statistics
from typing import Iterable, Optional

from .schemas import (
    AnalysisConfig,
    ComparisonResult,
    MarketSample,
    ReasonablenessLevel,
    SkuItem,
    SummaryMetrics,
)

_BENCHMARK_LABELS = {
    "median": "市场中位价",
    "mean": "市场均价",
    "min": "市场最低价",
}

_SYSTEM_NOTE_PREFIX = "[系统剔除]"


def _percentile(sorted_values: list[float], pct: float) -> float:
    """Linear-interpolated percentile (0-100) matching standard statistical convention."""
    n = len(sorted_values)
    if n == 0:
        raise ValueError("Cannot compute percentile of empty list")
    if n == 1:
        return sorted_values[0]
    pos = (pct / 100.0) * (n - 1)
    lower = int(pos)
    upper = min(lower + 1, n - 1)
    weight = pos - lower
    return sorted_values[lower] * (1.0 - weight) + sorted_values[upper] * weight


def _strip_system_note(note: str) -> str:
    if not note:
        return ""
    parts = [p.strip() for p in note.split(";") if p.strip() and not p.strip().startswith(_SYSTEM_NOTE_PREFIX)]
    return "; ".join(parts)


def _append_system_note(sample: MarketSample, reason: str) -> None:
    base = _strip_system_note(sample.note)
    tag = f"{_SYSTEM_NOTE_PREFIX}{reason}"
    sample.note = f"{base}; {tag}" if base else tag


def _select_benchmark(
    mode: str,
    market_min: float,
    market_median: float,
    market_mean: float,
) -> float:
    if mode == "mean":
        return market_mean
    if mode == "min":
        return market_min
    return market_median


def _build_item_explanation(
    sku: SkuItem,
    level: ReasonablenessLevel,
    valid_count: int,
    outlier_count: int,
    excluded_count: int,
    market_min: Optional[float],
    market_max: Optional[float],
    benchmark_price: Optional[float],
    deviation_pct: Optional[float],
    savings_amount: Optional[float],
    config: AnalysisConfig,
) -> str:
    benchmark_label = _BENCHMARK_LABELS.get(config.benchmark_mode, "市场中位价")

    if level == ReasonablenessLevel.INSUFFICIENT_DATA:
        extra = ""
        if valid_count == 1 and market_min is not None:
            extra = f"当前仅采集到1条有效参考价（¥{market_min:,.2f}），低于最低样本数要求（{config.min_samples_required}条）。"
        else:
            extra = f"当前有效市场参考样本为0条（最低要求{config.min_samples_required}条）。"
        return (
            f"{extra}暂无法形成可靠市场基准价，建议通过补充电商链接、线下供应商询价单"
            f"或历史中标价进行人工核验。"
        )

    assert benchmark_price is not None and deviation_pct is not None
    assert market_min is not None and market_max is not None

    filter_parts: list[str] = []
    if outlier_count > 0:
        filter_parts.append(f"自动剔除异常/低相关样本{outlier_count}条")
    if excluded_count > 0:
        filter_parts.append(f"人工剔除{excluded_count}条")
    filter_note = f"（{'，'.join(filter_parts)}）" if filter_parts else ""

    abs_pct = abs(deviation_pct) * 100.0
    if abs(deviation_pct) < 0.0005:
        cmp_phrase = f"与{benchmark_label}（¥{benchmark_price:,.2f}）基本持平"
    elif deviation_pct < 0:
        cmp_phrase = f"较{benchmark_label}（¥{benchmark_price:,.2f}）低{abs_pct:.2f}%"
    else:
        cmp_phrase = f"较{benchmark_label}（¥{benchmark_price:,.2f}）高{abs_pct:.2f}%"

    savings_phrase = ""
    if savings_amount is not None and abs(savings_amount) >= 0.01:
        if savings_amount > 0:
            savings_phrase = f"，按采购数量{sku.quantity:g}{sku.unit or '件'}测算，预计节约采购资金¥{savings_amount:,.2f}"
        else:
            savings_phrase = f"，按采购数量{sku.quantity:g}{sku.unit or '件'}测算，高于市场基准金额¥{abs(savings_amount):,.2f}"

    base_fact = (
        f"共采纳有效市场样本{valid_count}条{filter_note}，市场价格区间¥{market_min:,.2f}~¥{market_max:,.2f}。"
        f"本次采购单价¥{sku.procurement_price:,.2f}，{cmp_phrase}{savings_phrase}。"
    )

    if level == ReasonablenessLevel.ADVANTAGE:
        verdict = "采购价格具有明显市场竞争优势，价格合理性充分。"
    elif level == ReasonablenessLevel.REASONABLE:
        upper_pct = config.reasonable_upper_pct * 100.0
        verdict = f"采购价格处于市场合理区间（基准价上浮{upper_pct:g}%以内），价格具备合理性。"
    elif level == ReasonablenessLevel.SLIGHTLY_HIGH:
        verdict = "采购价格略高于公开市场基准，建议核实含税账期、送货上门、售后质保等附加商务条款并作简要说明。"
    elif level == ReasonablenessLevel.TOO_HIGH:
        verdict = "采购价格显著高于市场参考基准，建议重新议价或补充原厂授权、定制规格、加急交付等专项合理性说明。"
    elif level == ReasonablenessLevel.ABNORMALLY_LOW:
        verdict = "采购单价异常低于市场基准，请重点核验商品规格型号、包装单位（如单件与整箱差异）及正品资质，防范低价误配风险。"
    else:
        verdict = "请结合市场行情进一步核验。"

    return base_fact + verdict


def analyze_item(
    sku: SkuItem,
    samples: list[MarketSample],
    config: Optional[AnalysisConfig] = None,
) -> ComparisonResult:
    """Analyze a single SKU against its collected market price samples.

    Applies user exclusions, low-relevance filtering, and IQR outlier removal
    (when >= 4 active samples), computes benchmark & deviation metrics, assigns
    a `ReasonablenessLevel`, and generates a formal Chinese audit explanation.
    """
    cfg = config or AnalysisConfig()

    # Reset previous auto-outlier flags and system notes before recomputing
    for sample in samples:
        sample.is_outlier = False
        sample.note = _strip_system_note(sample.note)

    excluded_count = 0
    outlier_count = 0
    candidates: list[MarketSample] = []

    for sample in samples:
        if sample.excluded_by_user:
            excluded_count += 1
            continue
        if sample.price <= 0:
            sample.is_outlier = True
            _append_system_note(sample, "无效价格")
            outlier_count += 1
            continue
        if sample.relevance_score < cfg.min_relevance_score:
            sample.is_outlier = True
            _append_system_note(sample, f"相关性偏低({sample.relevance_score:.2f})")
            outlier_count += 1
            continue
        candidates.append(sample)

    # IQR outlier filtering when enabled and >= 4 active samples
    if cfg.enable_iqr_filter and len(candidates) >= 4:
        sorted_prices = sorted(s.price for s in candidates)
        q1 = _percentile(sorted_prices, 25.0)
        q3 = _percentile(sorted_prices, 75.0)
        iqr = q3 - q1
        med = statistics.median(sorted_prices)

        if iqr > 0:
            lower_fence = q1 - 1.5 * iqr
            upper_fence = q3 + 1.5 * iqr
        else:
            # Handle zero-IQR clusters (e.g., [100, 100, 100, 10]) via median band
            lower_fence = med * 0.5
            upper_fence = med * 1.5

        remaining: list[MarketSample] = []
        for sample in candidates:
            if sample.price < lower_fence or sample.price > upper_fence:
                sample.is_outlier = True
                _append_system_note(sample, "IQR离群值")
                outlier_count += 1
            else:
                remaining.append(sample)

        # Safety net: only adopt filtered list if at least one sample survives
        if remaining:
            valid_samples = remaining
        else:
            for sample in candidates:
                sample.is_outlier = False
                sample.note = _strip_system_note(sample.note)
            valid_samples = candidates
    else:
        valid_samples = candidates

    valid_count = len(valid_samples)
    total_procurement = round(sku.procurement_price * sku.quantity, 2)

    market_min: Optional[float] = None
    market_median: Optional[float] = None
    market_mean: Optional[float] = None
    market_max: Optional[float] = None
    benchmark_price: Optional[float] = None
    deviation_amount: Optional[float] = None
    deviation_pct: Optional[float] = None
    total_benchmark: Optional[float] = None
    savings_amount: Optional[float] = None

    if valid_count > 0:
        valid_prices = [s.price for s in valid_samples]
        market_min = round(min(valid_prices), 2)
        market_median = round(statistics.median(valid_prices), 2)
        market_mean = round(statistics.fmean(valid_prices), 2)
        market_max = round(max(valid_prices), 2)

    if valid_count < cfg.min_samples_required or market_median is None:
        level = ReasonablenessLevel.INSUFFICIENT_DATA
    else:
        assert market_min is not None and market_mean is not None
        benchmark_price = round(_select_benchmark(cfg.benchmark_mode, market_min, market_median, market_mean), 2)
        if benchmark_price <= 0:
            level = ReasonablenessLevel.INSUFFICIENT_DATA
            benchmark_price = None
        else:
            deviation_amount = round(sku.procurement_price - benchmark_price, 2)
            deviation_pct = round((sku.procurement_price - benchmark_price) / benchmark_price, 6)
            total_benchmark = round(benchmark_price * sku.quantity, 2)
            savings_amount = round(total_benchmark - total_procurement, 2)

            if deviation_pct <= cfg.low_price_alert_pct:
                level = ReasonablenessLevel.ABNORMALLY_LOW
            elif deviation_pct <= cfg.advantage_upper_pct:
                level = ReasonablenessLevel.ADVANTAGE
            elif deviation_pct <= cfg.reasonable_upper_pct:
                level = ReasonablenessLevel.REASONABLE
            elif deviation_pct <= cfg.warning_upper_pct:
                level = ReasonablenessLevel.SLIGHTLY_HIGH
            else:
                level = ReasonablenessLevel.TOO_HIGH

    outlier_count = sum(1 for s in samples if not s.excluded_by_user and s.is_outlier)
    auto_explanation = _build_item_explanation(
        sku=sku,
        level=level,
        valid_count=valid_count,
        outlier_count=outlier_count,
        excluded_count=excluded_count,
        market_min=market_min,
        market_max=market_max,
        benchmark_price=benchmark_price,
        deviation_pct=deviation_pct,
        savings_amount=savings_amount,
        config=cfg,
    )

    return ComparisonResult(
        sku=sku,
        samples=samples,
        valid_sample_count=valid_count,
        market_min=market_min,
        market_median=market_median,
        market_mean=market_mean,
        market_max=market_max,
        benchmark_price=benchmark_price,
        deviation_amount=deviation_amount,
        deviation_pct=deviation_pct,
        total_procurement_amount=total_procurement,
        total_benchmark_amount=total_benchmark,
        savings_amount=savings_amount,
        level=level,
        auto_explanation=auto_explanation,
    )


def reanalyze_result(
    result: ComparisonResult,
    config: Optional[AnalysisConfig] = None,
) -> ComparisonResult:
    """Recompute a ComparisonResult after sample toggles or config changes, preserving user edits & crawl metadata."""
    updated = analyze_item(result.sku, result.samples, config=config)
    updated.user_explanation = result.user_explanation
    updated.crawl_status = result.crawl_status
    updated.crawl_errors = list(result.crawl_errors)
    return updated


def summarize_results(
    results: Iterable[ComparisonResult],
    config: Optional[AnalysisConfig] = None,
) -> SummaryMetrics:
    """Compute portfolio-wide KPIs and an executive Chinese reasonableness conclusion."""
    cfg = config or AnalysisConfig()
    items = list(results)
    total_skus = len(items)

    counts = {level: 0 for level in ReasonablenessLevel}
    total_procurement = 0.0
    total_benchmark = 0.0
    total_savings = 0.0
    evaluated_procurement = 0.0

    for res in items:
        counts[res.level] += 1
        total_procurement += res.total_procurement_amount
        if res.total_benchmark_amount is not None and res.savings_amount is not None:
            total_benchmark += res.total_benchmark_amount
            total_savings += res.savings_amount
            evaluated_procurement += res.total_procurement_amount

    total_procurement = round(total_procurement, 2)
    total_benchmark = round(total_benchmark, 2)
    total_savings = round(total_savings, 2)

    advantage_count = counts[ReasonablenessLevel.ADVANTAGE]
    reasonable_count = counts[ReasonablenessLevel.REASONABLE]
    slightly_high_count = counts[ReasonablenessLevel.SLIGHTLY_HIGH]
    too_high_count = counts[ReasonablenessLevel.TOO_HIGH]
    abnormally_low_count = counts[ReasonablenessLevel.ABNORMALLY_LOW]
    insufficient_count = counts[ReasonablenessLevel.INSUFFICIENT_DATA]

    passing_count = advantage_count + reasonable_count
    reasonable_rate = round(passing_count / total_skus, 6) if total_skus > 0 else 0.0
    savings_rate = round(total_savings / total_benchmark, 6) if total_benchmark > 0 else 0.0

    overall_conclusion = _build_overall_conclusion(
        total_skus=total_skus,
        advantage_count=advantage_count,
        reasonable_count=reasonable_count,
        slightly_high_count=slightly_high_count,
        too_high_count=too_high_count,
        abnormally_low_count=abnormally_low_count,
        insufficient_count=insufficient_count,
        reasonable_rate=reasonable_rate,
        total_procurement=total_procurement,
        total_benchmark=total_benchmark,
        total_savings=total_savings,
        savings_rate=savings_rate,
        evaluated_procurement=round(evaluated_procurement, 2),
        config=cfg,
    )

    return SummaryMetrics(
        total_skus=total_skus,
        reasonable_count=reasonable_count,
        advantage_count=advantage_count,
        slightly_high_count=slightly_high_count,
        too_high_count=too_high_count,
        abnormally_low_count=abnormally_low_count,
        insufficient_count=insufficient_count,
        reasonable_rate=reasonable_rate,
        total_procurement_amount=total_procurement,
        total_benchmark_amount=total_benchmark,
        total_savings_amount=total_savings,
        savings_rate=savings_rate,
        overall_conclusion=overall_conclusion,
    )


def _build_overall_conclusion(
    total_skus: int,
    advantage_count: int,
    reasonable_count: int,
    slightly_high_count: int,
    too_high_count: int,
    abnormally_low_count: int,
    insufficient_count: int,
    reasonable_rate: float,
    total_procurement: float,
    total_benchmark: float,
    total_savings: float,
    savings_rate: float,
    evaluated_procurement: float,
    config: AnalysisConfig,
) -> str:
    if total_skus == 0:
        return "当前尚未导入任何采购SKU数据，暂无价格合理性分析结论。"

    evaluated_count = total_skus - insufficient_count
    passing_count = advantage_count + reasonable_count
    benchmark_label = _BENCHMARK_LABELS.get(config.benchmark_mode, "市场中位价")

    if evaluated_count == 0:
        return (
            f"本次共纳入{total_skus}项采购SKU，采购总金额¥{total_procurement:,.2f}。"
            f"目前所有SKU均缺乏足够的有效市场样本，请先执行联网比价或手动补充市场参考价后再出具合理性结论。"
        )

    parts: list[str] = [
        f"本次共对{total_skus}项采购SKU开展市场价格合理性比对（以{benchmark_label}为基准，完成有效比对{evaluated_count}项），"
        f"采购总金额¥{total_procurement:,.2f}。"
    ]

    if total_benchmark > 0:
        if total_savings >= 0:
            parts.append(
                f"已完成比对SKU的采购金额为¥{evaluated_procurement:,.2f}，对应市场基准总金额¥{total_benchmark:,.2f}，"
                f"综合节约采购资金¥{total_savings:,.2f}，综合节资率{savings_rate * 100:.2f}%。"
            )
        else:
            parts.append(
                f"已完成比对SKU的采购金额为¥{evaluated_procurement:,.2f}，对应市场基准总金额¥{total_benchmark:,.2f}，"
                f"整体高于市场基准¥{abs(total_savings):,.2f}（偏高{abs(savings_rate) * 100:.2f}%）。"
            )

    parts.append(
        f"从单项分布看，具备价格优势{advantage_count}项、价格合理{reasonable_count}项，"
        f"合计{passing_count}项符合合理性要求（合理率{reasonable_rate * 100:.1f}%）。"
    )

    attention: list[str] = []
    if slightly_high_count > 0:
        attention.append(f"略高于市场价{slightly_high_count}项")
    if too_high_count > 0:
        attention.append(f"价格偏高需专项说明{too_high_count}项")
    if abnormally_low_count > 0:
        attention.append(f"价格异常偏低需核验规格{abnormally_low_count}项")
    if insufficient_count > 0:
        attention.append(f"市场样本不足待补充核验{insufficient_count}项")

    if not attention:
        parts.append("所有采购SKU均未发现异常偏高或样本缺失情况，总体采购价格公允合理，建议按程序推进审批。")
    else:
        parts.append(
            f"此外存在{'、'.join(attention)}，详见明细表及差异项专项说明，建议完成差异核实与补充说明后予以审批。"
        )

    return "".join(parts)
