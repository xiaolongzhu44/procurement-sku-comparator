"""Concurrent, rate-limited, cancelable market price crawling engine."""

from __future__ import annotations

import random
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from typing import Callable, Optional, Sequence

from src.core.schemas import MarketSample, SkuItem
from src.crawler.base import (
    BasePriceSource,
    CaptchaBlockedError,
    CrawlerConfig,
    CrawlSkuOutcome,
    SourceFetchError,
    SourceInfo,
    SourceTestResult,
)
from src.crawler.price_cleaner import build_search_queries
from src.crawler.sources import create_source, list_available_sources

ProgressCallback = Callable[[int, int, SkuItem, list[MarketSample], str], None]
LogCallback = Callable[[str], None]


class _SourceRateLimiter:
    """Thread-safe polite per-source rate limiter with small random jitter."""

    def __init__(self, delay_sec: float) -> None:
        self._delay_sec = max(0.0, float(delay_sec))
        self._locks: dict[str, threading.Lock] = {}
        self._last_request_at: dict[str, float] = {}
        self._registry_lock = threading.Lock()

    def set_delay(self, delay_sec: float) -> None:
        self._delay_sec = max(0.0, float(delay_sec))

    def wait(self, source_id: str, cancel_event: Optional[threading.Event] = None) -> None:
        if self._delay_sec <= 0.0:
            return
        with self._registry_lock:
            lock = self._locks.setdefault(source_id, threading.Lock())
        with lock:
            now = time.monotonic()
            last = self._last_request_at.get(source_id)
            if last is not None:
                jitter = random.uniform(0.0, min(0.25, self._delay_sec * 0.25))
                wait_sec = (self._delay_sec + jitter) - (now - last)
                if wait_sec > 0:
                    if cancel_event is not None:
                        cancel_event.wait(timeout=wait_sec)
                    else:
                        time.sleep(wait_sec)
            self._last_request_at[source_id] = time.monotonic()


class PriceCrawlerEngine:
    """Orchestrates concurrent multi-source live market price crawling for procurement SKUs."""

    def __init__(
        self,
        config: Optional[CrawlerConfig] = None,
        sources: Optional[Sequence[BasePriceSource]] = None,
    ) -> None:
        self.config: CrawlerConfig = config or CrawlerConfig()
        self._custom_sources: Optional[list[BasePriceSource]] = (
            list(sources) if sources is not None else None
        )
        self._rate_limiter = _SourceRateLimiter(self.config.request_delay_sec)
        self._cancel_event = threading.Event()
        self._pause_event = threading.Event()  # Set = paused

    @staticmethod
    def list_sources() -> list[SourceInfo]:
        """List all registered price sources for UI configuration dialogs."""
        return list_available_sources()

    def update_config(self, config: CrawlerConfig) -> None:
        """Update engine configuration (applied to subsequent crawl calls)."""
        self.config = config
        self._rate_limiter.set_delay(config.request_delay_sec)

    def cancel(self) -> None:
        """Signal any running batch/SKU crawl to stop cleanly as soon as possible."""
        self._cancel_event.set()
        self._pause_event.clear()

    def pause(self) -> None:
        """Pause batch crawling between requests until resume() or cancel() is called."""
        self._pause_event.set()

    def resume(self) -> None:
        """Resume a paused crawl."""
        self._pause_event.clear()

    def reset_controls(self) -> None:
        """Clear cancel and pause flags before starting a new crawl session."""
        self._cancel_event.clear()
        self._pause_event.clear()

    @property
    def is_cancelled(self) -> bool:
        return self._cancel_event.is_set()

    @property
    def is_paused(self) -> bool:
        return self._pause_event.is_set()

    def get_active_sources(self) -> list[BasePriceSource]:
        """Return instantiated active sources based on current CrawlerConfig."""
        if self._custom_sources is not None:
            return [s for s in self._custom_sources if s.config.enabled]

        active: list[BasePriceSource] = []
        for source_id in self.config.enabled_sources:
            src_cfg = self.config.get_source_config(source_id)
            if not src_cfg.enabled:
                continue
            try:
                active.append(create_source(source_id, config=src_cfg))
            except KeyError:
                continue
        return active

    def _is_cancelled(self, external_cancel: Optional[threading.Event] = None) -> bool:
        return self._cancel_event.is_set() or (
            external_cancel is not None and external_cancel.is_set()
        )

    def _wait_if_paused(
        self,
        external_cancel: Optional[threading.Event] = None,
        external_pause: Optional[threading.Event] = None,
    ) -> bool:
        """Block politely while paused; returns True if cancelled during pause."""
        while self._pause_event.is_set() or (
            external_pause is not None and external_pause.is_set()
        ):
            if self._is_cancelled(external_cancel):
                return True
            time.sleep(0.1)
        return self._is_cancelled(external_cancel)

    def _emit_log(self, on_log: Optional[LogCallback], message: str) -> None:
        if on_log is not None:
            try:
                on_log(message)
            except Exception:
                pass

    def _deduplicate_samples(self, samples: list[MarketSample]) -> list[MarketSample]:
        """Deduplicate samples across sources/queries while keeping higher-relevance hits."""
        best_by_key: dict[tuple[str, str, float], MarketSample] = {}
        seen_urls: set[str] = set()
        ordered: list[MarketSample] = []

        # Process higher relevance first
        sorted_samples = sorted(
            samples, key=lambda s: (-s.relevance_score, s.price)
        )
        for sample in sorted_samples:
            if sample.price <= 0:
                continue
            norm_url = sample.url.strip()
            if norm_url and norm_url in seen_urls:
                continue
            norm_title = sample.title.strip().lower()[:60]
            key = (sample.platform.strip().lower(), norm_title, round(sample.price, 2))
            if key in best_by_key:
                continue
            best_by_key[key] = sample
            if norm_url:
                seen_urls.add(norm_url)
            ordered.append(sample)

        return ordered

    def _crawl_single_source(
        self,
        source: BasePriceSource,
        sku: SkuItem,
        queries: list[str],
        cancel_event: Optional[threading.Event] = None,
        pause_event: Optional[threading.Event] = None,
    ) -> tuple[list[MarketSample], Optional[str]]:
        """Query one price source with polite rate limiting, retries, and fallback query."""
        max_attempts = max(1, int(self.config.max_retries) + 1)
        last_error: Optional[str] = None

        for query_idx, query in enumerate(queries[:2]):
            if self._wait_if_paused(cancel_event, pause_event):
                return [], None

            for attempt in range(max_attempts):
                if self._is_cancelled(cancel_event):
                    return [], None

                self._rate_limiter.wait(source.source_id, cancel_event=cancel_event)
                if self._is_cancelled(cancel_event):
                    return [], None

                try:
                    samples = source.search(sku=sku, query=query)
                    if samples:
                        return samples, None
                    # 0 results cleanly: try broader fallback query (next outer iteration)
                    break
                except CaptchaBlockedError as exc:
                    # Never retry or bypass CAPTCHA/WAF/login walls
                    return [], str(exc)
                except SourceFetchError as exc:
                    last_error = str(exc)
                    # Retry only on transient network errors or HTTP 5xx
                    is_transient = exc.status_code is None or exc.status_code >= 500
                    if is_transient and attempt + 1 < max_attempts:
                        backoff = 0.6 * (attempt + 1)
                        if cancel_event is not None:
                            cancel_event.wait(timeout=backoff)
                        else:
                            time.sleep(backoff)
                        continue
                    break
                except Exception as exc:
                    last_error = f"[{source.display_name}] 采集异常: {exc}"
                    break

            # Do not run fallback query if the primary query failed due to network error
            if last_error is not None and query_idx == 0:
                break

        return [], last_error

    def crawl_sku(
        self,
        sku: SkuItem,
        on_log: Optional[LogCallback] = None,
        cancel_event: Optional[threading.Event] = None,
        pause_event: Optional[threading.Event] = None,
    ) -> CrawlSkuOutcome:
        """Crawl all enabled market price sources for a single SKU (supports GUI retry)."""
        t0 = time.perf_counter()
        if self._wait_if_paused(cancel_event, pause_event):
            return CrawlSkuOutcome(
                sku=sku,
                samples=[],
                crawl_status="cancelled",
                crawl_errors=["任务已取消"],
                elapsed_sec=round(time.perf_counter() - t0, 2),
            )

        sources = self.get_active_sources()
        if not sources:
            return CrawlSkuOutcome(
                sku=sku,
                samples=[],
                crawl_status="failed",
                crawl_errors=["未启用任何线上比价数据源，请在设置中至少勾选一个数据源"],
                elapsed_sec=round(time.perf_counter() - t0, 2),
            )

        queries = build_search_queries(sku)
        if not queries:
            return CrawlSkuOutcome(
                sku=sku,
                samples=[],
                crawl_status="failed",
                crawl_errors=["SKU名称与规格为空，无法构建检索关键词"],
                elapsed_sec=round(time.perf_counter() - t0, 2),
            )

        primary_query = queries[0]
        self._emit_log(on_log, f"开始采价 [{sku.sku_code}] {sku.name} (关键词: {primary_query})")

        all_samples: list[MarketSample] = []
        crawl_errors: list[str] = []
        source_counts: dict[str, int] = {}

        for source in sources:
            if self._wait_if_paused(cancel_event, pause_event):
                return CrawlSkuOutcome(
                    sku=sku,
                    samples=self._deduplicate_samples(all_samples),
                    crawl_status="cancelled",
                    crawl_errors=crawl_errors + ["任务已取消"],
                    source_counts=source_counts,
                    query_used=primary_query,
                    elapsed_sec=round(time.perf_counter() - t0, 2),
                )

            src_samples, err = self._crawl_single_source(
                source=source,
                sku=sku,
                queries=queries,
                cancel_event=cancel_event,
                pause_event=pause_event,
            )
            if err:
                crawl_errors.append(err)
                self._emit_log(on_log, f"  - {err}")

            # Filter obviously irrelevant/accessory results below min_relevance_score
            min_rel = max(0.0, float(self.config.min_relevance_score))
            filtered = [s for s in src_samples if s.relevance_score >= min_rel]
            dropped = len(src_samples) - len(filtered)
            source_counts[source.source_id] = len(filtered)
            all_samples.extend(filtered)

            if filtered:
                self._emit_log(
                    on_log,
                    f"  - [{source.display_name}] 采到 {len(filtered)} 条有效样本"
                    + (f"（过滤 {dropped} 条低相关/配件项）" if dropped > 0 else ""),
                )
            elif not err and dropped > 0:
                self._emit_log(
                    on_log,
                    f"  - [{source.display_name}] 返回 {dropped} 条结果但相关性低于阈值，已过滤",
                )

        deduped = self._deduplicate_samples(all_samples)
        elapsed = round(time.perf_counter() - t0, 2)

        if self._is_cancelled(cancel_event):
            status = "cancelled"
        elif deduped and not crawl_errors:
            status = "success"
        elif deduped and crawl_errors:
            status = "partial"
        elif crawl_errors and len(crawl_errors) >= len(sources):
            status = "failed"
        else:
            status = "no_samples"

        return CrawlSkuOutcome(
            sku=sku,
            samples=deduped,
            crawl_status=status,
            crawl_errors=crawl_errors,
            source_counts=source_counts,
            query_used=primary_query,
            elapsed_sec=elapsed,
        )

    def crawl_batch(
        self,
        skus: Sequence[SkuItem],
        on_progress: Optional[ProgressCallback] = None,
        on_log: Optional[LogCallback] = None,
        cancel_event: Optional[threading.Event] = None,
        pause_event: Optional[threading.Event] = None,
    ) -> list[CrawlSkuOutcome]:
        """Concurrently crawl market prices for a batch of SKUs preserving input order.

        Args:
            skus: Sequence of SkuItem to crawl.
            on_progress: Callback invoked after each SKU completes:
                `on_progress(current, total, sku, result_samples, status_msg)`.
            on_log: Optional callback for granular activity log lines.
            cancel_event: Optional external threading.Event for cancellation.
            pause_event: Optional external threading.Event for pausing.

        Returns:
            List of CrawlSkuOutcome aligned 1-to-1 with `skus`.
        """
        sku_list = list(skus)
        total = len(sku_list)
        if total == 0:
            return []

        self.reset_controls()
        outcomes: list[Optional[CrawlSkuOutcome]] = [None] * total
        completed_count = 0
        progress_lock = threading.Lock()
        max_workers = max(1, min(int(self.config.max_concurrency), total))

        def _worker(index: int, item: SkuItem) -> tuple[int, CrawlSkuOutcome]:
            outcome = self.crawl_sku(
                item,
                on_log=on_log,
                cancel_event=cancel_event,
                pause_event=pause_event,
            )
            return index, outcome

        with ThreadPoolExecutor(max_workers=max_workers) as executor:
            future_to_index = {
                executor.submit(_worker, idx, sku): idx
                for idx, sku in enumerate(sku_list)
            }
            for future in as_completed(future_to_index):
                idx = future_to_index[future]
                sku = sku_list[idx]
                try:
                    _, outcome = future.result()
                except Exception as exc:  # pragma: no cover - defensive isolation
                    outcome = CrawlSkuOutcome(
                        sku=sku,
                        samples=[],
                        crawl_status="failed",
                        crawl_errors=[f"采价任务异常: {exc}"],
                    )
                outcomes[idx] = outcome

                with progress_lock:
                    completed_count += 1
                    current = completed_count
                    if outcome.crawl_status == "cancelled":
                        status_msg = f"[{sku.sku_code}] 已取消"
                    elif outcome.samples:
                        status_msg = (
                            f"[{sku.sku_code}] {sku.name}: 采集到 {len(outcome.samples)} 条样本"
                        )
                    elif outcome.crawl_errors:
                        status_msg = f"[{sku.sku_code}] {sku.name}: 采价失败({outcome.crawl_errors[0]})"
                    else:
                        status_msg = f"[{sku.sku_code}] {sku.name}: 未找到匹配市场报价"

                    if on_progress is not None:
                        on_progress(current, total, sku, outcome.samples, status_msg)

        # Guarantee no None entries remain
        final_outcomes: list[CrawlSkuOutcome] = []
        for idx, item in enumerate(outcomes):
            if item is not None:
                final_outcomes.append(item)
            else:
                final_outcomes.append(
                    CrawlSkuOutcome(
                        sku=sku_list[idx],
                        samples=[],
                        crawl_status="cancelled",
                        crawl_errors=["任务已取消"],
                    )
                )
        return final_outcomes

    def test_sources(
        self,
        test_query: str = "得力A4打印纸",
        source_ids: Optional[Sequence[str]] = None,
    ) -> list[SourceTestResult]:
        """Run live connectivity & parser diagnostics across selected/all registered sources."""
        if self._custom_sources is not None:
            target_sources = list(self._custom_sources)
        else:
            ids = list(source_ids) if source_ids is not None else [s.source_id for s in list_available_sources()]
            target_sources = []
            for sid in ids:
                try:
                    cfg = self.config.get_source_config(sid)
                    cfg.enabled = True
                    target_sources.append(create_source(sid, config=cfg))
                except KeyError:
                    continue

        if not target_sources:
            return []

        results_map: dict[str, SourceTestResult] = {}
        with ThreadPoolExecutor(max_workers=min(5, len(target_sources))) as executor:
            future_map = {
                executor.submit(src.health_check, test_query): src.source_id
                for src in target_sources
            }
            for future in as_completed(future_map):
                sid = future_map[future]
                try:
                    results_map[sid] = future.result()
                except Exception as exc:  # pragma: no cover - defensive
                    results_map[sid] = SourceTestResult(
                        source_id=sid,
                        display_name=sid,
                        ok=False,
                        message=f"连通性检测异常: {exc}",
                    )

        return [results_map[src.source_id] for src in target_sources if src.source_id in results_map]
