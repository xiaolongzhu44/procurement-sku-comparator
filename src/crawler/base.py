"""Base abstractions, configuration dataclasses, and HTTP helpers for market price sources."""

from __future__ import annotations

import inspect
import re
import time
from abc import ABC, abstractmethod
from dataclasses import dataclass, field
from typing import Any, Optional

import httpx

from src.core.schemas import MarketSample, SkuItem

DEFAULT_USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/124.0.0.0 Safari/537.36"
)


class SourceFetchError(RuntimeError):
    """Raised when a price source encounters an HTTP, network, or parsing error."""

    def __init__(self, message: str, status_code: Optional[int] = None) -> None:
        super().__init__(message)
        self.status_code = status_code


class CaptchaBlockedError(SourceFetchError):
    """Raised when a target platform presents a CAPTCHA, WAF, or login wall.

    Per policy, the crawler never attempts to solve or bypass CAPTCHAs/login walls;
    it transparently surfaces the block so other sources can provide real samples.
    """


@dataclass(frozen=True)
class SourceInfo:
    """Metadata describing a registered market price source for UI & diagnostics."""

    source_id: str
    display_name: str
    description: str
    homepage: str
    category: str = "综合电商"
    default_enabled: bool = True


@dataclass
class SourceConfig:
    """Per-source runtime configuration."""

    enabled: bool = True
    timeout: float = 12.0
    max_results: int = 8
    proxy: Optional[str] = None
    custom_headers: dict[str, str] = field(default_factory=dict)


@dataclass
class CrawlerConfig:
    """Global crawler engine configuration shared between UI settings and engine."""

    enabled_sources: list[str] = field(
        default_factory=lambda: [
            "smzdm",
            "baidu_b2b",
            "dangdang",
            "suning",
            "bing_shopping",
        ]
    )
    max_concurrency: int = 3
    request_delay_sec: float = 0.8
    timeout_sec: float = 12.0
    proxy_url: str = ""
    max_samples_per_source: int = 6
    min_relevance_score: float = 0.25
    max_retries: int = 2
    custom_headers: dict[str, str] = field(default_factory=dict)
    source_configs: dict[str, SourceConfig] = field(default_factory=dict)

    def get_source_config(self, source_id: str) -> SourceConfig:
        """Resolve effective SourceConfig merging global defaults with per-source overrides."""
        override = self.source_configs.get(source_id)
        merged_headers = dict(self.custom_headers)
        if override is not None:
            merged_headers.update(override.custom_headers)
            return SourceConfig(
                enabled=override.enabled and (source_id in self.enabled_sources),
                timeout=override.timeout if override.timeout > 0 else self.timeout_sec,
                max_results=(
                    override.max_results
                    if override.max_results > 0
                    else self.max_samples_per_source
                ),
                proxy=override.proxy if override.proxy is not None else (self.proxy_url.strip() or None),
                custom_headers=merged_headers,
            )
        return SourceConfig(
            enabled=source_id in self.enabled_sources,
            timeout=self.timeout_sec,
            max_results=self.max_samples_per_source,
            proxy=self.proxy_url.strip() or None,
            custom_headers=merged_headers,
        )


@dataclass
class SourceTestResult:
    """Connectivity & parser diagnostic result for a single price source."""

    source_id: str
    display_name: str
    ok: bool
    status_code: Optional[int] = None
    sample_count: int = 0
    latency_ms: float = 0.0
    message: str = ""
    sample_preview: str = ""


@dataclass
class CrawlSkuOutcome:
    """Structured crawl result returned by PriceCrawlerEngine for one SKU."""

    sku: SkuItem
    samples: list[MarketSample] = field(default_factory=list)
    crawl_status: str = "success"  # "success" | "partial" | "no_samples" | "failed" | "cancelled"
    crawl_errors: list[str] = field(default_factory=list)
    source_counts: dict[str, int] = field(default_factory=dict)
    query_used: str = ""
    elapsed_sec: float = 0.0


_TITLE_TAG_RE = re.compile(r"<title[^>]*>(.*?)</title>", re.IGNORECASE | re.DOTALL)

_BLOCK_TITLE_KEYWORDS = (
    "安全验证",
    "验证码",
    "人机验证",
    "滑块验证",
    "访问受限",
    "拒绝访问",
    "access denied",
    "403 forbidden",
    "robot check",
    "just a moment",
    "attention required",
    "captcha",
    "请先登录",
    "用户登录",
    "账号登录",
)

_BLOCK_WAF_SIGNATURES = (
    "wappass.baidu.com/static/captcha",
    "wappass.baidu.com/viewlog",
    "baxia-punish",
    "punish?x5sec",
    "nc_1_n1z",
    "geetest_captcha",
    "passport.jd.com/new/login",
    "login.taobao.com/member/login",
    "sec.1688.com",
    "cf-challenge-running",
    "challenge-platform",
)


def decode_http_response(
    response: httpx.Response,
    preferred_encodings: tuple[str, ...] = ("utf-8", "gb18030", "gbk"),
) -> str:
    """Decode raw HTTP bytes cleanly while honoring HTML meta charset and Chinese encodings."""
    raw = response.content
    if not raw:
        return ""

    # Inspect charset in HTTP Content-Type header first
    content_type = response.headers.get("content-type", "")
    header_match = re.search(r"charset=([a-zA-Z0-9_\-]+)", content_type, re.IGNORECASE)
    candidates: list[str] = []
    if header_match:
        candidates.append(header_match.group(1).strip().lower())

    # Inspect HTML <meta charset=...> in the first 2KB
    head_ascii = raw[:2048].decode("ascii", errors="ignore")
    meta_match = re.search(
        r'charset=["\']?\s*([a-zA-Z0-9_\-]+)', head_ascii, re.IGNORECASE
    )
    if meta_match:
        charset = meta_match.group(1).strip().lower()
        if charset == "gb2312":
            charset = "gb18030"
        if charset not in candidates:
            candidates.append(charset)

    for enc in preferred_encodings:
        if enc not in candidates:
            candidates.append(enc)

    for enc in candidates:
        try:
            return raw.decode(enc)
        except (LookupError, UnicodeDecodeError):
            continue

    return raw.decode(preferred_encodings[0], errors="replace")


class BasePriceSource(ABC):
    """Abstract base class for all public online market price sources."""

    source_id: str = ""
    display_name: str = ""
    description: str = ""
    homepage: str = ""
    category: str = "综合电商"
    default_enabled: bool = True
    preferred_encodings: tuple[str, ...] = ("utf-8", "gb18030", "gbk")

    def __init__(self, config: Optional[SourceConfig] = None) -> None:
        self.config: SourceConfig = config or SourceConfig()

    @classmethod
    def get_info(cls) -> SourceInfo:
        """Return static descriptor metadata for UI display."""
        return SourceInfo(
            source_id=cls.source_id,
            display_name=cls.display_name,
            description=cls.description,
            homepage=cls.homepage,
            category=cls.category,
            default_enabled=cls.default_enabled,
        )

    def build_headers(self) -> dict[str, str]:
        """Build standard desktop browser headers for normal public HTTP GET requests."""
        headers: dict[str, str] = {
            "User-Agent": DEFAULT_USER_AGENT,
            "Accept": (
                "text/html,application/xhtml+xml,application/xml;q=0.9,"
                "image/avif,image/webp,*/*;q=0.8"
            ),
            "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.7",
            "Accept-Encoding": "gzip, deflate",
            "Cache-Control": "no-cache",
            "Connection": "keep-alive",
        }
        if self.homepage:
            headers["Referer"] = self.homepage
        if self.config.custom_headers:
            headers.update(self.config.custom_headers)
        return headers

    def create_client(self) -> httpx.Client:
        """Create an httpx.Client configured with timeout, redirects, headers, and optional proxy."""
        kwargs: dict[str, Any] = {
            "timeout": httpx.Timeout(self.config.timeout),
            "follow_redirects": True,
            "headers": self.build_headers(),
        }
        proxy = (self.config.proxy or "").strip()
        if proxy:
            params = inspect.signature(httpx.Client.__init__).parameters
            if "proxy" in params:
                kwargs["proxy"] = proxy
            elif "proxies" in params:
                kwargs["proxies"] = proxy
        return httpx.Client(**kwargs)

    def detect_block_page(self, content: str, status_code: int) -> Optional[str]:
        """Detect CAPTCHA, WAF, rate-limit, or login interstitial pages without bypassing them."""
        if status_code == 429:
            return f"[{self.display_name}] 请求过于频繁(HTTP 429)，已自动跳过"
        if status_code == 403:
            return f"[{self.display_name}] 拒绝访问/风控限制(HTTP 403)，已自动跳过"

        lower_text = content.lower()
        title_match = _TITLE_TAG_RE.search(content[:8192])
        title_text = title_match.group(1).strip().lower() if title_match else ""

        for kw in _BLOCK_TITLE_KEYWORDS:
            if kw in title_text:
                return (
                    f"[{self.display_name}] 触发平台安全验证或登录拦截({kw})，"
                    "遵循合规策略已跳过"
                )

        # Check strong WAF/CAPTCHA signatures when page appears short or redirect-like
        if len(content) < 60_000 or status_code == 503:
            for sig in _BLOCK_WAF_SIGNATURES:
                if sig in lower_text:
                    return (
                        f"[{self.display_name}] 检测到平台人机验证/登录墙，"
                        "遵循合规策略已跳过"
                    )

        return None

    def _http_get(
        self,
        url: str,
        client: Optional[httpx.Client] = None,
        extra_headers: Optional[dict[str, str]] = None,
    ) -> tuple[int, str]:
        """Perform a polite HTTP GET request and return (status_code, decoded_text)."""
        own_client = client is None
        active_client = client if client is not None else self.create_client()
        try:
            headers = self.build_headers()
            if extra_headers:
                headers.update(extra_headers)
            response = active_client.get(url, headers=headers)
            text = decode_http_response(response, self.preferred_encodings)
            block_reason = self.detect_block_page(text, response.status_code)
            if block_reason:
                raise CaptchaBlockedError(block_reason, status_code=response.status_code)
            if response.status_code >= 400:
                raise SourceFetchError(
                    f"[{self.display_name}] HTTP请求失败(状态码 {response.status_code})",
                    status_code=response.status_code,
                )
            return response.status_code, text
        except CaptchaBlockedError:
            raise
        except SourceFetchError:
            raise
        except httpx.TimeoutException as exc:
            raise SourceFetchError(
                f"[{self.display_name}] 请求超时({self.config.timeout:.1f}s)"
            ) from exc
        except httpx.HTTPError as exc:
            raise SourceFetchError(
                f"[{self.display_name}] 网络连接失败: {exc}"
            ) from exc
        finally:
            if own_client:
                active_client.close()

    @abstractmethod
    def build_search_url(self, query: str) -> str:
        """Build the public search URL for a given query string."""

    def build_fallback_urls(self, query: str) -> list[str]:
        """Optional fallback public URLs if the primary search URL yields 0 samples."""
        return []

    @abstractmethod
    def parse_html(
        self,
        content: str,
        sku: SkuItem,
        query: str = "",
    ) -> list[MarketSample]:
        """Parse fetched HTML/JSON content into normalized MarketSample objects.

        Must be completely offline/pure so unit tests can verify parsers against
        saved HTML/JSON fixtures without network access.
        """

    def search(
        self,
        sku: SkuItem,
        query: Optional[str] = None,
        client: Optional[httpx.Client] = None,
    ) -> list[MarketSample]:
        """Execute live HTTP search for a SKU and parse real market samples."""
        from src.crawler.price_cleaner import build_search_query

        effective_query = (query or build_search_query(sku)).strip()
        if not effective_query:
            return []

        urls = [self.build_search_url(effective_query)]
        urls.extend(self.build_fallback_urls(effective_query))

        last_error: Optional[Exception] = None
        for url in urls:
            try:
                _, html = self._http_get(url, client=client)
                samples = self.parse_html(html, sku=sku, query=effective_query)
                if samples:
                    return samples[: max(1, self.config.max_results)]
            except CaptchaBlockedError:
                raise
            except SourceFetchError as exc:
                last_error = exc
                continue

        if last_error is not None:
            raise last_error
        return []

    def health_check(self, test_query: str = "得力A4打印纸") -> SourceTestResult:
        """Run a lightweight live connectivity and parser verification check."""
        dummy_sku = SkuItem(
            row_index=0,
            sku_code="DIAG-001",
            name=test_query,
            brand="",
            spec="",
            quantity=1.0,
            procurement_price=0.0,
        )
        t0 = time.perf_counter()
        url = self.build_search_url(test_query)
        try:
            with self.create_client() as client:
                status_code, html = self._http_get(url, client=client)
                samples = self.parse_html(html, sku=dummy_sku, query=test_query)
            latency_ms = round((time.perf_counter() - t0) * 1000.0, 1)
            if samples:
                top = samples[0]
                preview = f"{top.title[:36]} (¥{top.price:.2f})"
                return SourceTestResult(
                    source_id=self.source_id,
                    display_name=self.display_name,
                    ok=True,
                    status_code=status_code,
                    sample_count=len(samples),
                    latency_ms=latency_ms,
                    message=f"连接正常，成功解析 {len(samples)} 条实时样本",
                    sample_preview=preview,
                )
            return SourceTestResult(
                source_id=self.source_id,
                display_name=self.display_name,
                ok=False,
                status_code=status_code,
                sample_count=0,
                latency_ms=latency_ms,
                message="页面可访问但未解析到有效价格样本（可能页面改版或需动态渲染）",
            )
        except CaptchaBlockedError as exc:
            latency_ms = round((time.perf_counter() - t0) * 1000.0, 1)
            return SourceTestResult(
                source_id=self.source_id,
                display_name=self.display_name,
                ok=False,
                status_code=exc.status_code,
                sample_count=0,
                latency_ms=latency_ms,
                message=str(exc),
            )
        except SourceFetchError as exc:
            latency_ms = round((time.perf_counter() - t0) * 1000.0, 1)
            return SourceTestResult(
                source_id=self.source_id,
                display_name=self.display_name,
                ok=False,
                status_code=exc.status_code,
                sample_count=0,
                latency_ms=latency_ms,
                message=str(exc),
            )
        except Exception as exc:  # pragma: no cover - defensive fallback
            latency_ms = round((time.perf_counter() - t0) * 1000.0, 1)
            return SourceTestResult(
                source_id=self.source_id,
                display_name=self.display_name,
                ok=False,
                status_code=None,
                sample_count=0,
                latency_ms=latency_ms,
                message=f"[{self.display_name}] 检测异常: {exc}",
            )
