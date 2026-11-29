"""Unit tests and optional live smoke tests for the online market price crawler module."""

from __future__ import annotations

import base64
import os
import threading
from typing import Optional

import httpx
import pytest

from src.core.schemas import MarketSample, SkuItem
from src.crawler import (
    BaiduB2BSource,
    BasePriceSource,
    BingShoppingSource,
    CaptchaBlockedError,
    CrawlerConfig,
    DangdangSource,
    PriceCrawlerEngine,
    SmzdmSource,
    SourceConfig,
    SourceFetchError,
    SourceTestResult,
    SuningSource,
    build_search_queries,
    build_search_query,
    compute_relevance_score,
    create_source,
    extract_model_codes,
    extract_price,
    extract_prices_from_snippet,
    get_default_source_ids,
    list_available_sources,
    normalize_url,
)
from src.crawler.base import decode_http_response


# ---------------------------------------------------------------------------
# Sample SKU fixtures
# ---------------------------------------------------------------------------


def _make_mouse_sku() -> SkuItem:
    return SkuItem(
        row_index=2,
        sku_code="IT-001",
        name="罗技无线静音鼠标(集采)",
        brand="罗技",
        spec="M330",
        unit="个",
        quantity=20,
        procurement_price=79.0,
    )


def _make_paper_sku() -> SkuItem:
    return SkuItem(
        row_index=3,
        sku_code="OFF-001",
        name="得力A4打印纸 70g 500张/包",
        brand="得力",
        spec="A4 70g",
        unit="包",
        quantity=100,
        procurement_price=24.5,
    )


def _make_laptop_sku() -> SkuItem:
    return SkuItem(
        row_index=4,
        sku_code="IT-002",
        name="联想ThinkPad E14 笔记本电脑",
        brand="联想",
        spec="E14 i5 16G 512G",
        unit="台",
        quantity=5,
        procurement_price=4899.0,
    )


# ---------------------------------------------------------------------------
# 1. Price cleaner, query builder, and relevance scoring tests
# ---------------------------------------------------------------------------


class TestPriceCleaner:
    @pytest.mark.parametrize(
        ("raw", "expected"),
        [
            ("¥129.00", 129.0),
            ("￥1,299.50", 1299.5),
            ("RMB 88.8", 88.8),
            ("25.8元/包", 25.8),
            ("满100元减20元 到手价69元", 69.0),
            ("领20元优惠券 实付79.9元", 79.9),
            ("¥120.00 - ¥150.00", 135.0),
            ("120~150元", 135.0),
            ("¥1.25万", 12500.0),
            ("1.5万元", 15000.0),
            ("23.50", 23.5),
            ("1,899", 1899.0),
            ("得力A4打印纸70g 500张", None),
            ("罗技 M330 静音无线鼠标", None),
            ("", None),
        ],
    )
    def test_extract_price_cases(self, raw: str, expected: Optional[float]) -> None:
        assert extract_price(raw) == expected

    def test_extract_price_disallow_bare_number(self) -> None:
        assert extract_price("330", allow_bare_number=False) is None
        assert extract_price("¥330", allow_bare_number=False) == 330.0

    def test_extract_prices_from_snippet_ignores_coupons_and_specs(self) -> None:
        snippet = "得力A4打印纸70g 500张 满99元减10元 京东自营现价¥22.90 整箱5包109元"
        prices = extract_prices_from_snippet(snippet)
        assert 22.9 in prices
        assert 109.0 in prices
        assert 99.0 not in prices
        assert 10.0 not in prices
        assert 70.0 not in prices
        assert 500.0 not in prices

    def test_build_search_queries_deduplicates_and_cleans_annotations(self) -> None:
        sku = _make_mouse_sku()
        queries = build_search_queries(sku)
        assert len(queries) >= 2
        assert "集采" not in queries[0]
        assert "罗技" in queries[0]
        assert "M330" in queries[0]
        # Brand should not be repeated twice
        assert queries[0].count("罗技") == 1
        assert queries[0] == "罗技 M330 无线静音鼠标"
        assert build_search_query(sku) == queries[0]

        paper_queries = build_search_queries(_make_paper_sku())
        assert paper_queries[0].count("得力") == 1
        assert paper_queries[0].count("A4") == 1
        assert paper_queries[0].count("70g") == 1

    def test_build_search_queries_short_name_uses_sku_code(self) -> None:
        sku = SkuItem(row_index=1, sku_code="CF283A", name="鼓", brand="惠普")
        queries = build_search_queries(sku)
        assert any("CF283A" in q for q in queries)

    def test_extract_model_codes(self) -> None:
        codes = extract_model_codes("惠普 HP CF283A 黑色硒鼓 70g GN-607")
        assert "cf283a" in codes
        assert "70g" in codes
        assert "gn-607" in codes

    def test_relevance_score_exact_match_and_alias(self) -> None:
        sku = _make_mouse_sku()
        score_cn, note_cn = compute_relevance_score(
            sku, "罗技 M330 无线静音鼠标 黑色 办公人体工学", candidate_price=72.0
        )
        score_en, _ = compute_relevance_score(
            sku, "Logitech M330 无线静音鼠标", candidate_price=75.0
        )
        assert score_cn >= 0.8
        assert score_en >= 0.8
        assert note_cn == ""

    def test_relevance_score_penalizes_accessories_and_used_items(self) -> None:
        sku = _make_mouse_sku()
        acc_score, acc_note = compute_relevance_score(
            sku, "适用于罗技M330鼠标保护套硅胶壳收纳包", candidate_price=15.0
        )
        used_score, used_note = compute_relevance_score(
            sku, "二手9成新 罗技 M330 无线静音鼠标", candidate_price=35.0
        )
        assert acc_score < 0.25
        assert "疑似配件" in acc_note
        assert used_score < 0.25
        assert "疑似配件" in used_note

    def test_relevance_score_does_not_penalize_when_sku_is_accessory(self) -> None:
        sku = SkuItem(
            row_index=5,
            sku_code="ACC-01",
            name="笔记本电脑保护套 14寸",
            brand="绿联",
            spec="14寸",
            procurement_price=49.0,
        )
        score, note = compute_relevance_score(
            sku, "绿联 14寸 笔记本电脑保护套 防震内胆", candidate_price=45.0
        )
        assert score >= 0.75
        assert "疑似配件" not in note

    def test_normalize_url(self) -> None:
        assert (
            normalize_url("//product.dangdang.com/12345.html", "https://search.dangdang.com/")
            == "https://product.dangdang.com/12345.html"
        )
        assert (
            normalize_url("/p/987654/", "https://www.smzdm.com/")
            == "https://www.smzdm.com/p/987654/"
        )
        assert normalize_url("javascript:void(0)") == ""


# ---------------------------------------------------------------------------
# 2. Offline HTML/JSON parser tests for all 5 concrete sources
# ---------------------------------------------------------------------------


class TestSourceParsers:
    def test_smzdm_parser(self) -> None:
        html = """
        <html><body>
        <ul id="feed-main-list">
          <li class="feed-row-wide">
            <h5 class="feed-block-title">
              <a href="https://www.smzdm.com/p/100001/" title="罗技 M330 无线静音鼠标 黑色">罗技 M330 无线静音鼠标 黑色</a>
              <span class="z-highlight">69元</span>
            </h5>
            <div class="feed-block-extras"><a href="#">京东</a></div>
          </li>
          <li class="feed-row-wide">
            <h5 class="feed-block-title">
              <a href="//www.smzdm.com/p/100002/">罗技 M330 鼠标保护套硅胶防摔壳</a>
              <span class="z-highlight">¥12.90</span>
            </h5>
            <div class="feed-block-extras"><a href="#">天猫精选</a></div>
          </li>
        </ul>
        </body></html>
        """
        src = SmzdmSource()
        samples = src.parse_html(html, sku=_make_mouse_sku())
        assert len(samples) == 2
        assert samples[0].price == 69.0
        assert samples[0].platform == "什么值得买(京东)"
        assert samples[0].url == "https://www.smzdm.com/p/100001/"
        assert samples[0].relevance_score >= 0.8
        # Accessory item should get low relevance score
        assert samples[1].price == 12.9
        assert samples[1].relevance_score < 0.25

    def test_baidu_b2b_embedded_json_parser(self) -> None:
        html = """
        <html><head><title>得力A4打印纸 - 百度爱采购</title></head><body>
        <script>
        window.pageData = {
            "meta": {"note": "contains {braces} inside string"},
            "disp_data": {
                "productList": [
                    {
                        "id": "88990011",
                        "fullName": "得力 A4打印纸 70g 500张/包 办公复印纸",
                        "formatPrice": "¥23.80",
                        "providerName": "上海晨曦办公用品有限公司",
                        "jumpUrl": "https://b2b.baidu.com/land?id=88990011"
                    },
                    {
                        "id": "88990022",
                        "fullName": "得力 70g A4复印纸打印纸 500张单包",
                        "price": "22.50",
                        "companyName": "深圳宏达文具商行"
                    }
                ]
            }
        };
        </script>
        </body></html>
        """
        src = BaiduB2BSource()
        samples = src.parse_html(html, sku=_make_paper_sku())
        assert len(samples) == 2
        assert samples[0].platform == "百度爱采购"
        assert samples[0].price == 23.8
        assert samples[0].shop_name == "上海晨曦办公用品有限公司"
        assert samples[0].url == "https://b2b.baidu.com/land?id=88990011"
        assert samples[1].price == 22.5
        assert samples[1].url == "https://b2b.baidu.com/land?id=88990022"

    def test_baidu_b2b_html_fallback_parser(self) -> None:
        html = """
        <html><body>
        <div class="s-product-item">
          <a class="p-card-name" href="/land?id=777" title="得力A4打印纸70g 500张/包">得力A4打印纸70g</a>
          <span class="p-card-price">¥24.00</span>
          <span class="company-name">北京众诚办公</span>
        </div>
        </body></html>
        """
        src = BaiduB2BSource()
        samples = src.parse_html(html, sku=_make_paper_sku())
        assert len(samples) == 1
        assert samples[0].price == 24.0
        assert samples[0].url == "https://b2b.baidu.com/land?id=777"
        assert samples[0].shop_name == "北京众诚办公"

    def test_dangdang_parser(self) -> None:
        html = """
        <html><body>
        <ul class="bigimg">
          <li class="line1" ddt-pit="1">
            <p class="name"><a href="//product.dangdang.com/29500123.html" title="得力(deli) A4打印纸 70g 500张/包">得力 A4打印纸 70g</a></p>
            <p class="price"><span class="search_now_price">&yen;23.90</span></p>
            <p class="search_shangjia"><a name="itemlist-shop-name">得力官方旗舰店</a></p>
          </li>
          <li class="line2" ddt-pit="2">
            <p class="name"><a href="//product.dangdang.com/29500124.html" title="得力 A4复印纸 70克 500张">得力 A4复印纸</a></p>
            <p class="price"><span class="search_now_price">¥25.00</span></p>
          </li>
        </ul>
        </body></html>
        """
        src = DangdangSource()
        samples = src.parse_html(html, sku=_make_paper_sku())
        assert len(samples) == 2
        assert samples[0].price == 23.9
        assert samples[0].url == "https://product.dangdang.com/29500123.html"
        assert samples[0].shop_name == "得力官方旗舰店"
        assert samples[1].price == 25.0
        assert samples[1].shop_name == "当当自营"

    def test_suning_parser_json_ld_and_cards(self) -> None:
        html = """
        <html><head>
        <script type="application/ld+json">
        {
          "@type": "Product",
          "name": "联想 ThinkPad E14 14英寸轻薄笔记本电脑 i5 16G 512G",
          "url": "https://product.suning.com/0000000000/123456789.html",
          "offers": {"@type": "Offer", "price": "4799.00"}
        }
        </script>
        </head><body>
        <ul class="general">
          <li class="item-wrap">
            <div class="title-selling-point"><a href="//product.suning.com/0000000000/987654321.html">联想 ThinkPad E14 笔记本电脑 i5 16G 512G</a></div>
            <div class="price-box"><span class="def-price">¥4699.00</span></div>
            <div class="store-stock"><a href="#">联想苏宁自营旗舰店</a></div>
          </li>
          <li class="item-wrap">
            <div class="title-selling-point"><a href="//product.suning.com/0000000000/111111111.html">无价格占位商品</a></div>
            <div class="price-box"><span class="def-price"></span></div>
          </li>
        </ul>
        </body></html>
        """
        src = SuningSource()
        samples = src.parse_html(html, sku=_make_laptop_sku())
        assert len(samples) == 2
        prices = {s.price for s in samples}
        assert prices == {4799.0, 4699.0}
        assert all(s.url.startswith("https://product.suning.com/") for s in samples)

    def test_bing_shopping_parser_and_redirect_decode(self) -> None:
        target_url = "https://item.jd.com/100012345678.html"
        encoded = "a1" + base64.urlsafe_b64encode(target_url.encode("utf-8")).decode("ascii").rstrip("=")
        html = f"""
        <html><body>
        <ol id="b_results">
          <li class="b_algo">
            <h2><a href="https://www.bing.com/ck/a?u={encoded}">罗技 M330 无线静音鼠标 京东自营</a></h2>
            <div class="b_caption"><p>京东官方报价：¥75.00，满99元减10元，黑色静音鼠标。</p></div>
          </li>
          <li class="b_algo">
            <h2><a href="https://example.com/no-price-article">罗技 M330 鼠标评测文章</a></h2>
            <div class="b_caption"><p>这是一篇不含任何人民币标价的评测报告。</p></div>
          </li>
        </ol>
        </body></html>
        """
        src = BingShoppingSource()
        samples = src.parse_html(html, sku=_make_mouse_sku())
        assert len(samples) == 1
        assert samples[0].url == target_url
        assert samples[0].price == 75.0
        assert samples[0].platform == "全网电商搜索(京东)"
        assert samples[0].shop_name == "京东"


# ---------------------------------------------------------------------------
# 3. Block/CAPTCHA detection & GBK decoding tests
# ---------------------------------------------------------------------------


class TestHttpHelpers:
    def test_detect_block_page(self) -> None:
        src = BaiduB2BSource()
        assert src.detect_block_page("<html><title>安全验证</title></html>", 200) is not None
        assert src.detect_block_page("<html><body>ok</body></html>", 429) is not None
        assert src.detect_block_page("<html><body>wappass.baidu.com/static/captcha</body></html>", 200) is not None
        # Normal page with header "登录" link should NOT trigger block detection
        normal_html = "<html><head><title>得力A4打印纸搜索结果</title></head><body><a href='/login'>登录</a><div>商品列表</div></body></html>"
        assert src.detect_block_page(normal_html, 200) is None

    def test_decode_gbk_response(self) -> None:
        gbk_bytes = '<html><meta charset="gbk"><title>当当网得力打印纸</title></html>'.encode("gbk")
        resp = httpx.Response(200, content=gbk_bytes, headers={"content-type": "text/html"})
        text = decode_http_response(resp, preferred_encodings=("gb18030", "gbk", "utf-8"))
        assert "当当网得力打印纸" in text


# ---------------------------------------------------------------------------
# 4. PriceCrawlerEngine orchestration tests (offline mock sources)
# ---------------------------------------------------------------------------


class _FakeOkSource(BasePriceSource):
    source_id = "fake_ok"
    display_name = "模拟正常源"

    def __init__(self, samples: list[MarketSample], config: Optional[SourceConfig] = None) -> None:
        super().__init__(config=config)
        self._samples = samples
        self.calls = 0

    def build_search_url(self, query: str) -> str:
        return f"https://example.com/search?q={query}"

    def parse_html(self, content: str, sku: SkuItem, query: str = "") -> list[MarketSample]:
        return []

    def search(self, sku: SkuItem, query: Optional[str] = None, client=None) -> list[MarketSample]:
        self.calls += 1
        return list(self._samples)

    def health_check(self, test_query: str = "得力A4打印纸") -> SourceTestResult:
        return SourceTestResult(
            source_id=self.source_id,
            display_name=self.display_name,
            ok=True,
            status_code=200,
            sample_count=len(self._samples),
            latency_ms=12.5,
            message="ok",
        )


class _FakeCaptchaSource(BasePriceSource):
    source_id = "fake_captcha"
    display_name = "模拟验证码源"

    def __init__(self, config: Optional[SourceConfig] = None) -> None:
        super().__init__(config=config)
        self.calls = 0

    def build_search_url(self, query: str) -> str:
        return "https://example.com/blocked"

    def parse_html(self, content: str, sku: SkuItem, query: str = "") -> list[MarketSample]:
        return []

    def search(self, sku: SkuItem, query: Optional[str] = None, client=None) -> list[MarketSample]:
        self.calls += 1
        raise CaptchaBlockedError("[模拟验证码源] 触发平台安全验证，已自动跳过", status_code=403)


class _FakeFlakySource(BasePriceSource):
    source_id = "fake_flaky"
    display_name = "模拟抖动源"

    def __init__(self, fail_times: int = 1, config: Optional[SourceConfig] = None) -> None:
        super().__init__(config=config)
        self.fail_times = fail_times
        self.calls = 0

    def build_search_url(self, query: str) -> str:
        return "https://example.com/flaky"

    def parse_html(self, content: str, sku: SkuItem, query: str = "") -> list[MarketSample]:
        return []

    def search(self, sku: SkuItem, query: Optional[str] = None, client=None) -> list[MarketSample]:
        self.calls += 1
        if self.calls <= self.fail_times:
            raise SourceFetchError("[模拟抖动源] 临时超时", status_code=None)
        return [
            MarketSample(
                platform=self.display_name,
                title=f"{sku.brand} {sku.spec} {sku.name}",
                price=76.0,
                url=f"https://example.com/item/{sku.sku_code}",
                relevance_score=0.92,
            )
        ]


class TestCrawlerEngine:
    def test_registry_and_config_resolution(self) -> None:
        infos = list_available_sources()
        assert len(infos) == 5
        default_ids = get_default_source_ids()
        assert "smzdm" in default_ids
        assert "baidu_b2b" in default_ids
        src = create_source("dangdang")
        assert isinstance(src, DangdangSource)

        cfg = CrawlerConfig(timeout_sec=15.0, proxy_url="http://127.0.0.1:7890")
        resolved = cfg.get_source_config("smzdm")
        assert resolved.timeout == 15.0
        assert resolved.proxy == "http://127.0.0.1:7890"

    def test_engine_isolates_captcha_retries_transient_and_filters_low_relevance(self) -> None:
        sku = _make_mouse_sku()
        ok_src = _FakeOkSource(
            samples=[
                MarketSample(
                    platform="什么值得买(京东)",
                    title="罗技 M330 无线静音鼠标",
                    price=72.0,
                    url="https://www.smzdm.com/p/1/",
                    relevance_score=0.95,
                ),
                # Duplicate URL should be deduped
                MarketSample(
                    platform="什么值得买(京东)",
                    title="罗技 M330 无线静音鼠标",
                    price=72.0,
                    url="https://www.smzdm.com/p/1/",
                    relevance_score=0.90,
                ),
                # Low relevance accessory should be filtered out
                MarketSample(
                    platform="什么值得买(淘宝)",
                    title="罗技M330鼠标保护套",
                    price=9.9,
                    url="https://www.smzdm.com/p/2/",
                    relevance_score=0.12,
                ),
            ]
        )
        captcha_src = _FakeCaptchaSource()
        flaky_src = _FakeFlakySource(fail_times=1)

        cfg = CrawlerConfig(request_delay_sec=0.0, max_retries=2, min_relevance_score=0.25)
        engine = PriceCrawlerEngine(config=cfg, sources=[ok_src, captcha_src, flaky_src])
        outcome = engine.crawl_sku(sku)

        assert outcome.crawl_status == "partial"
        assert len(outcome.samples) == 2
        assert {s.price for s in outcome.samples} == {72.0, 76.0}
        # Captcha source must NOT be retried
        assert captcha_src.calls == 1
        # Flaky source succeeded on retry #2
        assert flaky_src.calls == 2
        assert len(outcome.crawl_errors) == 1
        assert "安全验证" in outcome.crawl_errors[0]

    def test_crawl_batch_preserves_order_and_reports_progress(self) -> None:
        skus = [_make_mouse_sku(), _make_paper_sku(), _make_laptop_sku()]
        ok_src = _FakeOkSource(
            samples=[
                MarketSample(
                    platform="模拟正常源",
                    title="匹配商品",
                    price=99.0,
                    url="",
                    relevance_score=0.9,
                )
            ]
        )
        cfg = CrawlerConfig(max_concurrency=2, request_delay_sec=0.0)
        engine = PriceCrawlerEngine(config=cfg, sources=[ok_src])

        progress_events: list[tuple[int, int, str]] = []

        def on_progress(current: int, total: int, sku: SkuItem, samples: list[MarketSample], msg: str) -> None:
            progress_events.append((current, total, sku.sku_code))

        outcomes = engine.crawl_batch(skus, on_progress=on_progress)
        assert [o.sku.sku_code for o in outcomes] == ["IT-001", "OFF-001", "IT-002"]
        assert [e[0] for e in progress_events] == [1, 2, 3]
        assert all(e[1] == 3 for e in progress_events)

    def test_crawl_batch_cancellation(self) -> None:
        skus = [_make_mouse_sku(), _make_paper_sku()]
        ok_src = _FakeOkSource(samples=[])
        engine = PriceCrawlerEngine(
            config=CrawlerConfig(max_concurrency=1, request_delay_sec=0.0),
            sources=[ok_src],
        )
        cancel_ev = threading.Event()
        cancel_ev.set()
        outcomes = engine.crawl_batch(skus, cancel_event=cancel_ev)
        assert all(o.crawl_status == "cancelled" for o in outcomes)
        assert ok_src.calls == 0

    def test_test_sources_helper(self) -> None:
        ok_src = _FakeOkSource(
            samples=[MarketSample(platform="模拟正常源", title="得力A4打印纸", price=23.0)]
        )
        engine = PriceCrawlerEngine(sources=[ok_src])
        results = engine.test_sources("得力A4打印纸")
        assert len(results) == 1
        assert results[0].ok is True
        assert results[0].sample_count == 1


# ---------------------------------------------------------------------------
# 5. Optional Live Network Smoke Test (opt-in via RUN_LIVE_CRAWLER_TESTS=1)
# ---------------------------------------------------------------------------


@pytest.mark.live
@pytest.mark.skipif(
    os.environ.get("RUN_LIVE_CRAWLER_TESTS") != "1",
    reason="Set RUN_LIVE_CRAWLER_TESTS=1 to run live online price crawling smoke tests.",
)
def test_live_crawler_smoke() -> None:
    """Verify real online market prices can be crawled cleanly without fabricating samples."""
    skus = [_make_paper_sku(), _make_mouse_sku(), _make_laptop_sku()]
    cfg = CrawlerConfig(
        max_concurrency=2,
        request_delay_sec=0.6,
        timeout_sec=12.0,
        max_samples_per_source=4,
    )
    engine = PriceCrawlerEngine(config=cfg)
    outcomes = engine.crawl_batch(skus)
    assert len(outcomes) == 3

    total_samples = 0
    for outcome in outcomes:
        assert outcome.crawl_status in ("success", "partial", "no_samples", "failed")
        for sample in outcome.samples:
            assert sample.price > 0
            assert sample.title.strip() != ""
            assert sample.url == "" or sample.url.startswith(("http://", "https://"))
            assert 0.0 <= sample.relevance_score <= 1.0
            total_samples += 1

    # At least one live SKU should gather real samples when internet access is available
    assert total_samples > 0
