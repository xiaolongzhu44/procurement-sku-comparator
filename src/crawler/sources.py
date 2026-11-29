"""Concrete public online market price sources with multi-layer HTML/JSON parsing.

Supported sources (all public HTTP endpoints, zero CAPTCHA bypass, zero fabricated prices):
1. SmzdmSource      (smzdm)         - 什么值得买公开搜索 (IT/办公/消费品实时好价)
2. BaiduB2BSource   (baidu_b2b)     - 百度爱采购公开搜索 (企业采购/MRO/办公耗材B2B报价)
3. DangdangSource   (dangdang)      - 当当网公开搜索 (办公文具/外设/图书/百货)
4. SuningSource     (suning)        - 苏宁易购公开搜索 (数码/家电/办公设备)
5. BingShoppingSource (bing_shopping) - 全网电商搜索(Bing) (覆盖京东/天猫/1688等公开价格摘要)
"""

from __future__ import annotations

import base64
import json
import re
from typing import Any, Optional
from urllib.parse import parse_qs, quote, urlparse

from bs4 import BeautifulSoup, FeatureNotFound

from src.core.schemas import MarketSample, SkuItem
from src.crawler.base import BasePriceSource, SourceConfig, SourceInfo
from src.crawler.price_cleaner import (
    clean_text,
    compute_relevance_score,
    extract_price,
    extract_prices_from_snippet,
    normalize_url,
)


def _make_soup(content: str) -> BeautifulSoup:
    """Parse HTML using lxml when available, falling back to stdlib html.parser."""
    try:
        return BeautifulSoup(content, "lxml")
    except FeatureNotFound:
        return BeautifulSoup(content, "html.parser")


def _extract_balanced_json(text: str, start_idx: int) -> Optional[Any]:
    """Extract a balanced JSON object/array starting at `start_idx` ('{' or '[')."""
    n = len(text)
    if start_idx < 0 or start_idx >= n or text[start_idx] not in "{[":
        return None
    open_ch = text[start_idx]
    close_ch = "}" if open_ch == "{" else "]"
    depth = 0
    in_string = False
    escape = False
    for idx in range(start_idx, n):
        ch = text[idx]
        if in_string:
            if escape:
                escape = False
            elif ch == "\\":
                escape = True
            elif ch == '"':
                in_string = False
            continue
        if ch == '"':
            in_string = True
        elif ch == open_ch:
            depth += 1
        elif ch == close_ch:
            depth -= 1
            if depth == 0:
                blob = text[start_idx : idx + 1]
                try:
                    return json.loads(blob)
                except json.JSONDecodeError:
                    return None
    return None


def _extract_assigned_json(html_text: str, var_regex: str) -> Optional[Any]:
    """Find a JS assignment like `window.pageData = {...}` and parse its JSON payload."""
    for m in re.finditer(var_regex, html_text):
        pos = m.end()
        while pos < len(html_text) and html_text[pos] in " \t\r\n=":
            pos += 1
        if pos < len(html_text) and html_text[pos] in "{[":
            parsed = _extract_balanced_json(html_text, pos)
            if parsed is not None:
                return parsed
    return None


def _extract_json_ld_products(soup: BeautifulSoup) -> list[dict[str, Any]]:
    """Extract Schema.org Product entries from <script type='application/ld+json'> blocks."""
    products: list[dict[str, Any]] = []
    for script in soup.find_all("script", attrs={"type": re.compile(r"ld\+json", re.I)}):
        raw = (script.string or script.get_text() or "").strip()
        if not raw:
            continue
        try:
            data = json.loads(raw)
        except json.JSONDecodeError:
            continue
        stack: list[Any] = [data]
        while stack:
            node = stack.pop()
            if isinstance(node, list):
                stack.extend(reversed(node))
            elif isinstance(node, dict):
                node_type = str(node.get("@type", "")).lower()
                if "product" in node_type and node.get("name"):
                    products.append(node)
                elif "itemlist" in node_type and isinstance(node.get("itemListElement"), list):
                    stack.extend(reversed(node["itemListElement"]))
                elif "@graph" in node and isinstance(node["@graph"], list):
                    stack.extend(reversed(node["@graph"]))
                elif "item" in node and isinstance(node["item"], dict):
                    stack.append(node["item"])
    return products


def _make_sample(
    platform: str,
    title: str,
    price: float,
    url: str,
    shop_name: str,
    sku: SkuItem,
) -> MarketSample:
    """Create a MarketSample with computed relevance score and clean fields."""
    title_clean = clean_text(title)
    shop_clean = clean_text(shop_name)
    score, note = compute_relevance_score(sku, title_clean, candidate_price=price)
    return MarketSample(
        platform=platform,
        title=title_clean,
        price=round(float(price), 2),
        url=url,
        shop_name=shop_clean,
        relevance_score=score,
        is_outlier=False,
        excluded_by_user=False,
        note=note,
    )


class SmzdmSource(BasePriceSource):
    """什么值得买公开搜索爬虫 — 覆盖京东/天猫/拼多多等实时电商好价，对IT/办公商品准确率高。"""

    source_id = "smzdm"
    display_name = "什么值得买"
    description = "公开好价搜索，汇总京东/天猫/拼多多等主流电商实时成交价"
    homepage = "https://search.smzdm.com/"
    category = "全网比价"
    default_enabled = True

    def build_search_url(self, query: str) -> str:
        return f"https://search.smzdm.com/?c=home&s={quote(query)}&v=b"

    def build_fallback_urls(self, query: str) -> list[str]:
        return [f"https://search.smzdm.com/?c=faxian&s={quote(query)}"]

    def parse_html(
        self,
        content: str,
        sku: SkuItem,
        query: str = "",
    ) -> list[MarketSample]:
        if not content:
            return []
        soup = _make_soup(content)
        samples: list[MarketSample] = []
        seen_keys: set[tuple[str, float]] = set()

        # Primary SMZDM feed cards
        cards = soup.select(
            "li.feed-row-wide, ul#feed-main-list > li, .feed-block, .search-result-item"
        )
        for card in cards:
            title_anchor = card.select_one(
                "h5.feed-block-title a, .feed-block-title a, .feed-title a, h5 a"
            )
            if title_anchor is None:
                continue

            # Extract price from dedicated highlight element first
            price_elem = card.select_one(
                ".z-highlight, .feed-block-title .z-highlight, .z-price, .price"
            )
            price_text = price_elem.get_text(" ", strip=True) if price_elem else ""
            raw_title = title_anchor.get("title") or title_anchor.get_text(" ", strip=True)
            title = clean_text(str(raw_title))

            # Price may sit inside .z-highlight or trailing inside h5 text
            price = extract_price(price_text, allow_bare_number=True)
            if price is None:
                h5 = card.select_one("h5.feed-block-title, .feed-block-title, h5")
                if h5 is not None:
                    price = extract_price(h5.get_text(" ", strip=True), allow_bare_number=False)
            if price is None:
                price = extract_price(title, allow_bare_number=False)
            if price is None:
                continue

            href = normalize_url(str(title_anchor.get("href", "")), base_url=self.homepage)
            if not href:
                link_alt = card.select_one("a[href*='smzdm.com']")
                href = normalize_url(
                    str(link_alt.get("href", "")) if link_alt else "", base_url=self.homepage
                )

            # Extract source mall / shop name (e.g. 京东, 天猫精选)
            shop_elem = card.select_one(
                ".feed-block-extras a, .mall-label, .z-tag, .feed-link-btn-inner"
            )
            shop_name = ""
            if shop_elem is not None:
                shop_text = clean_text(shop_elem.get_text(" ", strip=True))
                if shop_text and shop_text not in ("去购买", "直达链接", "查看详情"):
                    shop_name = shop_text

            if not title:
                continue
            dedupe_key = (title.lower()[:60], price)
            if dedupe_key in seen_keys:
                continue
            seen_keys.add(dedupe_key)

            platform_label = f"{self.display_name}({shop_name})" if shop_name else self.display_name
            samples.append(
                _make_sample(
                    platform=platform_label,
                    title=title,
                    price=price,
                    url=href,
                    shop_name=shop_name or self.display_name,
                    sku=sku,
                )
            )

        return samples


class BaiduB2BSource(BasePriceSource):
    """百度爱采购公开搜索爬虫 — 面向企业采购/MRO工业品/办公耗材的B2B公开报价。"""

    source_id = "baidu_b2b"
    display_name = "百度爱采购"
    description = "百度B2B企业采购平台，适合办公耗材、MRO工业品及批量采购核价"
    homepage = "https://b2b.baidu.com/"
    category = "B2B采购"
    default_enabled = True

    def build_search_url(self, query: str) -> str:
        return f"https://b2b.baidu.com/s?q={quote(query)}&from=search"

    def _walk_product_dicts(self, obj: Any) -> list[dict[str, Any]]:
        """Recursively collect product item dicts inside window.pageData / __INITIAL_STATE__."""
        found: list[dict[str, Any]] = []
        stack: list[Any] = [obj]
        while stack:
            curr = stack.pop()
            if isinstance(curr, list):
                stack.extend(reversed(curr))
            elif isinstance(curr, dict):
                has_title = any(
                    isinstance(curr.get(k), str) and curr.get(k)
                    for k in ("fullName", "name", "title", "productName", "showTitle")
                )
                has_price = any(
                    curr.get(k) not in (None, "", 0)
                    for k in ("price", "priceStr", "formatPrice", "showPrice", "minPrice")
                )
                if has_title and has_price:
                    found.append(curr)
                else:
                    for val in reversed(list(curr.values())):
                        if isinstance(val, (dict, list)):
                            stack.append(val)
        return found

    def parse_html(
        self,
        content: str,
        sku: SkuItem,
        query: str = "",
    ) -> list[MarketSample]:
        if not content:
            return []

        samples: list[MarketSample] = []
        seen_keys: set[tuple[str, float]] = set()

        # Layer 1: Embedded SSR JSON (window.pageData / __INITIAL_STATE__)
        page_data = _extract_assigned_json(
            content,
            r"(?:window\.pageData|window\.__INITIAL_STATE__|var\s+pageData)\s*=",
        )
        if page_data is not None:
            for item in self._walk_product_dicts(page_data):
                raw_title = (
                    item.get("fullName")
                    or item.get("productName")
                    or item.get("name")
                    or item.get("title")
                    or item.get("showTitle")
                    or ""
                )
                title = clean_text(re.sub(r"<[^>]+>", "", str(raw_title)))
                raw_price = (
                    item.get("formatPrice")
                    or item.get("priceStr")
                    or item.get("showPrice")
                    or item.get("price")
                    or item.get("minPrice")
                    or ""
                )
                price = extract_price(str(raw_price), allow_bare_number=True)
                if not title or price is None:
                    continue

                raw_url = (
                    item.get("jumpUrl")
                    or item.get("detailUrl")
                    or item.get("url")
                    or item.get("link")
                    or ""
                )
                if not raw_url and item.get("id"):
                    raw_url = f"https://b2b.baidu.com/land?id={item['id']}"
                url = normalize_url(str(raw_url), base_url=self.homepage)

                shop_name = clean_text(
                    str(
                        item.get("providerName")
                        or item.get("companyName")
                        or item.get("shopName")
                        or item.get("provider")
                        or ""
                    )
                )

                dedupe_key = (title.lower()[:60], price)
                if dedupe_key in seen_keys:
                    continue
                seen_keys.add(dedupe_key)
                samples.append(
                    _make_sample(
                        platform=self.display_name,
                        title=title,
                        price=price,
                        url=url,
                        shop_name=shop_name or self.display_name,
                        sku=sku,
                    )
                )

        if samples:
            return samples

        # Layer 2: SSR HTML card fallback
        soup = _make_soup(content)
        cards = soup.select(
            ".s-product-item, .product-item, .b2b-product-card, .list-item, [data-product-id]"
        )
        for card in cards:
            title_el = card.select_one(
                ".p-card-name, .product-title, .title a, a[title], h3 a, h4 a"
            )
            price_el = card.select_one(".p-card-price, .product-price, .price, .p-num")
            if title_el is None or price_el is None:
                continue

            title = clean_text(str(title_el.get("title") or title_el.get_text(" ", strip=True)))
            price = extract_price(price_el.get_text(" ", strip=True), allow_bare_number=True)
            if not title or price is None:
                continue

            link_el = title_el if title_el.name == "a" else card.find("a", href=True)
            href = normalize_url(
                str(link_el.get("href", "")) if link_el else "", base_url=self.homepage
            )
            shop_el = card.select_one(".company-name, .provider-name, .shop-name, .p-card-company")
            shop_name = clean_text(shop_el.get_text(" ", strip=True)) if shop_el else ""

            dedupe_key = (title.lower()[:60], price)
            if dedupe_key in seen_keys:
                continue
            seen_keys.add(dedupe_key)
            samples.append(
                _make_sample(
                    platform=self.display_name,
                    title=title,
                    price=price,
                    url=href,
                    shop_name=shop_name or self.display_name,
                    sku=sku,
                )
            )

        return samples


class DangdangSource(BasePriceSource):
    """当当网公开搜索爬虫 — 静态SSR页面结构清晰，适合办公文具、耗材、图书及数码外设。"""

    source_id = "dangdang"
    display_name = "当当网"
    description = "公开商品搜索，覆盖办公文具、打印纸耗材、外设及日常用品"
    homepage = "https://search.dangdang.com/"
    category = "综合电商"
    default_enabled = True
    preferred_encodings = ("gb18030", "gbk", "utf-8")

    def build_search_url(self, query: str) -> str:
        encoded = quote(query, encoding="gbk", errors="ignore")
        if not encoded:
            encoded = quote(query)
        return f"https://search.dangdang.com/?key={encoded}&act=input"

    def parse_html(
        self,
        content: str,
        sku: SkuItem,
        query: str = "",
    ) -> list[MarketSample]:
        if not content:
            return []
        soup = _make_soup(content)
        samples: list[MarketSample] = []
        seen_keys: set[tuple[str, float]] = set()

        # Dangdang uses ul.bigimg li / ul.cloth_shoplist li / li with class starting with "line"
        items = soup.select(
            "ul.bigimg > li, ul.cloth_shoplist > li, ul#component_59 > li, li[ddt-pit]"
        )
        if not items:
            items = soup.find_all(
                "li", class_=lambda cls: bool(cls) and any(str(c).startswith("line") for c in (cls if isinstance(cls, list) else [cls]))
            )

        for item in items:
            name_anchor = item.select_one("p.name a, a.pic, .name a")
            if name_anchor is None:
                continue

            raw_title = name_anchor.get("title") or name_anchor.get_text(" ", strip=True)
            title = clean_text(str(raw_title))
            if not title:
                continue

            price_el = item.select_one(
                "span.search_now_price, span.price_n, p.price span.search_now_price, p.price span"
            )
            if price_el is None:
                continue
            price = extract_price(price_el.get_text(" ", strip=True), allow_bare_number=True)
            if price is None:
                continue

            href = normalize_url(str(name_anchor.get("href", "")), base_url=self.homepage)
            shop_el = item.select_one(
                "p.search_shangjia a[name='itemlist-shop-name'], p.search_shangjia a, .link a"
            )
            shop_name = clean_text(shop_el.get_text(" ", strip=True)) if shop_el else "当当自营"
            if not shop_name:
                shop_name = "当当自营"

            dedupe_key = (title.lower()[:60], price)
            if dedupe_key in seen_keys:
                continue
            seen_keys.add(dedupe_key)
            samples.append(
                _make_sample(
                    platform=self.display_name,
                    title=title,
                    price=price,
                    url=href,
                    shop_name=shop_name,
                    sku=sku,
                )
            )

        return samples


class SuningSource(BasePriceSource):
    """苏宁易购公开搜索爬虫 — 支持数码办公、IT设备及家用电器公开标价解析。"""

    source_id = "suning"
    display_name = "苏宁易购"
    description = "大型综合零售平台，适合电脑外设、数码办公及电器核价"
    homepage = "https://search.suning.com/"
    category = "综合电商"
    default_enabled = True

    def build_search_url(self, query: str) -> str:
        return f"https://search.suning.com/{quote(query)}/"

    def build_fallback_urls(self, query: str) -> list[str]:
        return [
            f"https://search.suning.com/emall/searchProductList.do?keyword={quote(query)}&ci=0&pg=01&cp=0&il=0&st=0&iy=0&isNoResult=0&n=1&paging=0&sub=0"
        ]

    def parse_html(
        self,
        content: str,
        sku: SkuItem,
        query: str = "",
    ) -> list[MarketSample]:
        if not content:
            return []
        soup = _make_soup(content)
        samples: list[MarketSample] = []
        seen_keys: set[tuple[str, float]] = set()

        # Layer 1: JSON-LD structured product data if present
        for prod in _extract_json_ld_products(soup):
            title = clean_text(str(prod.get("name", "")))
            offers = prod.get("offers")
            raw_price: Any = None
            raw_url: Any = prod.get("url", "")
            if isinstance(offers, dict):
                raw_price = offers.get("price") or offers.get("lowPrice")
                raw_url = raw_url or offers.get("url", "")
            elif isinstance(offers, list) and offers and isinstance(offers[0], dict):
                raw_price = offers[0].get("price") or offers[0].get("lowPrice")
            price = extract_price(str(raw_price or ""), allow_bare_number=True)
            if title and price is not None:
                url = normalize_url(str(raw_url), base_url=self.homepage)
                dedupe_key = (title.lower()[:60], price)
                if dedupe_key not in seen_keys:
                    seen_keys.add(dedupe_key)
                    samples.append(
                        _make_sample(
                            platform=self.display_name,
                            title=title,
                            price=price,
                            url=url,
                            shop_name="苏宁易购",
                            sku=sku,
                        )
                    )

        # Layer 2: Suning HTML product cards
        cards = soup.select("li.item-wrap, .product-box, ul.general > li, li[class*='basic']")
        for card in cards:
            title_anchor = card.select_one(
                ".title-selling-point a, a.sellPoint, .res-info .title-selling-point a, .product-title a"
            )
            if title_anchor is None:
                continue
            title = clean_text(
                str(title_anchor.get("title") or title_anchor.get_text(" ", strip=True))
            )
            if not title:
                continue

            # Check SSR price element and data-price attribute (never fabricate if dynamically empty)
            price_el = card.select_one(".def-price, .price-box .def-price, span.price, .price")
            price_text = ""
            if price_el is not None:
                price_text = (
                    str(price_el.get("data-price") or "")
                    or price_el.get_text(" ", strip=True)
                )
            if not price_text:
                price_text = str(card.get("data-price") or "")
            price = extract_price(price_text, allow_bare_number=True)
            if price is None:
                continue

            href = normalize_url(str(title_anchor.get("href", "")), base_url=self.homepage)
            shop_el = card.select_one(".store-stock a, .store-class a, .seller-name")
            shop_name = clean_text(shop_el.get_text(" ", strip=True)) if shop_el else "苏宁易购"

            dedupe_key = (title.lower()[:60], price)
            if dedupe_key in seen_keys:
                continue
            seen_keys.add(dedupe_key)
            samples.append(
                _make_sample(
                    platform=self.display_name,
                    title=title,
                    price=price,
                    url=href,
                    shop_name=shop_name or "苏宁易购",
                    sku=sku,
                )
            )

        return samples


_DOMAIN_PLATFORM_MAP: tuple[tuple[str, str], ...] = (
    ("jd.com", "京东"),
    ("tmall.com", "天猫"),
    ("taobao.com", "淘宝"),
    ("suning.com", "苏宁"),
    ("1688.com", "1688"),
    ("smzdm.com", "什么值得买"),
    ("b2b.baidu.com", "百度爱采购"),
    ("dangdang.com", "当当"),
    ("vip.com", "唯品会"),
    ("pinduoduo.com", "拼多多"),
    ("yangkeduo.com", "拼多多"),
    ("zol.com.cn", "中关村在线"),
    ("pconline.com.cn", "太平洋电脑网"),
    ("ehsy.com", "西域MRO"),
    ("zkh.com", "震坤行"),
    ("staples.cn", "史泰博"),
    ("stbchina.cn", "史泰博"),
    ("deli", "得力商城"),
)


def _decode_bing_redirect_url(raw_url: str) -> str:
    """Decode Bing `/ck/a?...&u=a1<base64>` click-tracking URLs into direct merchant URLs."""
    normalized = normalize_url(raw_url, base_url="https://cn.bing.com/")
    if not normalized:
        return ""
    parsed = urlparse(normalized)
    if "bing.com" in parsed.netloc and parsed.path.startswith("/ck/a"):
        qs = parse_qs(parsed.query)
        u_vals = qs.get("u")
        if u_vals:
            token = u_vals[0]
            if token.startswith("a1"):
                b64 = token[2:]
                # Pad base64url string
                b64 += "=" * (-len(b64) % 4)
                try:
                    decoded = base64.urlsafe_b64decode(b64).decode("utf-8", errors="ignore")
                    target = normalize_url(decoded)
                    if target:
                        return target
                except Exception:
                    pass
    return normalized


def _infer_merchant_from_url(url: str) -> str:
    host = urlparse(url).netloc.lower()
    for domain, label in _DOMAIN_PLATFORM_MAP:
        if domain in host:
            return label
    return host.replace("www.", "") if host else "全网电商"


class BingShoppingSource(BasePriceSource):
    """必应全网电商价格摘要聚合 — 作为兜底补充数据源，从公开网页摘要提取真实标价与链接。"""

    source_id = "bing_shopping"
    display_name = "全网电商搜索"
    description = "通过公开搜索引擎汇总京东/天猫/1688/MRO官网等网页公开价格，适合冷门工业品兜底"
    homepage = "https://cn.bing.com/"
    category = "全网聚合"
    default_enabled = True

    def build_search_url(self, query: str) -> str:
        enriched = f"{query} 价格 ¥ OR 元 京东 OR 天猫 OR 采购"
        return f"https://cn.bing.com/search?q={quote(enriched)}&setlang=zh-CN&cc=CN"

    def parse_html(
        self,
        content: str,
        sku: SkuItem,
        query: str = "",
    ) -> list[MarketSample]:
        if not content:
            return []
        soup = _make_soup(content)
        samples: list[MarketSample] = []
        seen_urls: set[str] = set()

        results = soup.select("ol#b_results > li.b_algo, li.b_algo")
        for res in results:
            link_el = res.select_one("h2 a[href]")
            if link_el is None:
                continue

            title = clean_text(link_el.get_text(" ", strip=True))
            url = _decode_bing_redirect_url(str(link_el.get("href", "")))
            if not title or not url or url in seen_urls:
                continue

            snippet_parts: list[str] = []
            for sel in (".b_caption p", ".b_algoSlug", ".b_factrow", ".b_paractl"):
                for elem in res.select(sel):
                    txt = clean_text(elem.get_text(" ", strip=True))
                    if txt:
                        snippet_parts.append(txt)
            snippet = " ".join(snippet_parts)

            # Extract explicit currency-marked prices only (never bare model numbers)
            prices = extract_prices_from_snippet(f"{title} {snippet}")
            if not prices:
                continue

            # If multiple prices exist in a snippet, choose the median-ish or closest reasonable one
            if len(prices) == 1:
                chosen_price = prices[0]
            elif sku.procurement_price > 0:
                # Prefer price in a sensible band rather than stray coupon/accessory mention
                chosen_price = min(
                    prices, key=lambda p: abs(p - sku.procurement_price) / max(sku.procurement_price, 1.0)
                )
            else:
                sorted_p = sorted(prices)
                chosen_price = sorted_p[len(sorted_p) // 2]

            merchant = _infer_merchant_from_url(url)
            seen_urls.add(url)
            samples.append(
                _make_sample(
                    platform=f"{self.display_name}({merchant})",
                    title=title,
                    price=chosen_price,
                    url=url,
                    shop_name=merchant,
                    sku=sku,
                )
            )

        return samples


# Ordered registry of all supported public market price sources
SOURCE_REGISTRY: dict[str, type[BasePriceSource]] = {
    SmzdmSource.source_id: SmzdmSource,
    BaiduB2BSource.source_id: BaiduB2BSource,
    DangdangSource.source_id: DangdangSource,
    SuningSource.source_id: SuningSource,
    BingShoppingSource.source_id: BingShoppingSource,
}


def list_available_sources() -> list[SourceInfo]:
    """Return metadata for all registered price sources in recommended priority order."""
    return [cls.get_info() for cls in SOURCE_REGISTRY.values()]


def get_default_source_ids() -> list[str]:
    """Return default enabled source IDs."""
    return [cls.source_id for cls in SOURCE_REGISTRY.values() if cls.default_enabled]


def create_source(
    source_id: str,
    config: Optional[SourceConfig] = None,
) -> BasePriceSource:
    """Instantiate a registered price source by its source_id."""
    if source_id not in SOURCE_REGISTRY:
        available = ", ".join(SOURCE_REGISTRY.keys())
        raise KeyError(f"未知的数据源ID '{source_id}'，可用数据源: {available}")
    return SOURCE_REGISTRY[source_id](config=config)
