"""Search query builder, CNY price extraction, accessory filtering, and relevance scoring."""

from __future__ import annotations

import html
import re
from typing import Optional
from urllib.parse import urljoin, urlparse

from src.core.schemas import SkuItem

# Brand alias pairs (Chinese <-> English/short forms) for accurate cross-language matching
BRAND_ALIASES: dict[str, tuple[str, ...]] = {
    "得力": ("得力", "deli"),
    "罗技": ("罗技", "logitech"),
    "联想": ("联想", "lenovo", "thinkpad"),
    "惠普": ("惠普", "hp", "hewlett-packard"),
    "公牛": ("公牛", "bull"),
    "3m": ("3m",),
    "戴尔": ("戴尔", "dell"),
    "华为": ("华为", "huawei"),
    "小米": ("小米", "xiaomi", "mi", "米家"),
    "佳能": ("佳能", "canon"),
    "爱普生": ("爱普生", "epson"),
    "飞利浦": ("飞利浦", "philips"),
    "三星": ("三星", "samsung"),
    "苹果": ("苹果", "apple"),
    "博世": ("博世", "bosch"),
    "施耐德": ("施耐德", "schneider"),
    "西门子": ("西门子", "siemens"),
    "晨光": ("晨光", "m&g", "mg"),
    "齐心": ("齐心", "comix"),
    "绿联": ("绿联", "ugreen"),
    "雷柏": ("雷柏", "rapoo"),
    "双飞燕": ("双飞燕", "a4tech"),
    "金士顿": ("金士顿", "kingston"),
    "闪迪": ("闪迪", "sandisk"),
    "西部数据": ("西部数据", "西数", "wd"),
    "希捷": ("希捷", "seagate"),
    "奔图": ("奔图", "pantum"),
    "兄弟": ("兄弟", "brother"),
    "理光": ("理光", "ricoh"),
    "施乐": ("施乐", "xerox", "富士施乐"),
    "格力": ("格力", "gree"),
    "美的": ("美的", "midea"),
    "海尔": ("海尔", "haier"),
    "霍尼韦尔": ("霍尼韦尔", "honeywell"),
    "德力西": ("德力西", "delixi"),
    "正泰": ("正泰", "chnt"),
    "世达": ("世达", "sata"),
    "史丹利": ("史丹利", "stanley"),
    "清风": ("清风", "app"),
    "维达": ("维达", "vinda"),
    "心相印": ("心相印",),
    "洁柔": ("洁柔",),
}

# Build reverse lookup: alias_lower -> tuple of all aliases in that brand family
_ALIAS_TO_FAMILY: dict[str, tuple[str, ...]] = {}
for _canonical, _aliases in BRAND_ALIASES.items():
    _norm_family = tuple(dict.fromkeys(a.lower() for a in _aliases))
    for _alias in _norm_family:
        _ALIAS_TO_FAMILY[_alias] = _norm_family

# Keywords indicating accessories, consumables, repairs, used goods, or non-item listings.
# Only penalized when the keyword is NOT present in the procurement SKU itself.
ACCESSORY_OR_JUNK_KEYWORDS: tuple[str, ...] = (
    "保护套",
    "保护壳",
    "手机壳",
    "电脑包",
    "内胆包",
    "收纳包",
    "贴膜",
    "钢化膜",
    "防窥膜",
    "键盘膜",
    "防尘罩",
    "防尘塞",
    "脚贴",
    "脚垫",
    "贴纸",
    "配件",
    "零件",
    "维修",
    "修理",
    "代修",
    "主板",
    "电池",
    "充电器",
    "充电线",
    "数据线",
    "电源适配器",
    "延长线",
    "接收器",
    "微动",
    "滚轮",
    "支架",
    "底座",
    "加粉",
    "碳粉",
    "墨粉",
    "芯片",
    "废粉盒",
    "替换装",
    "二手",
    "翻新",
    "九成新",
    "9成新",
    "95新",
    "99新",
    "闲置",
    "租赁",
    "出租",
    "样机",
    "模型",
    "空盒",
    "包装盒",
    "说明书",
    "定金",
    "订金",
    "补差价",
    "补运费",
    "邮费",
    "运费",
    "专拍",
)

# Strictly unwanted listing noise regardless of most SKUs (unless explicitly stated in SKU)
ALWAYS_DISCOUNT_NOISE_RE = re.compile(
    r"(?:满\s*[\d,.]+\s*元?\s*(?:减|立减|折|赠)\s*[\d,.]+\s*元?|"
    r"(?:领|可领|满减|立减|直降|优惠|省|返现|返|抵|券减|补贴)\s*[\d,.]+\s*元?(?:券|红包)?|"
    r"[\d,.]+\s*元(?:优惠券|无门槛券|代金券|券|定金|红包))",
    re.IGNORECASE,
)

# Marketing noise words stripped during tokenization
_STOP_WORDS = (
    "官方",
    "旗舰店",
    "自营",
    "正品",
    "行货",
    "包邮",
    "现货",
    "特价",
    "促销",
    "热卖",
    "新款",
    "全新",
    "全国联保",
    "顺丰",
    "京东",
    "天猫",
    "苏宁",
    "当当",
    "直发",
    "发货",
    "含税",
    "开票",
    "发票",
    "批发",
    "采购",
    "办公",
    "家用",
    "商用",
)

# Patterns for cleaning internal procurement annotations from SKU strings
_INTERNAL_ANNOTATION_RE = re.compile(
    r"[\(（\[【][^\)）\]】]{0,18}(?:集采|采购|紧急|备品|内部|协议|招标|含税|不含税|直采|统采)[^\)）\]】]{0,18}[\)）\]】]"
)
_BRACKET_EMPTY_RE = re.compile(r"[\(（\[【]\s*[\)）\]】]")

# Regex patterns for CNY price extraction
_WAN_PREFIX_RE = re.compile(r"(?:¥|￥|RMB|CNY)\s*(\d+(?:\.\d{1,4})?)\s*万", re.IGNORECASE)
_WAN_SUFFIX_RE = re.compile(r"(\d+(?:\.\d{1,4})?)\s*万元")
_RANGE_CURRENCY_PREFIX_RE = re.compile(
    r"(?:¥|￥|RMB|CNY)\s*([\d,]+(?:\.\d{1,2})?)\s*[-~～至到]\s*(?:¥|￥|RMB|CNY)?\s*([\d,]+(?:\.\d{1,2})?)",
    re.IGNORECASE,
)
_RANGE_CURRENCY_SUFFIX_RE = re.compile(
    r"([\d,]+(?:\.\d{1,2})?)\s*[-~～至到]\s*([\d,]+(?:\.\d{1,2})?)\s*元"
)
_CURRENCY_PREFIX_RE = re.compile(
    r"(?:¥|￥|RMB|CNY|人民币)\s*([\d,]+(?:\.\d{1,2})?)",
    re.IGNORECASE,
)
_PRICE_LABEL_RE = re.compile(
    r"(?:到手价|券后价|参考价|活动价|促销价|优惠价|特价|现价|售价|单价|价格|批发价|报价|实付|仅需|低至)"
    r"\s*[:：约]?\s*(?:¥|￥|RMB|CNY)?\s*([\d,]+(?:\.\d{1,2})?)",
    re.IGNORECASE,
)
_CURRENCY_SUFFIX_RE = re.compile(
    r"(?<![A-Za-z0-9.])([\d,]+(?:\.\d{1,2})?)\s*元(?:\s*/\s*[\u4e00-\u9fffA-Za-z]{1,4})?"
)
_BARE_RANGE_RE = re.compile(
    r"^\s*([\d,]+(?:\.\d{1,2})?)\s*[-~～至到]\s*([\d,]+(?:\.\d{1,2})?)\s*(?:起)?\s*$"
)
_BARE_NUMBER_RE = re.compile(r"^\s*([\d,]+(?:\.\d{1,2})?)\s*(?:起)?\s*$")

# Alphanumeric model/spec tokens (e.g., M330, CF283A, E14, 70g, A4, N95, GN-607, 9501V+, 3M)
_MODEL_TOKEN_RE = re.compile(
    r"(?<![A-Za-z0-9])("
    r"[A-Za-z]{1,6}[-_/]?\d+[A-Za-z0-9+\-]*"  # M330, CF283A, E14, A4, N95, GN-607
    r"|\d+[A-Za-z]+[A-Za-z0-9+\-]*"  # 70g, 3M, 500ml, 16GB, 256G, 9501V+
    r"|[A-Za-z]{3,16}"  # ThinkPad, Logitech, Pro, Plus
    r")(?![A-Za-z0-9])"
)
_CN_CHUNK_RE = re.compile(r"[\u4e00-\u9fff]+")

_MAX_VALID_PRICE = 10_000_000.0
_MIN_VALID_PRICE = 0.01


def clean_text(text: str) -> str:
    """Unescape HTML entities and normalize whitespace."""
    if not text:
        return ""
    unescaped = html.unescape(text)
    cleaned = re.sub(r"[\r\n\t\u00a0\u3000]+", " ", unescaped)
    return re.sub(r"\s{2,}", " ", cleaned).strip()


def normalize_url(url: str, base_url: str = "") -> str:
    """Normalize relative or protocol-relative URLs to full http(s) URLs."""
    raw = (url or "").strip()
    if not raw or raw.startswith(("#", "javascript:", "mailto:", "data:")):
        return ""
    if raw.startswith("//"):
        raw = "https:" + raw
    elif base_url and not raw.startswith(("http://", "https://")):
        raw = urljoin(base_url, raw)

    parsed = urlparse(raw)
    if parsed.scheme not in ("http", "https") or not parsed.netloc:
        return ""
    return raw


def _parse_float(num_str: str) -> Optional[float]:
    try:
        value = float(num_str.replace(",", "").strip())
    except (ValueError, AttributeError):
        return None
    if _MIN_VALID_PRICE <= value <= _MAX_VALID_PRICE:
        return round(value, 2)
    return None


def _resolve_range_price(low_str: str, high_str: str) -> Optional[float]:
    low = _parse_float(low_str)
    high = _parse_float(high_str)
    if low is None:
        return high
    if high is None:
        return low
    if high < low:
        low, high = high, low
    # For normal B2B tier ranges (e.g., 120-150), use midpoint;
    # for distorted sample-to-unit ranges (e.g., 1-500), avoid pulling toward 1.
    if low < 5.0 and high >= 20.0:
        return round(high, 2)
    if high <= low * 3.0:
        return round((low + high) / 2.0, 2)
    return round(low, 2)


def extract_price(text: str, allow_bare_number: bool = True) -> Optional[float]:
    """Robustly extract a single CNY price from messy HTML/text or dedicated price cells.

    Prioritizes explicit currency markers (¥, ￥, RMB, CNY, 元, 到手价/券后价) and strips
    coupon/discount phrases (e.g. '满100减20', '领20元券') so product specs like '70g',
    '500张', or 'M330' are never mistaken for prices.
    """
    cleaned = clean_text(text)
    if not cleaned:
        return None

    # Strip promotional coupon clauses before searching for currency-marked prices
    sanitized = ALWAYS_DISCOUNT_NOISE_RE.sub(" ", cleaned)

    # 1. Price expressed in 万元 / ¥x万
    for pattern in (_WAN_PREFIX_RE, _WAN_SUFFIX_RE):
        m = pattern.search(sanitized)
        if m:
            val = _parse_float(m.group(1))
            if val is not None:
                scaled = round(val * 10000.0, 2)
                if _MIN_VALID_PRICE <= scaled <= _MAX_VALID_PRICE:
                    return scaled

    # 2. Explicit price ranges with currency markers (e.g. ¥120.00 - ¥150.00, 120~150元)
    for pattern in (_RANGE_CURRENCY_PREFIX_RE, _RANGE_CURRENCY_SUFFIX_RE):
        m = pattern.search(sanitized)
        if m:
            val = _resolve_range_price(m.group(1), m.group(2))
            if val is not None:
                return val

    # 3. Price label prefix (到手价69元 / 券后价¥199 / 单价：25.5)
    m = _PRICE_LABEL_RE.search(sanitized)
    if m:
        val = _parse_float(m.group(1))
        if val is not None:
            return val

    # 4. Explicit currency symbol prefix (¥129.00, ￥1,299, RMB 88)
    m = _CURRENCY_PREFIX_RE.search(sanitized)
    if m:
        val = _parse_float(m.group(1))
        if val is not None:
            return val

    # 5. Explicit currency suffix (129元, 25.8元/包)
    m = _CURRENCY_SUFFIX_RE.search(sanitized)
    if m:
        val = _parse_float(m.group(1))
        if val is not None:
            return val

    # 6. Bare numeric strings (only when string is purely numeric, e.g. from price DOM/JSON)
    if allow_bare_number:
        m = _BARE_RANGE_RE.match(cleaned)
        if m:
            val = _resolve_range_price(m.group(1), m.group(2))
            if val is not None:
                return val
        m = _BARE_NUMBER_RE.match(cleaned)
        if m:
            val = _parse_float(m.group(1))
            if val is not None:
                return val

    return None


def extract_prices_from_snippet(text: str) -> list[float]:
    """Extract all explicit CNY prices from a search engine result title/snippet.

    Never parses bare numbers, preventing model numbers or specs from turning into prices.
    """
    cleaned = clean_text(text)
    if not cleaned:
        return []

    sanitized = ALWAYS_DISCOUNT_NOISE_RE.sub(" ", cleaned)
    found: list[float] = []

    def _add(val: Optional[float]) -> None:
        if val is not None and val not in found:
            found.append(val)

    for m in _WAN_PREFIX_RE.finditer(sanitized):
        val = _parse_float(m.group(1))
        if val is not None:
            _add(round(val * 10000.0, 2))

    for m in _WAN_SUFFIX_RE.finditer(sanitized):
        val = _parse_float(m.group(1))
        if val is not None:
            _add(round(val * 10000.0, 2))

    for m in _PRICE_LABEL_RE.finditer(sanitized):
        _add(_parse_float(m.group(1)))

    for m in _CURRENCY_PREFIX_RE.finditer(sanitized):
        _add(_parse_float(m.group(1)))

    for m in _CURRENCY_SUFFIX_RE.finditer(sanitized):
        _add(_parse_float(m.group(1)))

    return found


def _clean_query_segment(text: str) -> str:
    cleaned = clean_text(text)
    cleaned = _INTERNAL_ANNOTATION_RE.sub(" ", cleaned)
    cleaned = _BRACKET_EMPTY_RE.sub(" ", cleaned)
    # Replace decorative slashes/brackets with spaces while keeping model hyphens (GN-607)
    cleaned = re.sub(r"[【】\[\]（）()|｜/\\,，;；]+", " ", cleaned)
    return re.sub(r"\s{2,}", " ", cleaned).strip()


def _strip_covered_token(piece: str, seen_tok: str) -> str:
    """Remove an already-included token from `piece` without breaking larger ASCII words."""
    if not piece or not seen_tok:
        return piece
    if piece.lower() == seen_tok.lower():
        return ""
    if len(seen_tok) < 2:
        return piece
    if re.search(r"[\u4e00-\u9fff]", seen_tok):
        # CJK brand/word (e.g., "罗技" inside "罗技无线静音鼠标")
        pattern = re.compile(re.escape(seen_tok), re.IGNORECASE)
    else:
        # ASCII/alphanumeric model/spec (e.g., "M330" inside "罗技M330鼠标", but not "A4" in "A40")
        pattern = re.compile(
            rf"(?<![A-Za-z0-9]){re.escape(seen_tok)}(?![A-Za-z0-9])",
            re.IGNORECASE,
        )
    return pattern.sub(" ", piece)


def _dedupe_join(parts: list[str]) -> str:
    """Join query parts while removing tokens already covered by earlier segments."""
    result: list[str] = []
    seen_tokens: list[str] = []
    for raw_part in parts:
        part = _clean_query_segment(raw_part)
        if not part:
            continue
        sub_tokens = part.split()
        kept: list[str] = []
        for tok in sub_tokens:
            reduced = tok
            for prev in seen_tokens:
                reduced = _strip_covered_token(reduced, prev)
                if not reduced.strip():
                    break
            for sub in reduced.split():
                sub_clean = sub.strip("-_+")
                if not sub_clean:
                    continue
                if sub_clean.lower() not in {t.lower() for t in seen_tokens}:
                    kept.append(sub_clean)
                    seen_tokens.append(sub_clean)
        if kept:
            result.append(" ".join(kept))
    return re.sub(r"\s{2,}", " ", " ".join(result)).strip()


def build_search_queries(sku: SkuItem) -> list[str]:
    """Build an ordered list of search queries from most specific to broader fallback.

    Strategy:
      1. Primary: brand + spec/model + name (deduplicated, cleaned of internal procurement notes)
      2. Fallback 1: brand + name (or brand + spec if spec is a strong model code)
      3. Fallback 2: name + spec, or sku_code when name is very short
    """
    brand = _clean_query_segment(sku.brand)
    name = _clean_query_segment(sku.name)
    spec = _clean_query_segment(sku.spec)
    sku_code = _clean_query_segment(sku.sku_code)

    candidates: list[str] = []

    def _add_candidate(q: str) -> None:
        q = q.strip()
        # Keep queries reasonably concise for e-commerce search boxes
        if len(q) > 48:
            q = q[:48].rsplit(" ", 1)[0].strip() or q[:48].strip()
        if q and q not in candidates:
            candidates.append(q)

    # Primary: brand + spec + name when spec is compact (<= 16 chars), else brand + name + spec
    if spec and len(spec) <= 16:
        _add_candidate(_dedupe_join([brand, spec, name]))
    else:
        _add_candidate(_dedupe_join([brand, name, spec]))

    # Secondary: brand + name (drops verbose spec details that can cause 0 hits)
    if brand and name:
        _add_candidate(_dedupe_join([brand, name]))

    # Secondary alt: brand + model code (very effective for IT/MRO like "惠普 CF283A", "罗技 M330")
    model_codes = extract_model_codes(f"{spec} {name}")
    if brand and model_codes:
        _add_candidate(_dedupe_join([brand, model_codes[0]]))

    # Tertiary: name alone or sku_code if name is too short
    if name:
        _add_candidate(name)
    if len(name) < 2 and sku_code:
        _add_candidate(_dedupe_join([brand, sku_code]))

    return candidates or ([sku_code] if sku_code else [])


def build_search_query(sku: SkuItem) -> str:
    """Return the primary search query string for a SKU."""
    queries = build_search_queries(sku)
    return queries[0] if queries else sku.search_keywords()


def extract_model_codes(text: str) -> list[str]:
    """Extract normalized alphanumeric model/specification tokens from text."""
    if not text:
        return []
    tokens: list[str] = []
    generic_ignore = {
        "the",
        "and",
        "for",
        "with",
        "new",
        "pro",
        "max",
        "mini",
        "plus",
        "sku",
        "pcs",
        "set",
        "box",
        "usb",
        "led",
        "rgb",
    }
    for m in _MODEL_TOKEN_RE.finditer(text):
        raw_tok = m.group(1).strip("-_/")
        norm = raw_tok.lower()
        if len(norm) < 2 or norm in generic_ignore:
            continue
        if norm not in tokens:
            tokens.append(norm)
    return tokens


def _expand_brand_aliases(brand: str) -> tuple[str, ...]:
    b = _clean_query_segment(brand).lower()
    if not b:
        return ()
    if b in _ALIAS_TO_FAMILY:
        return _ALIAS_TO_FAMILY[b]
    for alias, family in _ALIAS_TO_FAMILY.items():
        if alias in b:
            return family
    return (b,)


def _extract_cn_ngrams(text: str) -> set[str]:
    """Extract Chinese bigrams (and single chars for 1-char chunks) after removing stop words."""
    cleaned = text
    for sw in _STOP_WORDS:
        cleaned = cleaned.replace(sw, " ")
    grams: set[str] = set()
    for chunk in _CN_CHUNK_RE.findall(cleaned):
        if len(chunk) == 1:
            grams.add(chunk)
        else:
            for i in range(len(chunk) - 1):
                grams.add(chunk[i : i + 2])
    return grams


def _find_unwanted_accessory_keyword(sku_text: str, candidate_title: str) -> Optional[str]:
    """Return the first accessory/used/junk keyword present in candidate but absent in SKU."""
    sku_lower = sku_text.lower()
    cand_lower = candidate_title.lower()
    for kw in ACCESSORY_OR_JUNK_KEYWORDS:
        if kw in cand_lower and kw not in sku_lower:
            return kw
    return None


def compute_relevance_score(
    sku: SkuItem,
    candidate_title: str,
    candidate_price: Optional[float] = None,
) -> tuple[float, str]:
    """Compute a 0.0-1.0 relevance score comparing a candidate market listing to a SKU.

    Returns:
        (score, note): relevance score rounded to 3 decimals and optional diagnostic note
        (e.g., accessory warning or model mismatch note).
    """
    title_clean = clean_text(candidate_title)
    if not title_clean:
        return 0.0, "标题为空"

    title_lower = title_clean.lower()
    sku_full_text = f"{sku.brand} {sku.name} {sku.spec} {sku.remark}"
    notes: list[str] = []

    # 1. Brand score (weight up to 0.25 if SKU specifies a brand)
    brand_aliases = _expand_brand_aliases(sku.brand)
    has_brand = bool(brand_aliases)
    brand_score = 0.0
    if has_brand:
        if any(alias in title_lower for alias in brand_aliases):
            brand_score = 1.0
        else:
            # Check if candidate explicitly mentions a different well-known brand
            other_brand_hit = False
            for alias, family in _ALIAS_TO_FAMILY.items():
                if family != brand_aliases and len(alias) >= 2 and alias in title_lower:
                    other_brand_hit = True
                    break
            brand_score = 0.0 if other_brand_hit else 0.2
            if other_brand_hit:
                notes.append("品牌不一致")

    # 2. Model / spec code score (weight up to 0.40 if SKU contains alphanumeric codes)
    sku_models = extract_model_codes(f"{sku.spec} {sku.name}")
    # Exclude brand aliases from model codes so we don't double-count brand
    if brand_aliases:
        sku_models = [m for m in sku_models if m not in brand_aliases]
    has_models = bool(sku_models)
    model_score = 0.0
    if has_models:
        matched_models = 0
        compact_title = re.sub(r"[\s\-_/]+", "", title_lower)
        for code in sku_models:
            compact_code = re.sub(r"[\s\-_/]+", "", code)
            if code in title_lower or (len(compact_code) >= 3 and compact_code in compact_title):
                matched_models += 1
        model_score = matched_models / len(sku_models)
        if matched_models == 0:
            notes.append("未匹配到型号/规格代码")

    # 3. Chinese name keyword / bigram overlap score (strip internal procurement tags)
    clean_sku_name = _clean_query_segment(sku.name)
    clean_sku_spec = _clean_query_segment(sku.spec)
    sku_cn_grams = _extract_cn_ngrams(f"{clean_sku_name} {clean_sku_spec}")
    title_cn_grams = _extract_cn_ngrams(title_clean)
    if sku_cn_grams:
        overlap = len(sku_cn_grams & title_cn_grams)
        # Also give partial character recall when bigrams split differently
        sku_chars = set("".join(_CN_CHUNK_RE.findall(clean_sku_name)))
        title_chars = set("".join(_CN_CHUNK_RE.findall(title_clean)))
        char_recall = (len(sku_chars & title_chars) / len(sku_chars)) if sku_chars else 0.0
        bigram_recall = overlap / len(sku_cn_grams)
        text_score = 0.7 * bigram_recall + 0.3 * char_recall
    else:
        # Pure English/alphanumeric SKU name
        sku_words = set(re.findall(r"[a-z0-9]{2,}", clean_sku_name.lower()))
        title_words = set(re.findall(r"[a-z0-9]{2,}", title_lower))
        text_score = (len(sku_words & title_words) / len(sku_words)) if sku_words else 0.5

    # Weighted blend depending on available signals
    if has_brand and has_models:
        score = 0.25 * brand_score + 0.40 * model_score + 0.35 * text_score
    elif has_models:
        score = 0.50 * model_score + 0.50 * text_score
    elif has_brand:
        score = 0.35 * brand_score + 0.65 * text_score
    else:
        score = text_score

    # Strong boost if exact brand AND primary model code both match
    if has_brand and brand_score >= 1.0 and has_models and model_score >= 0.5:
        score = min(1.0, score + 0.12)

    # 4. Accessory / used / deposit / non-product keyword penalty
    unwanted_kw = _find_unwanted_accessory_keyword(sku_full_text, title_clean)
    if unwanted_kw:
        score *= 0.22
        notes.append(f"疑似配件/非整机({unwanted_kw})")

    # 5. Severe price-order-of-magnitude sanity hint (only soft adjustment when procurement_price > 0)
    if (
        candidate_price is not None
        and candidate_price > 0
        and sku.procurement_price > 0
        and unwanted_kw is None
    ):
        ratio = candidate_price / sku.procurement_price
        if ratio < 0.08 or ratio > 12.0:
            score *= 0.55
            notes.append("价差悬殊(疑似规格或包装单位不同)")

    final_score = round(max(0.0, min(1.0, score)), 3)
    return final_score, "；".join(notes)
