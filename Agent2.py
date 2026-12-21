"""Smart Shopping Agent (Bangladesh).
Run: python -m streamlit run Agent2.py
"""
import csv
import io
import json
import os
import re
import time
import urllib.request

import streamlit as st
from ddgs import DDGS
from google import genai
from google.genai import errors, types

MODEL = "gemini-3.5-flash-lite"
FALLBACK_MODELS = [MODEL, "gemini-3.1-flash-lite", MODEL]
RULES = """You are a careful shopping agent for Bangladesh. Use ONLY the search results given in the message.
Prefer specific product pages over category pages.
Copy each absolute HTTP(S) URL exactly from those results.
If a result has no absolute HTTP(S) URL, set url to "Not found"; never use search-engine redirect URLs.
Match the exact size, wattage, packaging and origin requested.
Never invent prices, stock, ratings, reviews, warranty, return policy or links.
Use null for unknown numeric values and "Not found" for unknown text.
Flag prices far below official ones as possible fakes.
Write in English. Reply ONLY with JSON inside <json></json> tags:
{
 "verdict": "short advice with price-range, top-N and requested-item coverage",
 "comparison": "short comparison of the products",
 "products": [{
   "name": "", "brand": "", "category": "", "result_type": "product|category",
   "shop": "", "price_bdt": 0, "delivery_bdt": 0,
   "total_cost_bdt": 0, "stock": "", "warranty": "", "return_policy": "",
   "rating": 0, "review_count": 0, "reviews": "",
   "requirement_match": 0, "pros": "", "cons": "",
   "risk": "Low|Medium|High", "url": ""
 }]
}
Return exactly __TOP_COUNT__ specific products, best first, when enough relevant
specific products exist. If the user requested multiple items, cover each item when
results allow; do not let one item dominate. If an optional category conflicts with the
requested items, prioritize the requested items. Select the best options from the provided
product links, prioritizing requirement match, price within the requested range,
ratings, warranty, and seller risk. If nothing fits the price range or all requirements
exactly, still list the closest specific products and clearly say which requirement or
price is not met. requirement_match is 0-100 based only on the provided results. rating
is 0-5 and review_count is an integer. Extract brand and category only when they are
explicitly present in the results; otherwise use "Not found". Set result_type to
"product" for specific products and "category" for category, tag, collection,
brand-store, wholesale or search-result pages; never present those pages as specific
products. If no specific products exist, return products: [] and explain the limitation.
Do not invent product details or claim what the whole market costs; speak only about
these results."""


def load_api_key():
    key = os.getenv("GEMINI_API_KEY", "")
    if key:
        return key
    try:
        return st.secrets["GEMINI_API_KEY"]
    except (KeyError, FileNotFoundError):
        return ""


def normalize_search_url(value):
    href = str(value or "").strip()
    if href.startswith("//"):
        href = "https:" + href
    if not href.startswith(("http://", "https://")):
        return ""
    lowered = href.lower()
    redirect_markers = (
        "search.brave.com/go/",
        "duckduckgo.com/l/",
        "duckduckgo.com/y.js",
        "bing.com/ck/",
        "bing.com/aclick",
        "google.com/url?",
    )
    if any(marker in lowered for marker in redirect_markers):
        return ""
    return href


def requested_terms(product):
    text = str(product or "").strip()
    if not text:
        return []
    parts = [
        part.strip()
        for part in re.split(r"\s+and\s+|\s*\+\s*|,", text, flags=re.I)
        if part.strip()
    ]
    if len(parts) < 2:
        return [text]
    noun = re.search(
        r"\b(charger|cable|case|cover|phone|watch|speaker|headphone|earphone)\b",
        parts[0],
        re.I,
    )
    prefix = parts[0][:noun.start()] if noun else ""
    terms = []
    for index, part in enumerate(parts):
        if index and prefix and not re.search(r"\b(type|usb)\b", part, re.I):
            part = prefix + part
        terms.append(part)
    return list(dict.fromkeys(terms))


def web_search(product, needs, log, max_price, min_price=0, category=""):
    terms = requested_terms(product) or [product]
    queries = []
    for term in terms:
        if min_price:
            price_query = f"{term} {min_price} to {max_price} taka"
        else:
            price_query = f"{term} under {max_price} taka"
        queries.extend([
            f"{term} price in Bangladesh",
            f"{price_query} Daraz",
            f"{price_query} AliExpress",
        ])
        if len(terms) == 1 or re.search(r"charger|adapter", term, re.I):
            queries.append(f"{term} {needs} price BDT".strip())
    if category and len(terms) == 1:
        queries.append(f"{product} {category} price in Bangladesh")
    queries.append(f"{product} review Bangladesh")
    queries = list(dict.fromkeys(queries))
    found = {}
    for query in queries:
        st.write(f"Searching: {query}")
        start = time.perf_counter()
        results = []
        note = "OK"
        try:
            results = list(DDGS().text(query, max_results=8))
        except Exception as error:
            note = str(error)[:80]
        log.append({
            "Step": f"Search: {query}",
            "Seconds": round(time.perf_counter() - start, 2),
            "Results": len(results),
            "Status": note,
        })
        for result in results:
            if not isinstance(result, dict):
                continue
            normalized = dict(result)
            href = normalize_search_url(normalized.get("href"))
            normalized["href"] = href
            key = href or f"{normalized.get('title', '')}|{normalized.get('body', '')}"
            if key != "|":
                found[key] = normalized
    return list(found.values())


def run_agent(query, product, needs, log, max_price, api_key, top_count=3, min_price=0, category=""):
    results = web_search(product, needs, log, max_price, min_price, category)
    if not results:
        details = "; ".join(
            f"{entry['Step']}: {entry['Status']}" for entry in log
        )
        raise RuntimeError(f"Web search returned no usable results. {details}")
    context = "\n\n".join(
        f"{result.get('title', '')}\n{result.get('href', '')}\n{result.get('body', '')}"
        for result in results
    )
    client = genai.Client(api_key=api_key)
    rules = RULES.replace("__TOP_COUNT__", str(top_count))
    sources = [
        (result.get("title", ""), result.get("href", ""))
        for result in results if result.get("href")
    ]
    for attempt, model in enumerate(FALLBACK_MODELS):
        st.write(f"Analysing with {model}")
        start = time.perf_counter()
        try:
            reply = client.models.generate_content(
                model=model,
                contents=f"{query}\n\nSearch results:\n{context}",
                config=types.GenerateContentConfig(system_instruction=rules),
            )
        except errors.APIError as error:
            log.append({
                "Step": f"AI: {model}",
                "Status": f"HTTP {error.code}" if error.code else "Error",
                "Seconds": round(time.perf_counter() - start, 2),
            })
            if error.code == 429 or attempt == len(FALLBACK_MODELS) - 1:
                raise
            if error.code in {500, 502, 503, 504}:
                time.sleep(5)
                continue
            raise
        else:
            log.append({
                "Step": f"AI: {model}",
                "Status": "OK",
                "Seconds": round(time.perf_counter() - start, 2),
            })
            return reply.text or "", sources, results
    raise RuntimeError("AI request failed")


def load_time(url):
    start = time.perf_counter()
    try:
        request = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(request, timeout=10) as page:
            page.read()
    except Exception:
        return None
    return round(time.perf_counter() - start, 2)


def parse(text):
    match = re.search(r"<json>(.*?)</json>", text or "", re.S)
    if not match:
        return None
    try:
        data = json.loads(match.group(1))
    except json.JSONDecodeError:
        return None
    return data if isinstance(data, dict) else None


def product_key(item):
    url = normalize_search_url(item.get("url") or item.get("href"))
    if url:
        return url.rstrip("/").lower()
    name = str(item.get("name") or item.get("title") or "").strip().lower()
    return re.sub(r"\s+", " ", name)


def category_page_markdown(item):
    title = str(item.get("name") or item.get("title") or "Category page")
    url = normalize_search_url(item.get("url") or item.get("href"))
    return f"- [{title}]({url})" if url else f"- {title}"


def is_category_page(item):
    if str(item.get("result_type") or "").strip().lower() == "category":
        return True
    url = normalize_search_url(item.get("url") or item.get("href")).lower()
    name = str(item.get("name") or item.get("title") or "").lower()
    url_markers = (
        "/tag/", "/tags/", "/collections/", "/category/", "/categories/",
        "/brand/", "/w/", "/easysale/", "/search", "wholesale", "a.aliexpress.com",
    )
    name_markers = (
        "category", "collection", "tag page", "brand store", "online shopping for popular",
    )
    path = re.sub(r"^https?://[^/]+", "", url).strip("/")
    raw_result = bool(item.get("href")) or item.get("source_type") == "search_result"
    generic_category = (
        raw_result
        and "price in bangladesh" in name
        and re.search(r"charger|cable|case|cover|phone|watch|speaker", path)
        and not re.search(r"\d", path)
    )
    return (
        any(marker in url for marker in url_markers)
        or any(marker in name for marker in name_markers)
        or bool(generic_category)
    )


def shop_from_url(url):
    if not url:
        return "Not found"
    host = re.sub(r"^https?://", "", url).split("/", 1)[0].lower()
    if host.startswith("www."):
        host = host[4:]
    return host or "Not found"


def search_result_product(result):
    title = str(result.get("title") or "").strip()
    body = str(result.get("body") or "").strip()
    if not title and not body:
        return {}
    url = normalize_search_url(result.get("href"))
    return {
        "name": title or body or "Search result",
        "brand": "Not found",
        "category": "Not found",
        "result_type": "category" if is_category_page({"title": title, "href": url}) else "product",
        "shop": shop_from_url(url),
        "price_bdt": None,
        "delivery_bdt": None,
        "total_cost_bdt": None,
        "stock": "Not found",
        "warranty": "Not found",
        "return_policy": "Not found",
        "rating": None,
        "review_count": None,
        "reviews": "Not found",
        "requirement_match": None,
        "pros": "",
        "cons": "Only search-result details are available; verify the product page.",
        "risk": "Unknown",
        "url": url or "Not found",
        "source_type": "search_result",
    }


def item_matches(item, requested_item):
    nouns = re.findall(
        r"\b(charger|cable|case|cover|phone|watch|speaker|headphone|earphone)",
        requested_item,
        re.I,
    )
    text = " ".join(
        str(item.get(field) or "")
        for field in ("name", "title", "url", "href", "body")
    ).lower()
    if nouns:
        return any(noun.lower() in text for noun in nouns)
    return requested_item.strip().lower() in text


def missing_requested_items(products, requested_items):
    return [
        term for term in requested_items or []
        if not any(item_matches(item, term) for item in products)
    ]


def select_products(ai_products, search_results, top_count, requested_items=None):
    requested_items = requested_items or []
    candidates = []
    category_pages = []
    seen = set()
    category_seen = set()

    def add_candidate(item, fallback=False):
        if not isinstance(item, dict):
            return
        key = product_key(item)
        if not key:
            return
        if is_category_page(item):
            if key not in category_seen:
                category_seen.add(key)
                category_pages.append(item)
            return
        if key in seen:
            return
        seen.add(key)
        item = dict(item)
        item["result_type"] = "product"
        item["source_type"] = "search_result" if fallback else "ai_extraction"
        candidates.append(item)

    for item in ai_products:
        add_candidate(item)
    for result in search_results:
        add_candidate(search_result_product(result), fallback=True)

    selected = []
    remaining = candidates
    while remaining and len(selected) < top_count:
        missing = missing_requested_items(selected, requested_items)
        index = 0
        if missing:
            index = next(
                (
                    candidate_index
                    for candidate_index, item in enumerate(remaining)
                    if any(item_matches(item, term) for term in missing)
                ),
                0,
            )
        selected.append(remaining.pop(index))
    fallback_count = sum(
        item.get("source_type") == "search_result" for item in selected
    )
    return selected, category_pages, fallback_count


def as_number(value):
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip()
    if not text or text.lower() in {"not found", "unknown", "none", "n/a", "na"}:
        return None
    match = re.search(r"-?\d[\d,]*(?:\.\d+)?", text)
    if not match:
        return None
    try:
        return float(match.group(0).replace(",", ""))
    except ValueError:
        return None


def has_text(value):
    return value is not None and str(value).strip().lower() not in {
        "", "not found", "unknown", "none", "n/a", "na",
    }


def format_money(value):
    return f"Tk {value:,.0f}" if value is not None else "Not found"


def cost_for_ranking(item):
    total = item.get("total_cost_bdt")
    price = item.get("price_bdt")
    if total is not None and total > 0:
        return total, "total"
    if price is not None and price > 0:
        return price, "price"
    return None, "unknown"


def rank_products(products, min_price, max_price, sort_by="Best match"):
    normalized = []
    for product in products:
        item = dict(product)
        price = as_number(item.get("price_bdt"))
        delivery = as_number(item.get("delivery_bdt"))
        total = as_number(item.get("total_cost_bdt"))
        if price is not None and price <= 0:
            price = None
        if total is not None and total <= 0:
            total = None
        if total is None and price is not None and delivery is not None:
            total = price + delivery
        requirement = as_number(item.get("requirement_match"))
        rating = as_number(item.get("rating"))
        review_count = as_number(item.get("review_count"))
        if rating is not None and rating <= 0:
            rating = None
        risk = str(item.get("risk") or "Unknown").strip().title()
        if risk not in {"Low", "Medium", "High"}:
            risk = "Unknown"
        brand = str(item.get("brand") or "").strip()
        category = str(item.get("category") or "").strip()
        item.update({
            "brand": brand if has_text(brand) else "Not found",
            "category": category if has_text(category) else "Not found",
            "price_bdt": price,
            "delivery_bdt": delivery,
            "total_cost_bdt": total,
            "requirement_match": max(0, min(100, requirement)) if requirement is not None else None,
            "rating": max(0, min(5, rating)) if rating is not None else None,
            "review_count": max(0, review_count) if review_count is not None else None,
            "risk": risk,
        })
        normalized.append(item)

    costs = [cost_for_ranking(item)[0] for item in normalized]
    costs = [cost for cost in costs if cost is not None and cost > 0]
    lowest_cost = min(costs) if costs else None
    for item in normalized:
        components = []
        if item["requirement_match"] is not None:
            components.append((40, item["requirement_match"]))
        cost, cost_label = cost_for_ranking(item)
        item["score_cost"] = cost
        item["cost_basis"] = cost_label
        if cost is not None and cost > 0 and lowest_cost is not None:
            price_score = lowest_cost / cost * 100
            if min_price > 0 and cost < min_price:
                price_score *= cost / min_price
            if max_price > 0 and cost > max_price:
                price_score *= max_price / cost
            components.append((25, max(0, min(100, price_score))))
        if item["rating"] is not None:
            components.append((15, item["rating"] / 5 * 100))
        if item["review_count"] is not None:
            components.append((5, min(100, item["review_count"])))
        if has_text(item.get("warranty")):
            warranty_score = 0 if "no warranty" in str(item.get("warranty")).lower() else 100
            components.append((5, warranty_score))
        risk_score = {"Low": 100, "Medium": 60, "High": 20}.get(item["risk"])
        if risk_score is not None:
            components.append((10, risk_score))
        coverage = sum(weight for weight, _ in components)
        score = sum(weight * value for weight, value in components) / 100
        item["score"] = round(score, 1) if coverage >= 40 else None
        item["score_coverage"] = round(coverage)
        if cost is None:
            price_range_status = "unknown"
        elif min_price > 0 and cost < min_price:
            price_range_status = "below range"
        elif max_price > 0 and cost > max_price:
            price_range_status = "above range"
        else:
            price_range_status = "within range"
        item["price_range_status"] = price_range_status
        reasons = []
        if item["requirement_match"] is not None:
            reasons.append(f"requirements {item['requirement_match']:.0f}% match")
        if cost is not None:
            reasons.append(f"{cost_label} {format_money(cost)} ({price_range_status})")
        if item["rating"] is not None:
            reasons.append(f"rating {item['rating']:.1f}/5")
        if item["review_count"] is not None:
            reasons.append(f"{item['review_count']:,.0f} reviews")
        if item["risk"] != "Unknown":
            reasons.append(f"{item['risk']} risk")
        item["rank_reason"] = "; ".join(reasons) if item["score"] is not None else "Insufficient data for ranking"

    normalized.sort(key=lambda item: (
        item["score"] is None,
        item["price_range_status"] != "within range",
        -(item["score"] if item["score"] is not None else -1),
        -item["score_coverage"],
        cost_for_ranking(item)[0] if cost_for_ranking(item)[0] is not None else float("inf"),
    ))
    for best_match_rank, item in enumerate(normalized, 1):
        item["best_match_rank"] = best_match_rank
        item["best_pick"] = best_match_rank == 1 and item["score"] is not None
    if sort_by == "Price: low to high":
        normalized.sort(key=lambda item: (
            cost_for_ranking(item)[0] is None,
            cost_for_ranking(item)[0] or 0,
            item["best_match_rank"],
        ))
    elif sort_by == "Price: high to low":
        normalized.sort(key=lambda item: (
            cost_for_ranking(item)[0] is None,
            -(cost_for_ranking(item)[0] or 0),
            item["best_match_rank"],
        ))
    for rank, item in enumerate(normalized, 1):
        item["rank"] = rank
    return normalized


def best_picks(products):
    picks = {}
    used = set()

    def add_first(label, candidates, key, reverse=False):
        for item in sorted(candidates, key=key, reverse=reverse):
            identity = product_key(item)
            if identity and identity not in used:
                picks[label] = item
                used.add(identity)
                return

    best_overall = [item for item in products if item.get("best_pick")]
    add_first("Best overall", best_overall, lambda item: item["best_match_rank"])
    priced = [item for item in products if cost_for_ranking(item)[0] is not None]
    add_first("Lowest cost", priced, lambda item: cost_for_ranking(item)[0])
    rated = [
        item for item in products
        if item.get("rating") is not None and item["rating"] > 0
    ]
    add_first(
        "Highest rated",
        rated,
        lambda item: (item["rating"], item.get("review_count") or 0),
        reverse=True,
    )
    risk_order = {"Low": 0, "Medium": 1, "High": 2}
    risky = [
        item for item in products
        if item.get("risk") in risk_order and item.get("score") is not None
    ]
    add_first(
        "Lowest risk",
        risky,
        lambda item: (risk_order[item["risk"]], -(item.get("score") or 0)),
    )
    return picks


def comparison_rows(products):
    rows = []
    for item in products:
        rows.append({
            "Rank": item["rank"],
            "Best match rank": item["best_match_rank"],
            "Best pick": "Yes" if item.get("best_pick") else "No",
            "Product": item.get("name") or "Unknown",
            "Brand": item.get("brand") or "Not found",
            "Category": item.get("category") or "Not found",
            "Result type": str(item.get("result_type") or "product").title(),
            "Source type": item.get("source_type", "ai_extraction"),
            "Shop": item.get("shop") or "Not found",
            "Price": format_money(item.get("price_bdt")),
            "Total cost": format_money(item.get("total_cost_bdt")),
            "Price range": item.get("price_range_status", "unknown").title(),
            "Cost": format_money(cost_for_ranking(item)[0]),
            "Cost basis": cost_for_ranking(item)[1].title(),
            "Match": f"{item['requirement_match']:.0f}%" if item.get("requirement_match") is not None else "Not found",
            "Rating": f"{item['rating']:.1f}/5" if item.get("rating") is not None else "Not found",
            "Reviews": f"{item['review_count']:,.0f}" if item.get("review_count") is not None else "Not found",
            "Warranty": item.get("warranty") or "Not found",
            "Risk": item.get("risk", "Unknown"),
            "Score": f"{item['score']:.1f}" if item.get("score") is not None else "Not enough data",
            "Coverage": f"{item['score_coverage']}%",
            "Why": item.get("rank_reason", ""),
        })
    return rows


def csv_export(products):
    fields = [
        "rank", "best_match_rank", "best_pick", "name", "brand", "category",
        "result_type", "source_type", "shop", "price_bdt", "delivery_bdt",
        "total_cost_bdt", "price_range_status",
        "rating", "review_count", "requirement_match", "score", "score_coverage",
        "risk", "warranty", "return_policy", "stock", "url", "rank_reason",
        "score_cost", "cost_basis",
    ]
    output = io.StringIO()
    writer = csv.DictWriter(output, fieldnames=fields, extrasaction="ignore")
    writer.writeheader()
    writer.writerows(products)
    return output.getvalue()


st.set_page_config(page_title="Smart Shopping Agent", page_icon="🛒", layout="wide")
st.markdown("""<style>
.block-container {max-width: 1100px; padding-top: 2.5rem;}
.hero {background: #0f4c5c; color: #fff; padding: 1.6rem 2rem;
       border-radius: 14px; border-bottom: 6px solid #f2b134; margin-bottom: 1.2rem;}
.hero h1 {color: #fff; margin: 0; padding: 0; font-size: 2rem;}
.hero p {margin: .4rem 0 0; opacity: .9;}
</style>
<div class="hero"><h1>🛒 Smart Shopping Agent</h1>
<p>Compare prices, stock, reviews and seller risk across Bangladeshi shops.</p></div>""",
            unsafe_allow_html=True)

with st.sidebar:
    st.header("Settings")
    api_key = load_api_key()
    if api_key:
        st.success("Gemini API key loaded from environment or secrets.")
    else:
        st.warning("Set GEMINI_API_KEY in your environment or Streamlit secrets.")
    st.caption("Do not share exported HTML, logs, or screenshots containing credentials.")

with st.form("search"):
    left, right = st.columns([3, 1])
    item = left.text_input("Product", placeholder="Type-C charger with cable")
    top_count = right.selectbox("Top N", [3, 5])
    min_column, max_column = st.columns(2)
    min_price = min_column.number_input("Min price (Tk)", min_value=0, value=0, step=50)
    max_price = max_column.number_input("Max price (Tk)", min_value=50, value=1000, step=50)
    category = st.text_input("Category (optional)", placeholder="Chargers, cables, phones")
    needs = st.text_area("Must-have requirements", placeholder="45W or higher, PD/PPS, warranty")
    submitted = st.form_submit_button("Find best deals", type="primary", use_container_width=True)

sort_by = st.selectbox(
    "Sort results",
    ["Best match", "Price: low to high", "Price: high to low"],
)


if submitted:
    st.session_state.pop("result", None)
    st.session_state.pop("timing", None)
    if not item.strip():
        st.warning("Enter a product name.")
    elif min_price > max_price:
        st.warning("Min price cannot be greater than max price.")
    elif not api_key:
        st.warning("Add GEMINI_API_KEY to your environment or Streamlit secrets.")
    else:
        price_range = (
            f"{min_price} to {max_price} BDT" if min_price else f"up to {max_price} BDT"
        )
        terms = requested_terms(item)
        query = (
            f"Product: {item}\nRequested items: {' | '.join(terms)}\n"
            f"Price range: {price_range}\nTop N: {top_count}\n"
            f"Optional category context: {category or 'none'}\nMust have: {needs or 'none'}"
        )
        log, started = [], time.perf_counter()
        try:
            with st.status("Working...", expanded=True) as status:
                answer, sources, search_results = run_agent(
                    query,
                    item,
                    needs,
                    log,
                    max_price,
                    api_key,
                    top_count=top_count,
                    min_price=min_price,
                    category=category,
                )
                speeds = {}
                parsed = parse(answer) or {}
                candidates = parsed.get("products")
                if isinstance(candidates, list):
                    for product in candidates[:top_count]:
                        if not isinstance(product, dict):
                            continue
                        url = normalize_search_url(product.get("url"))
                        if url:
                            speeds[url] = load_time(url)
                total = round(time.perf_counter() - started, 2)
                status.update(label=f"Done in {total} seconds", expanded=False)
            st.session_state.result = (
                item, min_price, max_price, top_count, category, answer, sources,
                search_results,
            )
            st.session_state.timing = (log, speeds, total)
        except RuntimeError as error:
            st.error(str(error))
        except errors.APIError as error:
            if error.code == 429:
                st.error("Free limit reached. Wait a while and try again.")
            elif error.code in {500, 502, 503, 504}:
                st.error("The AI model is busy or unavailable. Wait a minute and try again.")
            else:
                st.error(f"Request failed with status {error.code or 'unknown'}.")

if "result" not in st.session_state:
    st.info("Enter a product, price range, and Top N, then select Find best deals.")
    st.stop()

result = st.session_state.result
if len(result) == 7:
    name, min_price, max_price, top_count, category, answer, sources = result
    search_results = []
else:
    name, min_price, max_price, top_count, category, answer, sources, search_results = result
log, speeds, total = st.session_state.get("timing", ([], {}, 0))
with st.expander(f"Activity and timing: {total} seconds in total"):
    st.dataframe(log, use_container_width=True, hide_index=True)
if sources:
    with st.expander("Sources used by the search"):
        for title, uri in sources:
            if uri.startswith(("http://", "https://")):
                st.markdown(f"- [{title or 'Source'}]({uri})")
st.subheader(f"Results for {name}")

data = parse(answer)
if not data or not isinstance(data.get("products"), list):
    st.warning("No structured results. The agent's reply is below.")
    st.write(answer or "Empty reply. Try again.")
    st.stop()

raw_products = [product for product in data["products"] if isinstance(product, dict)]
products, category_pages, fallback_count = select_products(
    raw_products, search_results, top_count, requested_terms(name),
)
if not products:
    st.warning("No specific products were found to compare.")
    if category_pages:
        st.subheader("Category pages found")
        for page in category_pages[:top_count]:
            st.markdown(category_page_markdown(page))
    with st.expander("Agent reply"):
        st.write(answer or "Empty reply. Try again.")
    st.stop()

if len(products) < top_count:
    st.warning(
        f"Only {len(products)} relevant specific products were found; "
        f"showing {len(products)} of {top_count}."
    )
if fallback_count:
    st.warning(
        f"{fallback_count} additional search result(s) are included with unverified details."
    )
missing_items = missing_requested_items(products, requested_terms(name))
if missing_items:
    st.warning("No specific product found for requested item(s): " + ", ".join(missing_items))
if category_pages:
    with st.expander("Category pages not included in product ranking"):
        for page in category_pages[:top_count]:
            st.markdown(category_page_markdown(page))

products = rank_products(products, min_price, max_price, sort_by)
verdict = data.get("verdict", "")
if verdict:
    if fallback_count or len(products) < top_count or missing_items:
        st.warning(verdict)
    else:
        st.success(verdict)
if data.get("comparison"):
    st.info(data.get("comparison"))

picks = best_picks(products)
if picks:
    st.subheader("Quick picks")
    columns = st.columns(len(picks))
    for column, (label, product) in zip(columns, picks.items()):
        with column.container(border=True):
            st.caption(label)
            st.markdown(f"**{product.get('name') or 'Unknown'}**")
            st.write(f"Brand: {product.get('brand') or 'Not found'}")
            st.write(f"Category: {product.get('category') or 'Not found'}")
            if product.get("source_type") == "search_result":
                st.caption("Unverified search result")
            cost, cost_label = cost_for_ranking(product)
            if cost is not None:
                st.write(f"{cost_label.title()}: {format_money(cost)}")
            if product.get("score") is not None:
                st.write(f"Score: {product['score']:.1f}/100")

st.subheader("Comparison")
st.dataframe(comparison_rows(products), use_container_width=True, hide_index=True)
st.caption("Best overall is marked separately from the selected sort. Price sorting uses total cost when available, otherwise listed price; unknown prices stay last.")
st.caption("Indicative score weights requirement match, price range, rating, reviews, warranty and risk. Missing data lowers the score; coverage shows available data.")

st.subheader("Product details")
for rank, (column, product) in enumerate(zip(st.columns(len(products)), products), 1):
    with column.container(border=True):
        st.caption("Best overall" if product.get("best_pick") else f"Rank {rank}")
        st.markdown(f"**{product.get('name') or 'Unknown'}**")
        st.write(f"**Brand:** {product.get('brand') or 'Not found'}")
        st.write(f"**Category:** {product.get('category') or 'Not found'}")
        if product.get("source_type") == "search_result":
            st.caption("Unverified search result; product details not confirmed.")
        st.write(f"**Price:** {format_money(product.get('price_bdt'))}")
        st.write(f"**Delivery:** {format_money(product.get('delivery_bdt'))}")
        st.write(f"**Total cost:** {format_money(product.get('total_cost_bdt'))}")
        cost, cost_label = cost_for_ranking(product)
        if cost is not None:
            st.metric(
                product.get("shop") or "Shop",
                format_money(cost),
                f"{max_price - cost:+,.0f} vs max price",
            )
            st.caption(
                f"Cost basis: {cost_label} | Price range: "
                f"{product.get('price_range_status', 'unknown')}"
            )
        else:
            st.metric(product.get("shop") or "Shop", "Price not found")
            st.caption("Price range: unknown")
        if product.get("score") is not None:
            st.write(f"**Score:** {product['score']:.1f}/100 ({product['score_coverage']}% data coverage)")
        else:
            st.write("**Score:** Not enough data")
        risk = product.get("risk", "Unknown")
        icon = {"Low": "🟢", "Medium": "🟡", "High": "🔴"}.get(risk, "⚪")
        st.write(f"{icon} {risk} risk")
        for label in ("stock", "warranty", "return_policy", "reviews", "pros", "cons"):
            value = product.get(label)
            st.write(f"**{label.replace('_', ' ').title()}:** {value if has_text(value) else 'Not found'}")
        if product.get("rating") is not None:
            st.write(f"**Rating:** {product['rating']:.1f}/5")
        if product.get("review_count") is not None:
            st.write(f"**Review count:** {product['review_count']:,.0f}")
        if product.get("requirement_match") is not None:
            st.write(f"**Requirement match:** {product['requirement_match']:.0f}%")
        url = normalize_search_url(product.get("url"))
        if url:
            seconds = speeds.get(url)
            st.write(f"**Page load:** {seconds} s" if seconds is not None
                     else "**Page load:** could not measure")
            st.link_button("Open shop page", url, use_container_width=True)

export_data = {
    "product": name,
    "price_range_bdt": {"min": min_price, "max": max_price},
    "top_count": top_count,
    "requested_items": requested_terms(name),
    "result_count": len(products),
    "fallback_count": fallback_count,
    "category": category or None,
    "category_pages": [
        {
            "name": page.get("name") or page.get("title") or "Category page",
            "url": normalize_search_url(page.get("url") or page.get("href")) or "Not found",
        }
        for page in category_pages
    ],
    "sort_by": sort_by,
    "verdict": data.get("verdict"),
    "comparison": data.get("comparison"),
    "products": products,
    "sources": [{"title": title, "url": uri} for title, uri in sources],
}
st.download_button(
    "Download results (JSON)",
    json.dumps(export_data, indent=2, ensure_ascii=False),
    "results.json",
    "application/json",
)
st.download_button(
    "Download comparison (CSV)",
    csv_export(products),
    "comparison.csv",
    "text/csv",
)
st.caption("Check price, stock, warranty and return policy on the shop page before ordering.")
