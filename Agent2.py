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
 "verdict": "short advice",
 "comparison": "short comparison of the products",
 "products": [{
   "name": "", "shop": "", "price_bdt": 0, "delivery_bdt": 0,
   "total_cost_bdt": 0, "stock": "", "warranty": "", "return_policy": "",
   "rating": 0, "review_count": 0, "reviews": "",
   "requirement_match": 0, "pros": "", "cons": "",
   "risk": "Low|Medium|High", "url": ""
 }]
}
Return at most 3 products, best first. requirement_match is 0-100 based only on
the provided results. rating is 0-5 and review_count is an integer.
If only category pages are found, return products: [] and explain in verdict.
Do not claim what the whole market costs; speak only about these results."""


def load_api_key():
    key = os.getenv("GEMINI_API_KEY", "")
    if key:
        return key
    try:
        return st.secrets["GEMINI_API_KEY"]
    except (KeyError, FileNotFoundError):
        return ""


def web_search(product, needs, log, budget_hint):
    queries = [
        f"{product} price in Bangladesh",
        f"{product} {needs} price BDT".strip(),
        f"{product} review Bangladesh",
        f"{product} under {budget_hint} taka Daraz Techland",
    ]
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
            href = str(normalized.get("href") or "").strip()
            if href.startswith("//"):
                href = "https:" + href
            if not href.startswith(("http://", "https://")):
                href = ""
            normalized["href"] = href
            key = href or f"{normalized.get('title', '')}|{normalized.get('body', '')}"
            if key != "|":
                found[key] = normalized
    return list(found.values())


def run_agent(query, product, needs, log, budget_hint, api_key):
    results = web_search(product, needs, log, budget_hint)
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
    sources = [(result.get("title", ""), result.get("href", "")) for result in results]
    for attempt, model in enumerate(FALLBACK_MODELS):
        st.write(f"Analysing with {model}")
        start = time.perf_counter()
        try:
            reply = client.models.generate_content(
                model=model,
                contents=f"{query}\n\nSearch results:\n{context}",
                config=types.GenerateContentConfig(system_instruction=RULES),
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
            return reply.text or "", sources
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


def rank_products(products, budget):
    normalized = []
    for product in products:
        item = dict(product)
        price = as_number(item.get("price_bdt"))
        delivery = as_number(item.get("delivery_bdt"))
        total = as_number(item.get("total_cost_bdt"))
        if total is None and price is not None and delivery is not None:
            total = price + delivery
        requirement = as_number(item.get("requirement_match"))
        rating = as_number(item.get("rating"))
        review_count = as_number(item.get("review_count"))
        risk = str(item.get("risk") or "Unknown").strip().title()
        if risk not in {"Low", "Medium", "High"}:
            risk = "Unknown"
        item.update({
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
            if budget > 0 and cost > budget:
                price_score *= budget / cost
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
        reasons = []
        if item["requirement_match"] is not None:
            reasons.append(f"requirements {item['requirement_match']:.0f}% match")
        if cost is not None:
            reasons.append(f"{cost_label} {format_money(cost)}")
        if item["rating"] is not None:
            reasons.append(f"rating {item['rating']:.1f}/5")
        if item["review_count"] is not None:
            reasons.append(f"{item['review_count']:,.0f} reviews")
        if item["risk"] != "Unknown":
            reasons.append(f"{item['risk']} risk")
        item["rank_reason"] = "; ".join(reasons) if item["score"] is not None else "Insufficient data for ranking"

    normalized.sort(key=lambda item: (
        -(item["score"] if item["score"] is not None else -1),
        -item["score_coverage"],
        cost_for_ranking(item)[0] if cost_for_ranking(item)[0] is not None else float("inf"),
    ))
    for rank, item in enumerate(normalized, 1):
        item["rank"] = rank
    return normalized


def best_picks(products):
    picks = {}
    priced = [item for item in products if cost_for_ranking(item)[0] is not None]
    if priced:
        picks["Lowest cost"] = min(priced, key=lambda item: cost_for_ranking(item)[0])
    rated = [item for item in products if item.get("rating") is not None]
    if rated:
        picks["Highest rated"] = max(
            rated, key=lambda item: (item["rating"], item.get("review_count") or 0)
        )
    risk_order = {"Low": 0, "Medium": 1, "High": 2}
    risky = [item for item in products if item.get("risk") in risk_order]
    if risky:
        picks["Lowest risk"] = min(
            risky, key=lambda item: (risk_order[item["risk"]], -(item.get("score") or 0))
        )
    return picks


def comparison_rows(products):
    rows = []
    for item in products:
        rows.append({
            "Rank": item["rank"],
            "Product": item.get("name") or "Unknown",
            "Shop": item.get("shop") or "Not found",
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
        "rank", "name", "shop", "price_bdt", "delivery_bdt", "total_cost_bdt",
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
    budget = right.number_input("Budget (Tk)", min_value=50, value=1000, step=50)
    needs = st.text_area("Must-have requirements", placeholder="45W or higher, PD/PPS, warranty")
    submitted = st.form_submit_button("Find best deals", type="primary", use_container_width=True)


if submitted:
    st.session_state.pop("result", None)
    st.session_state.pop("timing", None)
    if not item.strip():
        st.warning("Enter a product name.")
    elif not api_key:
        st.warning("Add GEMINI_API_KEY to your environment or Streamlit secrets.")
    else:
        query = f"Product: {item}\nBudget: {budget} BDT\nMust have: {needs or 'none'}"
        log, started = [], time.perf_counter()
        try:
            with st.status("Working...", expanded=True) as status:
                answer, sources = run_agent(query, item, needs, log, budget, api_key)
                speeds = {}
                parsed = parse(answer) or {}
                candidates = parsed.get("products")
                if isinstance(candidates, list):
                    for product in candidates[:3]:
                        if not isinstance(product, dict):
                            continue
                        url = str(product.get("url") or "")
                        if url.startswith(("http://", "https://")):
                            speeds[url] = load_time(url)
                total = round(time.perf_counter() - started, 2)
                status.update(label=f"Done in {total} seconds", expanded=False)
            st.session_state.result = (item, budget, answer, sources)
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
    st.info("Enter a product and budget, then select Find best deals.")
    st.stop()

name, limit, answer, sources = st.session_state.result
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
if not data or not isinstance(data.get("products"), list) or not data["products"]:
    st.warning("No structured results. The agent's reply is below.")
    st.write(answer or "Empty reply. Try again.")
    st.stop()

raw_products = [product for product in data["products"] if isinstance(product, dict)]
if not raw_products:
    st.warning("No product details found. Try a more specific product name.")
    st.stop()

products = rank_products(raw_products[:3], limit)
st.success(data.get("verdict", ""))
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
            cost, cost_label = cost_for_ranking(product)
            if cost is not None:
                st.write(f"{cost_label.title()}: {format_money(cost)}")
            if product.get("score") is not None:
                st.write(f"Score: {product['score']:.1f}/100")

st.subheader("Comparison")
st.dataframe(comparison_rows(products), use_container_width=True, hide_index=True)
st.caption("Indicative score weights requirement match, price, rating, reviews, warranty and risk. Missing data lowers the score; coverage shows available data.")

st.subheader("Product details")
for rank, (column, product) in enumerate(zip(st.columns(len(products)), products), 1):
    with column.container(border=True):
        st.caption("Best pick" if rank == 1 else f"Rank {rank}")
        st.markdown(f"**{product.get('name') or 'Unknown'}**")
        cost, cost_label = cost_for_ranking(product)
        if cost is not None:
            st.metric(
                product.get("shop") or "Shop",
                format_money(cost),
                f"{limit - cost:+,.0f} vs budget",
            )
            st.caption(f"Cost basis: {cost_label}")
        else:
            st.metric(product.get("shop") or "Shop", "Price not found")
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
        url = str(product.get("url") or "")
        if url.startswith(("http://", "https://")):
            seconds = speeds.get(url)
            st.write(f"**Page load:** {seconds} s" if seconds is not None
                     else "**Page load:** could not measure")
            st.link_button("Open shop page", url, use_container_width=True)

export_data = {
    "product": name,
    "budget_bdt": limit,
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
