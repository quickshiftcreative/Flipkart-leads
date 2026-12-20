import argparse
import json
import os
import random
import re
import time
from datetime import datetime, timedelta
from urllib.parse import parse_qs, quote_plus, urlparse

from playwright.sync_api import TimeoutError as PWTimeout
from playwright.sync_api import sync_playwright

from config import (
    CHECK_OTHER_SELLERS,
    CUSTOM_KEYWORDS,
    DELAY_MAX_SEC,
    DELAY_MIN_SEC,
    END_PAGE,
    HEADLESS,
    HOT_LEAD_THRESHOLD,
    IST,
    MAIN_CATEGORY,
    MAX_CONSECUTIVE_BLOCKS,
    MAX_PRODUCTS_PER_SHARD,
    OUTPUT_DIR,
    PDF_SCOPE,
    REFRESH_PRODUCT_DAYS,
    SELECTORS,
    SHARD_DIR,
    START_PAGE,
    STATE_DIR,
    STATE_FILE,
    SUB_CATEGORY,
    USE_MOBILE_VIEWPORT,
    infer_category_from_keyword,
    resolve_keyword_plan,
)
from exporters import build_hot_leads_dataframe, export_hot_excel, export_hot_pdf
from scoring import clean_raw_text, normalize_seller_key


# =========================================================
# HELPERS
# =========================================================
def now_ist():
    return datetime.now(IST)


def human_sleep(a=DELAY_MIN_SEC, b=DELAY_MAX_SEC):
    time.sleep(random.uniform(a, b))


def parse_int_safe(val):
    if val is None:
        return None
    s = str(val).replace(",", "").strip()
    if not s:
        return None
    try:
        return int(s) if "." not in s else int(float(s))
    except (ValueError, TypeError):
        return None


def parse_float_safe(val):
    if val is None:
        return None
    s = str(val).replace(",", "").strip()
    if not s:
        return None
    try:
        return float(s)
    except (ValueError, TypeError):
        return None


def parse_proxy_pool():
    raw = os.getenv("PROXY_LIST", "").strip()
    if not raw:
        return []
    proxies = []
    for item in re.split(r"[\r\n,]+", raw):
        item = item.strip()
        if not item:
            continue
        if "://" not in item:
            item = "http://" + item
        parsed = urlparse(item)
        try:
            port = parsed.port
        except ValueError:
            continue
        if not parsed.hostname or not port:
            continue
        cfg = {"server": f"{parsed.scheme}://{parsed.hostname}:{port}"}
        if parsed.username:
            cfg["username"] = parsed.username
        if parsed.password:
            cfg["password"] = parsed.password
        proxies.append(cfg)
    return proxies


def extract_pid(url):
    try:
        qs = parse_qs(urlparse(url).query)
        if qs.get("pid"):
            return qs["pid"][0]
        m = re.search(r"/p/(itm[a-zA-Z0-9]+)", url)
        return m.group(1) if m else url.split("?")[0]
    except Exception:
        return url


def parse_price(text):
    if not text:
        return None
    m = re.search(r"(?:\u20b9|Rs\.?)[\s,]*([0-9][0-9,]*)", str(text), re.IGNORECASE)
    if not m:
        return None
    return parse_int_safe(m.group(1))


def parse_sold_count(text):
    if not text:
        return None
    m = re.search(
        r"([0-9][0-9,]*(?:\.[0-9]+)?)\s*([KMLkml]?)\+?",
        str(text).strip(),
    )
    if not m:
        return None
    num = parse_float_safe(m.group(1))
    if num is None:
        return None
    mult = {"": 1, "K": 1_000, "L": 100_000, "M": 1_000_000}.get(m.group(2).upper(), 1)
    return int(round(num * mult))


def parse_tenure_months(text):
    if not text:
        return None
    m = re.search(
        r"([0-9]+(?:\.[0-9]+)?)\s*(year|yr|month|mo)s?",
        str(text),
        re.IGNORECASE,
    )
    if not m:
        return None
    val = parse_float_safe(m.group(1))
    if val is None:
        return None
    return int(round(val * 12)) if m.group(2).lower().startswith("y") else int(round(val))


def parse_seller_sheet_text(sheet_text, fallback_name=None):
    data = {
        "exact_seller_name": clean_raw_text(fallback_name) if fallback_name else None,
        "seller_rating": None,
        "tenure_raw": None,
        "tenure_months": None,
        "sold_raw": None,
        "sold_num": None,
        "quality_score": None,
        "speed_score": None,
        "product_quality": None,
        "service_quality": None,
        "about_seller": "",
    }
    if not sheet_text:
        return data

    lines = [ln.strip() for ln in sheet_text.splitlines() if ln.strip()]
    skip_labels = {"seller", "sold by", "store", "about seller", "overall ratings"}

    for idx, ln in enumerate(lines):
        m_ten = re.search(
            r"([0-9]\.[0-9])?\s*\u2605?\s*[\u2022\u00b7|]?\s*([0-9]+(?:\.[0-9]+)?\s*(?:year|yr|month|mo)s?\s+with\s+flipkart)",
            ln,
            re.IGNORECASE,
        )
        if m_ten:
            if m_ten.group(1):
                data["seller_rating"] = parse_float_safe(m_ten.group(1))
            data["tenure_raw"] = m_ten.group(2).strip()
            data["tenure_months"] = parse_tenure_months(data["tenure_raw"])
            if idx > 0 and not data["exact_seller_name"]:
                cand = clean_raw_text(lines[idx - 1])
                if cand and cand.lower() not in skip_labels:
                    data["exact_seller_name"] = cand
            break

    if data["seller_rating"] is None:
        m_sr = re.search(r"([0-9]\.[0-9])\s*\u2605", sheet_text)
        if m_sr:
            data["seller_rating"] = parse_float_safe(m_sr.group(1))

    m_sold = re.search(
        r"([0-9][0-9,]*(?:\.[0-9]+)?\s*[KMLkml]?\+?)\s*\n?\s*Product[s]?\s+Sold",
        sheet_text,
        re.I,
    )
    if m_sold:
        data["sold_raw"] = m_sold.group(1).strip()
        data["sold_num"] = parse_sold_count(data["sold_raw"])

    m_qs = re.search(r"([0-9]{1,3})\s*%\s*\n?\s*Quality\s+Score", sheet_text, re.I)
    if m_qs:
        data["quality_score"] = parse_int_safe(m_qs.group(1))

    m_ss = re.search(r"([0-9]{1,3})\s*%\s*\n?\s*Speed\s+Score", sheet_text, re.I)
    if m_ss:
        data["speed_score"] = parse_int_safe(m_ss.group(1))

    m_pq = re.search(r"Product\s+Quality\s*[:\n\s]*([0-9]\.[0-9])", sheet_text, re.I)
    if m_pq:
        data["product_quality"] = parse_float_safe(m_pq.group(1))

    m_sq = re.search(r"Service\s+Quality\s*[:\n\s]*([0-9]\.[0-9])", sheet_text, re.I)
    if m_sq:
        data["service_quality"] = parse_float_safe(m_sq.group(1))

    m_about = re.search(
        r"About\s+Seller\s*(.*?)(?:Overall\s+Ratings|See\s+other\s+sellers|$)",
        sheet_text,
        re.IGNORECASE | re.DOTALL,
    )
    if m_about:
        data["about_seller"] = clean_raw_text(m_about.group(1))

    return data


def is_blocked_page(page):
    try:
        url = (page.url or "").lower()
        body = (page.inner_text("body") or "").lower()[:3000]
        if any(k in url for k in ("captcha", "blocked")):
            return True
        if any(
            k in body
            for k in (
                "verify you are human",
                "recaptcha",
                "access denied",
                "robot check",
                "unusual traffic",
            )
        ):
            return True
        if "something went wrong" in body and len(body) < 600:
            return True
    except Exception:
        return False
    return False


def load_json_state(path):
    if path.exists():
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                data.setdefault("seen_products", {})
                data.setdefault("products", [])
                data.setdefault("sellers", {})
                data.setdefault("stats", {})
                return data
        except Exception:
            pass
    return {"seen_products": {}, "products": [], "sellers": {}, "stats": {}}


def save_json_state(path, state):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(state, ensure_ascii=False, indent=2), encoding="utf-8")


# =========================================================
# PLAYWRIGHT SCRAPER
# =========================================================
def build_context(browser, proxy_cfg=None):
    kwargs = {"locale": "en-IN"}
    if proxy_cfg:
        kwargs["proxy"] = proxy_cfg
    if USE_MOBILE_VIEWPORT:
        kwargs.update(
            {
                "viewport": {"width": 412, "height": 915},
                "user_agent": (
                    "Mozilla/5.0 (Linux; Android 13; Mobile) AppleWebKit/537.36 "
                    "(KHTML, like Gecko) Chrome/126.0.0.0 Mobile Safari/537.36"
                ),
                "is_mobile": True,
                "has_touch": True,
            }
        )
    else:
        kwargs.update(
            {
                "viewport": {"width": 1366, "height": 900},
                "user_agent": (
                    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                    "(KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
                ),
            }
        )
    return browser.new_context(**kwargs)


def discover_search_page(page, kw_item, page_num):
    keyword = kw_item["keyword"]
    url = f"https://www.flipkart.com/search?q={quote_plus(keyword)}&page={page_num}"
    print(f"[Discovery] [{kw_item['main_category']} > {kw_item['sub_category']}] '{keyword}' | Page {page_num}")
    page.goto(url, wait_until="domcontentloaded", timeout=35000)
    human_sleep(2.0, 3.8)

    for close_sel in ["button:has-text('\u2715')", "span:has-text('\u2715')", "button[aria-label='Close']"]:
        try:
            btn = page.locator(close_sel).first
            if btn.is_visible(timeout=600):
                btn.click()
        except Exception:
            pass

    if is_blocked_page(page):
        return None

    for _ in range(3):
        page.mouse.wheel(0, 1300)
        time.sleep(random.uniform(0.6, 1.1))

    raw_items = page.evaluate(
        """() => {
            const seen = new Set();
            const out = [];
            const links = document.querySelectorAll("a[href*='/p/']");
            links.forEach((a) => {
                const href = a.getAttribute('href') || '';
                if (!href.includes('/p/')) return;
                const fullUrl = href.startsWith('http')
                    ? href
                    : 'https://www.flipkart.com' + (href.startsWith('/') ? href : '/' + href);
                const key = fullUrl.split('&lid=')[0].split('?')[0];
                if (seen.has(key)) return;
                seen.add(key);

                let card = a;
                for (let i = 0; i < 5; i++) {
                    if (card.parentElement && (card.innerText || '').length < 80) {
                        card = card.parentElement;
                    }
                }
                const txt = (card.innerText || '').slice(0, 800);
                const html = (card.innerHTML || '').toLowerCase();
                out.push({
                    url: fullUrl,
                    rank_on_page: out.length + 1,
                    card_text: txt,
                    has_assured: html.includes('assured') || txt.toLowerCase().includes('assured'),
                });
            });
            return out;
        }"""
    )

    items = []
    for item in raw_items:
        card_txt = item.get("card_text") or ""
        m_disc = re.search(r"([0-9]{1,2})\s*%\s*off", card_txt, re.IGNORECASE)
        items.append(
            {
                "pid": extract_pid(item["url"]),
                "url": item["url"],
                "keyword": keyword,
                "main_category": kw_item["main_category"],
                "sub_category": kw_item["sub_category"],
                "search_page": page_num,
                "rank_on_page": item["rank_on_page"],
                "card_price": parse_price(card_txt),
                "card_discount_pct": parse_int_safe(m_disc.group(1)) if m_disc else None,
                "is_sponsored": bool(re.search(r"\b(Ad|Sponsored)\b", card_txt)),
                "f_assured": bool(item.get("has_assured")),
            }
        )
    return items


def extract_json_ld_product(page):
    try:
        scripts = page.locator("script[type='application/ld+json']").all_inner_texts()
        for raw in scripts:
            try:
                parsed = json.loads(raw)
                items = parsed if isinstance(parsed, list) else [parsed]
                for obj in items:
                    if isinstance(obj, dict) and obj.get("@type") == "Product":
                        return obj
            except Exception:
                continue
    except Exception:
        pass
    return {}


def scrape_product_and_seller(page, card_info):
    page.goto(card_info["url"], wait_until="domcontentloaded", timeout=35000)
    human_sleep(1.8, 3.2)

    if is_blocked_page(page):
        return None, None

    page.mouse.wheel(0, 700)
    time.sleep(random.uniform(0.5, 1.0))

    try:
        body_text = page.inner_text("body")
    except Exception:
        body_text = ""

    ld = extract_json_ld_product(page)
    title = clean_raw_text(ld.get("name")) if ld.get("name") else ""
    if not title:
        try:
            title = clean_raw_text(page.locator("h1").first.inner_text(timeout=1800))
        except Exception:
            title = clean_raw_text(page.title())

    offers = ld.get("offers") if isinstance(ld.get("offers"), dict) else {}
    price = parse_int_safe(offers.get("price"))
    if price is None:
        price = card_info.get("card_price")
    if price is None:
        price = parse_price(body_text)

    m_disc = re.search(r"([0-9]{1,2})\s*%\s*off", body_text, re.IGNORECASE)
    discount_pct = parse_int_safe(m_disc.group(1)) if m_disc else card_info.get("card_discount_pct")

    agg = ld.get("aggregateRating") if isinstance(ld.get("aggregateRating"), dict) else {}
    product_rating = parse_float_safe(agg.get("ratingValue"))
    review_count = parse_int_safe(agg.get("reviewCount"))
    if review_count is None:
        m_rev = re.search(r"([0-9][0-9,]*)\s+Reviews?", body_text, re.IGNORECASE)
        if m_rev:
            review_count = parse_int_safe(m_rev.group(1))

    image_count = None
    try:
        image_count = page.evaluate(
            """() => {
                const imgs = Array.from(document.querySelectorAll('img')).filter(im => {
                    const src = (im.src || '').toLowerCase();
                    return src.includes('rukminim') && (src.includes('/image/') || src.includes('/xif0q/'));
                });
                const uniq = new Set(imgs.map(i => (i.src || '').split('?')[0].replace(/\\d+\\/\\d+/, '')));
                return uniq.size || null;
            }"""
        )
    except Exception:
        pass

    highlights_count = None
    m_hl = re.search(r"Highlights\s*(.*?)(?:Services|Seller|Description|Specifications|$)", body_text, re.I | re.S)
    if m_hl:
        hl_lines = [x.strip() for x in m_hl.group(1).splitlines() if len(x.strip()) > 6]
        highlights_count = len(hl_lines)

    stock_warning = bool(
        re.search(r"(only\s+\d+\s+left|out of stock|currently unavailable|coming soon)", body_text, re.I)
    )
    f_assured = bool(card_info.get("f_assured") or re.search(r"\bf[\s-]?assured\b", body_text, re.I))

    exact_fallback_name = None
    for sel in [SELECTORS["desktop_seller_name_primary"], SELECTORS["desktop_seller_name_fallback"]]:
        try:
            loc = page.locator(sel).first
            if loc.is_visible(timeout=1000):
                raw_txt = loc.inner_text()
                first_line = raw_txt.splitlines()[0] if raw_txt else ""
                cleaned = clean_raw_text(first_line)
                if cleaned:
                    exact_fallback_name = cleaned
                    break
        except Exception:
            continue

    for _ in range(3):
        page.mouse.wheel(0, 900)
        time.sleep(0.4)

    clicked_seller = False
    for click_loc in [
        page.locator("#sellerName").first,
        page.get_by_text(re.compile(r"^\s*Sold by\b", re.I)).first,
        page.get_by_text(re.compile(r"years?\s+with\s+flipkart|months?\s+with\s+flipkart", re.I)).first,
    ]:
        try:
            if click_loc.is_visible(timeout=900):
                click_loc.click(timeout=1800)
                clicked_seller = True
                human_sleep(1.0, 1.8)
                break
        except Exception:
            continue

    seller_sheet_text = ""
    if clicked_seller:
        for header_pat in [r"^\s*About Seller\s*$", r"^\s*Overall Ratings\s*$"]:
            try:
                hdr = page.get_by_text(re.compile(header_pat, re.I)).first
                if hdr.is_visible(timeout=500):
                    hdr.click(timeout=800)
                    time.sleep(0.3)
            except Exception:
                pass
        try:
            dialogs = page.locator(SELECTORS["seller_popup_container"]).all_inner_texts()
            for d_txt in dialogs:
                if re.search(r"(with\s+flipkart|quality\s+score|about\s+seller|overall\s+ratings)", d_txt, re.I):
                    seller_sheet_text = d_txt
                    break
        except Exception:
            pass

    if not seller_sheet_text:
        m_sec = re.search(
            r"(Seller\s+.*?)(?:Ratings\s*&\s*Reviews|Questions\s+and\s+Answers|Specifications|$)",
            body_text,
            re.I | re.S,
        )
        if m_sec:
            seller_sheet_text = m_sec.group(1)[:2000]

    seller_data = parse_seller_sheet_text(seller_sheet_text, fallback_name=exact_fallback_name)
    if not seller_data.get("exact_seller_name"):
        m_sb = re.search(r"Sold\s+by\s*[:\n\s]*([^\n\u2605\u2022|]+)", body_text, re.I)
        if m_sb:
            seller_data["exact_seller_name"] = clean_raw_text(m_sb.group(1))

    other_sellers_found = []
    if CHECK_OTHER_SELLERS:
        try:
            other_btn = page.get_by_text(SELECTORS["other_sellers_text"], exact=False).first
            if other_btn.is_visible(timeout=900):
                other_btn.click(timeout=1800)
                human_sleep(1.2, 2.0)
                other_text = page.inner_text("body")
                for ln in re.findall(r"Sold\s+by\s*([^\n\u2605]+)", other_text, re.I):
                    cleaned = clean_raw_text(ln)
                    if cleaned:
                        other_sellers_found.append(cleaned)
        except Exception:
            pass

    ts = now_ist().strftime("%Y-%m-%d %H:%M")
    exact_name = seller_data.get("exact_seller_name") or ""
    product_row = {
        "PID": card_info["pid"],
        "Main Category": card_info["main_category"],
        "Sub-Category": card_info["sub_category"],
        "Keyword": card_info["keyword"],
        "Search Page": card_info["search_page"],
        "Rank on Page": card_info["rank_on_page"],
        "Sponsored": bool(card_info["is_sponsored"]),
        "Product Title": title,
        "Exact Seller Name": exact_name,
        "Normalized Key": normalize_seller_key(exact_name),
        "Price (INR)": price,
        "Discount %": discount_pct,
        "Product Rating": product_rating,
        "Review Count": review_count,
        "Image Count": image_count,
        "Highlights Count": highlights_count,
        "F-Assured": f_assured,
        "Stock Warning": stock_warning,
        "Other Sellers Seen": ", ".join(dict.fromkeys(other_sellers_found)),
        "Product URL": card_info["url"],
        "Scraped At": ts,
    }
    return product_row, seller_data


# =========================================================
# RUN MODES: SCRAPE / MERGE / FULL
# =========================================================
def run_scrape(shard_id, total_shards, out_path):
    base_state = load_json_state(STATE_FILE)
    cutoff = now_ist() - timedelta(days=REFRESH_PRODUCT_DAYS)
    plan = resolve_keyword_plan(MAIN_CATEGORY, SUB_CATEGORY, CUSTOM_KEYWORDS)
    shard_items = [item for idx, item in enumerate(plan) if idx % total_shards == shard_id]
    proxies = parse_proxy_pool()
    proxy_idx = shard_id % len(proxies) if proxies else None

    shard_state = {
        "seen_products": {},
        "products": [],
        "sellers": {},
        "stats": {
            "shard_id": shard_id,
            "main_category": MAIN_CATEGORY,
            "sub_category": SUB_CATEGORY,
            "keywords_assigned": len(shard_items),
            "discovered": 0,
            "scraped": 0,
            "blocks": 0,
            "errors": 0,
            "proxy_enabled": bool(proxies),
        },
    }

    print(
        f"[Shard {shard_id}/{total_shards}] Category: {MAIN_CATEGORY} > {SUB_CATEGORY} | "
        f"Keywords: {len(shard_items)} | Pages: {START_PAGE}-{END_PAGE} | Max: {MAX_PRODUCTS_PER_SHARD} | Proxies: {len(proxies)}"
    )

    if not shard_items:
        print(f"[Shard {shard_id}] No keywords assigned for selected category — skipping browser launch.")
        save_json_state(out_path, shard_state)
        return shard_state

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=HEADLESS)
        context = build_context(browser, proxies[proxy_idx] if proxy_idx is not None else None)
        page = context.new_page()

        try:
            queue = []
            consecutive_blocks = 0

            for kw_item in shard_items:
                seen_in_kw = set()
                for pg in range(START_PAGE, END_PAGE + 1):
                    try:
                        items = discover_search_page(page, kw_item, pg)
                    except PWTimeout:
                        shard_state["stats"]["errors"] += 1
                        print(f"  [Discovery Timeout] '{kw_item['keyword']}' p{pg}")
                        continue
                    except Exception as exc:
                        shard_state["stats"]["errors"] += 1
                        print(f"  [Discovery Error] '{kw_item['keyword']}' p{pg}: {exc}")
                        continue

                    if items is None:
                        shard_state["stats"]["blocks"] += 1
                        consecutive_blocks += 1
                        print(f"[Block] Discovery block #{consecutive_blocks} on '{kw_item['keyword']}' p{pg}")
                        if len(proxies) > 1 and consecutive_blocks < MAX_CONSECUTIVE_BLOCKS:
                            proxy_idx = (proxy_idx + 1) % len(proxies)
                            context.close()
                            context = build_context(browser, proxies[proxy_idx])
                            page = context.new_page()
                            continue
                        if consecutive_blocks >= MAX_CONSECUTIVE_BLOCKS:
                            print("[STOP] Max consecutive blocks hit during discovery.")
                            break
                        continue

                    consecutive_blocks = 0
                    if not items:
                        break

                    new_on_page = 0
                    for it in items:
                        if it["pid"] in seen_in_kw:
                            continue
                        seen_in_kw.add(it["pid"])
                        new_on_page += 1
                        last_seen = base_state["seen_products"].get(it["pid"])
                        if last_seen:
                            try:
                                dt = datetime.fromisoformat(last_seen)
                                if dt.tzinfo is None:
                                    dt = dt.replace(tzinfo=IST)
                                if dt > cutoff:
                                    continue
                            except Exception:
                                pass
                        if not any(q["pid"] == it["pid"] for q in queue):
                            queue.append(it)

                    if new_on_page == 0 or len(queue) >= MAX_PRODUCTS_PER_SHARD * 2:
                        break
                    human_sleep(1.5, 3.0)

                if consecutive_blocks >= MAX_CONSECUTIVE_BLOCKS or len(queue) >= MAX_PRODUCTS_PER_SHARD * 2:
                    break

            shard_state["stats"]["discovered"] = len(queue)
            print(f"[Shard {shard_id}] Queue ready: {len(queue)} items.")

            consecutive_blocks = 0
            for idx, card in enumerate(queue[:MAX_PRODUCTS_PER_SHARD], start=1):
                try:
                    prod_row, seller_data = scrape_product_and_seller(page, card)
                    if prod_row is None:
                        shard_state["stats"]["blocks"] += 1
                        consecutive_blocks += 1
                        print(f"[Block] Product block #{consecutive_blocks} on {card['pid']}")
                        if len(proxies) > 1 and consecutive_blocks < MAX_CONSECUTIVE_BLOCKS:
                            proxy_idx = (proxy_idx + 1) % len(proxies)
                            context.close()
                            context = build_context(browser, proxies[proxy_idx])
                            page = context.new_page()
                        elif consecutive_blocks >= MAX_CONSECUTIVE_BLOCKS:
                            print("[STOP] Max consecutive blocks hit during product scrape.")
                            break
                        continue

                    consecutive_blocks = 0
                    ts_iso = now_ist().isoformat()
                    ts_str = now_ist().strftime("%Y-%m-%d %H:%M")

                    shard_state["products"] = [x for x in shard_state["products"] if x.get("PID") != prod_row["PID"]]
                    shard_state["products"].append(prod_row)
                    shard_state["seen_products"][prod_row["PID"]] = ts_iso

                    raw_name = seller_data.get("exact_seller_name") or ""
                    norm_key = normalize_seller_key(raw_name)
                    if norm_key:
                        ex = shard_state["sellers"].get(norm_key, {})
                        shard_state["sellers"][norm_key] = {
                            "exact_seller_name": ex.get("exact_seller_name") or raw_name,
                            "seller_rating": seller_data.get("seller_rating") if seller_data.get("seller_rating") is not None else ex.get("seller_rating"),
                            "tenure_raw": seller_data.get("tenure_raw") or ex.get("tenure_raw"),
                            "tenure_months": seller_data.get("tenure_months") if seller_data.get("tenure_months") is not None else ex.get("tenure_months"),
                            "sold_raw": seller_data.get("sold_raw") or ex.get("sold_raw"),
                            "sold_num": seller_data.get("sold_num") if seller_data.get("sold_num") is not None else ex.get("sold_num"),
                            "quality_score": seller_data.get("quality_score") if seller_data.get("quality_score") is not None else ex.get("quality_score"),
                            "speed_score": seller_data.get("speed_score") if seller_data.get("speed_score") is not None else ex.get("speed_score"),
                            "product_quality": seller_data.get("product_quality") if seller_data.get("product_quality") is not None else ex.get("product_quality"),
                            "service_quality": seller_data.get("service_quality") if seller_data.get("service_quality") is not None else ex.get("service_quality"),
                            "about_seller": seller_data.get("about_seller") or ex.get("about_seller") or "",
                            "first_seen": ex.get("first_seen") or ts_str,
                            "last_updated": ts_str,
                        }

                    shard_state["stats"]["scraped"] += 1
                    if idx % 10 == 0:
                        save_json_state(out_path, shard_state)
                        print(f"[Shard {shard_id}] Progress: {idx}/{min(len(queue), MAX_PRODUCTS_PER_SHARD)}")
                    human_sleep()
                except PWTimeout:
                    shard_state["stats"]["errors"] += 1
                    print(f"  Timeout")
                except Exception as exc:
                    shard_state["stats"]["errors"] += 1
                    print(f"  Error: {exc}")
        finally:
            context.close()
            browser.close()
            save_json_state(out_path, shard_state)

    print(f"[Shard {shard_id} Done] {shard_state['stats']}")
    return shard_state


def _backfill_product_categories(prod):
    if not prod.get("Main Category") or not prod.get("Sub-Category"):
        inf_mc, inf_sc = infer_category_from_keyword(prod.get("Keyword") or "")
        prod["Main Category"] = prod.get("Main Category") or inf_mc
        prod["Sub-Category"] = prod.get("Sub-Category") or inf_sc
    return prod


def merge_states(base_state, extra_states):
    merged_seen = dict(base_state.get("seen_products", {}))
    prod_map = {}
    for p in base_state.get("products", []):
        if p.get("PID"):
            prod_map[p["PID"]] = _backfill_product_categories(dict(p))

    sellers_map = dict(base_state.get("sellers", {}))
    shard_stats = []

    for st in extra_states:
        if st.get("stats"):
            shard_stats.append(st["stats"])
        for pid, ts in st.get("seen_products", {}).items():
            prev = merged_seen.get(pid)
            if not prev or ts > prev:
                merged_seen[pid] = ts

        for p in st.get("products", []):
            pid = p.get("PID")
            if not pid:
                continue
            p_copy = _backfill_product_categories(dict(p))
            prev_p = prod_map.get(pid)
            if not prev_p or str(p_copy.get("Scraped At") or "") >= str(prev_p.get("Scraped At") or ""):
                prod_map[pid] = p_copy

        for norm_key, s in st.get("sellers", {}).items():
            if not norm_key:
                continue
            ex = sellers_map.get(norm_key, {})
            first_seen_vals = [v for v in (ex.get("first_seen"), s.get("first_seen")) if v]
            last_upd_vals = [v for v in (ex.get("last_updated"), s.get("last_updated")) if v]
            sellers_map[norm_key] = {
                "exact_seller_name": ex.get("exact_seller_name") or s.get("exact_seller_name") or "",
                "seller_rating": s.get("seller_rating") if s.get("seller_rating") is not None else ex.get("seller_rating"),
                "tenure_raw": s.get("tenure_raw") or ex.get("tenure_raw"),
                "tenure_months": s.get("tenure_months") if s.get("tenure_months") is not None else ex.get("tenure_months"),
                "sold_raw": s.get("sold_raw") or ex.get("sold_raw"),
                "sold_num": s.get("sold_num") if s.get("sold_num") is not None else ex.get("sold_num"),
                "quality_score": s.get("quality_score") if s.get("quality_score") is not None else ex.get("quality_score"),
                "speed_score": s.get("speed_score") if s.get("speed_score") is not None else ex.get("speed_score"),
                "product_quality": s.get("product_quality") if s.get("product_quality") is not None else ex.get("product_quality"),
                "service_quality": s.get("service_quality") if s.get("service_quality") is not None else ex.get("service_quality"),
                "about_seller": s.get("about_seller") or ex.get("about_seller") or "",
                "first_seen": min(first_seen_vals) if first_seen_vals else "",
                "last_updated": max(last_upd_vals) if last_upd_vals else "",
            }

    return {
        "seen_products": merged_seen,
        "products": list(prod_map.values()),
        "sellers": sellers_map,
        "stats": {"last_merge_ist": now_ist().strftime("%Y-%m-%d %H:%M IST"), "shards": shard_stats},
    }


def _cleanup_old_daily_files():
    for pattern in ("flipkart_hot_leads_20[0-9][0-9]-*.pdf", "flipkart_hot_leads_20[0-9][0-9]-*.xlsx"):
        for old_fp in OUTPUT_DIR.glob(pattern):
            try:
                old_fp.unlink()
            except Exception:
                pass


def export_and_summarize(state):
    STATE_DIR.mkdir(parents=True, exist_ok=True)
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    save_json_state(STATE_FILE, state)
    _cleanup_old_daily_files()

    today_ist = now_ist().strftime("%Y-%m-%d")
    if PDF_SCOPE.upper() == "ONLY_SELECTED_CATEGORY":
        scope_label = f"{MAIN_CATEGORY} > {SUB_CATEGORY}"
    else:
        scope_label = "ALL SAVED HOT LEADS"

    df_master, tier_counts = build_hot_leads_dataframe(
        state["sellers"],
        state["products"],
        hot_threshold=HOT_LEAD_THRESHOLD,
        main_category=MAIN_CATEGORY,
        sub_category=SUB_CATEGORY,
        pdf_scope=PDF_SCOPE,
    )

    master_xlsx = OUTPUT_DIR / "flipkart_hot_leads_master.xlsx"
    master_pdf = OUTPUT_DIR / "flipkart_hot_leads_master.pdf"

    export_hot_excel(df_master, master_xlsx)
    export_hot_pdf(
        df_master,
        master_pdf,
        "Flipkart HOT Leads - Master Data Sheet",
        hot_threshold=HOT_LEAD_THRESHOLD,
        scope_label=scope_label,
    )

    shards = state.get("stats", {}).get("shards", [])
    total_scraped = sum(s.get("scraped", 0) for s in shards)
    total_blocks = sum(s.get("blocks", 0) for s in shards)

    cat_counts = {}
    if not df_master.empty:
        for val in df_master["Main Category"].fillna("Uncategorized").astype(str):
            for c in val.split(","):
                c = c.strip()
                if c:
                    cat_counts[c] = cat_counts.get(c, 0) + 1

    summary_lines = [
        "### Flipkart HOT Leads Run Summary",
        f"- **Date (IST):** {today_ist}",
        f"- **Category Selected:** {MAIN_CATEGORY} > {SUB_CATEGORY}",
        f"- **Custom Keywords:** {CUSTOM_KEYWORDS or 'None'}",
        f"- **Single PDF Scope:** {scope_label}",
        f"- **Shards merged:** {len(shards)}",
        f"- **Products scraped (this run):** {total_scraped}",
        f"- **Blocks / CAPTCHAs hit (this run):** {total_blocks}",
        f"- **Unique sellers in state:** {len(state['sellers'])}",
        f"- **Tier breakdown (all cumulative sellers):** {tier_counts}",
        f"- **HOT LEADS in single PDF & Excel:** {len(df_master)}",
        f"- **Category breakdown (in PDF):** {cat_counts}",
        f"- **Output files:** `output/flipkart_hot_leads_master.pdf` & `output/flipkart_hot_leads_master.xlsx`",
        f"- **Threshold:** Lead Score >= {HOT_LEAD_THRESHOLD}",
    ]
    if total_blocks > 0:
        summary_lines.append(
            "- **Note:** Flipkart blocks detected. Add residential proxies to `PROXY_LIST` secret or lower batch size."
        )
    summary_md = "\n".join(summary_lines) + "\n"
    print(summary_md)

    gh_summary = os.getenv("GITHUB_STEP_SUMMARY")
    if gh_summary:
        with open(gh_summary, "a", encoding="utf-8") as f:
            f.write(summary_md)


def run_merge():
    base_state = load_json_state(STATE_FILE)
    extra_states = []
    if SHARD_DIR.exists():
        for fp in sorted(SHARD_DIR.glob("shard_*.json")):
            extra_states.append(load_json_state(fp))
    merged = merge_states(base_state, extra_states)
    export_and_summarize(merged)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--mode", choices=["scrape", "merge", "full"], default="full")
    parser.add_argument("--shard-id", type=int, default=0)
    parser.add_argument("--total-shards", type=int, default=1)
    args = parser.parse_args()

    if args.mode == "scrape":
        SHARD_DIR.mkdir(parents=True, exist_ok=True)
        out_path = SHARD_DIR / f"shard_{args.shard_id}.json"
        run_scrape(args.shard_id, args.total_shards, out_path)
    elif args.mode == "merge":
        run_merge()
    else:
        SHARD_DIR.mkdir(parents=True, exist_ok=True)
        out_path = SHARD_DIR / "shard_0.json"
        shard_state = run_scrape(0, 1, out_path)
        merged = merge_states(load_json_state(STATE_FILE), [shard_state])
        export_and_summarize(merged)


if __name__ == "__main__":
    main()
