import os
import re
from datetime import timedelta, timezone
from pathlib import Path


def _env_int(name: str, default: int) -> int:
    try:
        return int(os.getenv(name, str(default)).strip())
    except Exception:
        return default


def _env_float(name: str, default: float) -> float:
    try:
        return float(os.getenv(name, str(default)).strip())
    except Exception:
        return default


def _env_bool(name: str, default: bool) -> bool:
    raw = os.getenv(name)
    if raw is None or raw.strip() == "":
        return default
    return raw.strip().lower() in ("1", "true", "yes", "y", "on")


def norm_cat_token(text: str) -> str:
    return re.sub(r"[^a-z0-9]", "", str(text or "").lower())


BASE_DIR = Path(__file__).parent
STATE_DIR = BASE_DIR / "state"
OUTPUT_DIR = BASE_DIR / "output"
SHARD_DIR = BASE_DIR / "shard_output"
STATE_FILE = STATE_DIR / "scraper_state.json"

IST = timezone(timedelta(hours=5, minutes=30))

# =========================================================
# CATEGORY & SUB-CATEGORY TAXONOMY (11 Main | 26 Sub)
# =========================================================
CATEGORIES = {
    "Electronics": {
        "Power Banks": [
            "power bank 10000mah",
            "power bank 20000mah fast charging",
            "magsafe wireless power bank",
            "mini pocket power bank",
        ],
        "Mobile Accessories": [
            "mobile stand desk holder",
            "car phone holder dashboard",
            "selfie stick tripod bluetooth",
            "overhead phone tripod",
            "ring light with tripod",
            "phone screen cleaner kit",
            "cable protector organizer",
        ],
        "Chargers & Cables": [
            "type c fast charging cable",
            "magnetic silicone usb c cable",
            "65w type c to type c cable",
            "3 in 1 charging cable",
            "lightning fast charging cable",
            "braided usb charging cable",
            "mobile charger 25w fast",
            "33w fast charger adapter",
            "65w gan charger",
            "dual port usb charger",
            "car charger fast charging",
            "wireless charging pad",
        ],
        "Audio & Earbuds": [
            "wireless earbuds bluetooth",
            "tws earbuds gaming low latency",
            "anc wireless earbuds",
            "bluetooth neckband earphones",
            "wired earphones type c",
            "over ear bluetooth headphones",
            "portable bluetooth speaker",
            "mini wireless speaker",
            "soundbar bluetooth speaker",
            "party bluetooth speaker",
            "wireless lavalier microphone",
        ],
        "Smartwatches & Wearables": [
            "smartwatch bluetooth calling",
            "fitness band tracker",
            "smartwatch silicone strap",
        ],
        "Laptop & PC Accessories": [
            "usb c hub multiport adapter",
            "otg adapter type c",
            "laptop cooling pad",
            "laptop stand aluminium",
            "wireless mouse ergonomic",
            "mechanical keyboard usb",
        ],
    },
    "Clothing & Apparel": {
        "Men Clothing": [
            "men cotton t shirt",
            "men casual shirt slim fit",
            "men jogger track pants",
            "men denim jeans",
        ],
        "Women Clothing": [
            "women cotton kurti",
            "women western top",
            "women palazzo pants",
            "women saree festive",
        ],
        "Kids Clothing": [
            "kids cotton t shirt set",
            "girls frock dress cotton",
            "boys shorts tshirt combo",
        ],
        "Activewear & Winterwear": [
            "men gym dry fit tshirt",
            "women sports bra leggings",
            "unisex hoodie sweatshirt",
        ],
    },
    "Footwear": {
        "Men Footwear": [
            "men running shoes lightweight",
            "men casual sneakers",
            "men leather sandals slippers",
        ],
        "Women Footwear": [
            "women casual sneakers",
            "women flat sandals ethnic",
            "women walking shoes",
        ],
    },
    "Home & Kitchen": {
        "Kitchen Tools & Appliances": [
            "manual vegetable chopper",
            "stainless steel lunch box",
            "insulated water bottle steel",
            "airtight kitchen storage containers",
        ],
        "Home Decor & Lighting": [
            "led study table lamp",
            "wall clock modern silent",
            "cotton bedsheet double king",
            "curtains door window",
        ],
        "Home Organization": [
            "wardrobe clothes organizer bag",
            "shoe rack collapsible",
            "extension board surge protector",
        ],
    },
    "Beauty & Personal Care": {
        "Skincare & Grooming": [
            "vitamin c face serum",
            "sunscreen spf 50 gel",
            "beard trimmer men cordless",
            "hair dryer foldable",
        ],
        "Personal Care Accessories": [
            "electric toothbrush rechargeable",
            "makeup brush set",
        ],
    },
    "Sports & Fitness": {
        "Gym & Home Workout": [
            "resistance bands workout set",
            "yoga mat non slip 6mm",
            "adjustable dumbbells set",
            "gym shaker bottle protein",
        ],
        "Outdoor Sports": [
            "badminton racket carbon",
            "cricket bat tennis ball",
        ],
    },
    "Bags & Luggage": {
        "Backpacks & Travel Bags": [
            "laptop backpack waterproof",
            "duffel gym bag travel",
            "cabin trolley bag hard",
        ],
        "Wallets & Handbags": [
            "men leather wallet rfid",
            "women sling handbag",
        ],
    },
    "Toys & Baby Care": {
        "Toys & Games": [
            "educational building blocks toy",
            "remote control car rechargeable",
            "board game family strategy",
        ],
        "Baby Essentials": [
            "baby diaper bag backpack",
            "baby feeding bottle bpa free",
        ],
    },
    "Automotive Accessories": {
        "Car Accessories": [
            "car vacuum cleaner portable",
            "car seat cushion neck pillow",
            "car dashboard perfume",
        ],
        "Bike Accessories": [
            "bike mobile holder waterproof",
            "riding gloves bike knuckle",
        ],
    },
    "Stationery & Office": {
        "Office & Desk Supplies": [
            "desk organizer pen holder",
            "whiteboard marker stand",
            "hardbound notebook diary a5",
        ],
    },
    "Jewellery & Watches": {
        "Fashion Jewellery": [
            "oxidised jhumka earrings women",
            "men stainless steel chain bracelet",
        ],
        "Watches": [
            "men analog watch leather strap",
            "women analog watch rose gold",
        ],
    },
}

# Runtime Category Selection (driven by GitHub Actions inputs or env vars)
MAIN_CATEGORY = os.getenv("MAIN_CATEGORY", "ALL").strip() or "ALL"
SUB_CATEGORY = os.getenv("SUB_CATEGORY", "ALL").strip() or "ALL"
CUSTOM_KEYWORDS = os.getenv("CUSTOM_KEYWORDS", "").strip()
PDF_SCOPE = os.getenv("PDF_SCOPE", "ALL_SAVED_HOT_LEADS").strip() or "ALL_SAVED_HOT_LEADS"


def infer_category_from_keyword(keyword: str):
    """Maps any saved keyword back to (Main Category, Sub-Category) for older state records."""
    kw = str(keyword or "").strip().lower()
    if not kw:
        return ("Uncategorized", "Uncategorized")

    for main_cat, subs in CATEGORIES.items():
        for sub_cat, kw_list in subs.items():
            for known in kw_list:
                if known.lower() == kw:
                    return (main_cat, sub_cat)

    # Substring fallback heuristics
    heuristics = [
        (["power bank", "powerbank", "magsafe"], ("Electronics", "Power Banks")),
        (["cable", "charger", "gan ", "charging pad", "adapter"], ("Electronics", "Chargers & Cables")),
        (["earbud", "earphone", "neckband", "headphone", "speaker", "soundbar", "microphone", "tws"], ("Electronics", "Audio & Earbuds")),
        (["smartwatch", "fitness band", "strap"], ("Electronics", "Smartwatches & Wearables")),
        (["laptop", "hub", "otg", "cooling pad", "mouse", "keyboard"], ("Electronics", "Laptop & PC Accessories")),
        (["mobile stand", "tripod", "ring light", "phone holder", "cleaner kit", "cable protector"], ("Electronics", "Mobile Accessories")),
        (["extension board", "organizer", "shoe rack"], ("Home & Kitchen", "Home Organization")),
        (["kurti", "saree", "palazzo", "women top"], ("Clothing & Apparel", "Women Clothing")),
        (["men shirt", "t shirt", "jeans", "jogger"], ("Clothing & Apparel", "Men Clothing")),
        (["kids", "girls frock", "boys shorts"], ("Clothing & Apparel", "Kids Clothing")),
        (["hoodie", "gym dry fit", "leggings", "sports bra"], ("Clothing & Apparel", "Activewear & Winterwear")),
        (["shoe", "sneaker", "sandal", "slipper"], ("Footwear", "Men Footwear")),
    ]
    for terms, pair in heuristics:
        if any(t in kw for t in terms):
            return pair
    return ("Custom", "Custom")


def resolve_keyword_plan(main_category="ALL", sub_category="ALL", custom_keywords=""):
    """Returns deduplicated list of {keyword, main_category, sub_category} dicts."""
    mc_raw = str(main_category or "ALL").strip() or "ALL"
    sc_raw = str(sub_category or "ALL").strip() or "ALL"
    ck_raw = str(custom_keywords or "").strip()

    def _match_main(name):
        if norm_cat_token(name) in ("", "all"):
            return None
        target = norm_cat_token(name)
        for m in CATEGORIES:
            if norm_cat_token(m) == target:
                return m
        for m in CATEGORIES:
            if target in norm_cat_token(m) or norm_cat_token(m) in target:
                return m
        return None

    matched_main = _match_main(mc_raw)

    # Custom keywords override discovery list
    if ck_raw:
        plan = []
        seen = set()
        label_main = matched_main or (mc_raw if mc_raw.upper() != "ALL" else "Custom")
        label_sub = sc_raw if sc_raw.upper() != "ALL" else "Custom Keywords"
        for item in re.split(r"[\r\n,]+", ck_raw):
            kw = item.strip()
            if kw and kw.lower() not in seen:
                seen.add(kw.lower())
                plan.append(
                    {"keyword": kw, "main_category": label_main, "sub_category": label_sub}
                )
        return plan

    # Determine candidate main categories
    if mc_raw.upper() == "ALL":
        candidate_mains = list(CATEGORIES.keys())
    elif matched_main:
        candidate_mains = [matched_main]
    else:
        # User supplied an unlisted category name — use it directly as keyword
        return [
            {
                "keyword": mc_raw,
                "main_category": mc_raw.title(),
                "sub_category": sc_raw.title() if sc_raw.upper() != "ALL" else "General",
            }
        ]

    # Determine sub-categories
    sub_tokens = [
        t.strip() for t in re.split(r"[\r\n,]+", sc_raw) if t.strip() and t.strip().upper() != "ALL"
    ]

    plan = []
    seen = set()
    if not sub_tokens:
        for m in candidate_mains:
            for s, kw_list in CATEGORIES[m].items():
                for kw in kw_list:
                    if kw.lower() not in seen:
                        seen.add(kw.lower())
                        plan.append({"keyword": kw, "main_category": m, "sub_category": s})
        return plan

    for tok in sub_tokens:
        tok_norm = norm_cat_token(tok)
        matched_any = False
        for m in candidate_mains:
            for s, kw_list in CATEGORIES[m].items():
                s_norm = norm_cat_token(s)
                if tok_norm == s_norm or tok_norm in s_norm or s_norm in tok_norm:
                    matched_any = True
                    for kw in kw_list:
                        if kw.lower() not in seen:
                            seen.add(kw.lower())
                            plan.append({"keyword": kw, "main_category": m, "sub_category": s})
        if not matched_any and tok.lower() not in seen:
            seen.add(tok.lower())
            fallback_main = matched_main or "Custom"
            plan.append(
                {"keyword": tok, "main_category": fallback_main, "sub_category": tok.title()}
            )
    return plan


# Full catalog flat list (backward-compatible)
ALL_KEYWORD_ITEMS = resolve_keyword_plan("ALL", "ALL", "")
KEYWORDS = [x["keyword"] for x in ALL_KEYWORD_ITEMS]

# Skip Page 1-2 winners; target buried / struggling listings
START_PAGE = _env_int("START_PAGE", 3)
END_PAGE = _env_int("END_PAGE", 8)

# Safe per-shard batch caps & timings
MAX_PRODUCTS_PER_SHARD = _env_int("MAX_PRODUCTS_PER_SHARD", 120)
REFRESH_PRODUCT_DAYS = _env_int("REFRESH_PRODUCT_DAYS", 14)
DELAY_MIN_SEC = _env_float("DELAY_MIN_SEC", 2.8)
DELAY_MAX_SEC = _env_float("DELAY_MAX_SEC", 5.5)
MAX_CONSECUTIVE_BLOCKS = _env_int("MAX_CONSECUTIVE_BLOCKS", 3)

# Viewport & runtime controls
HEADLESS = _env_bool("HEADLESS", True)
USE_MOBILE_VIEWPORT = _env_bool("USE_MOBILE_VIEWPORT", True)
CHECK_OTHER_SELLERS = _env_bool("CHECK_OTHER_SELLERS", False)

# Lead qualification thresholds
HOT_LEAD_THRESHOLD = _env_int("HOT_LEAD_THRESHOLD", 65)
PRICE_MIN = _env_int("PRICE_MIN", 199)
PRICE_MAX = _env_int("PRICE_MAX", 15000)

# Official flagship stores & mega-retailers excluded from cold outreach
EXCLUDE_SELLER_REGEX = re.compile(
    r"(official|retailnet|supercomnet|indiflashmart|mpdsleretail|corseca|appario|cloudtail|flipkart|omnitechretail|consultingrooms|wizrob)",
    re.IGNORECASE,
)

# Flipkart selectors (update here if Flipkart updates DOM)
SELECTORS = {
    "product_links": "a[href*='/p/']",
    "desktop_seller_name_primary": "#sellerName > span",
    "desktop_seller_name_fallback": "#sellerName",
    "seller_popup_container": "[role='dialog'], [class*='bottom'], [class*='modal'], [class*='Sheet']",
    "other_sellers_text": "See other sellers",
}
