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


BASE_DIR = Path(__file__).parent
STATE_DIR = BASE_DIR / "state"
OUTPUT_DIR = BASE_DIR / "output"
SHARD_DIR = BASE_DIR / "shard_output"
STATE_FILE = STATE_DIR / "scraper_state.json"

IST = timezone(timedelta(hours=5, minutes=30))

# Consumer electronics & mobile accessories discovery pool (40 keywords)
# Shards automatically split this list evenly across parallel runners
KEYWORDS = [
    "power bank 10000mah",
    "power bank 20000mah fast charging",
    "magsafe wireless power bank",
    "mini pocket power bank",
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
    "mobile stand desk holder",
    "car phone holder dashboard",
    "selfie stick tripod bluetooth",
    "overhead phone tripod",
    "ring light with tripod",
    "wireless lavalier microphone",
    "usb c hub multiport adapter",
    "otg adapter type c",
    "laptop cooling pad",
    "laptop stand aluminium",
    "smartwatch bluetooth calling",
    "extension board surge protector",
    "phone screen cleaner kit",
    "cable protector organizer",
]

# Skip Page 1-2 winners; target buried / struggling listings
START_PAGE = _env_int("START_PAGE", 3)
END_PAGE = _env_int("END_PAGE", 10)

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
PRICE_MIN = _env_int("PRICE_MIN", 249)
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
