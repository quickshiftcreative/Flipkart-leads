import re
from config import HOT_LEAD_THRESHOLD, EXCLUDE_SELLER_REGEX, PRICE_MIN, PRICE_MAX


def clean_raw_text(val):
    """Strip XML-illegal chars and outer edges ONLY. Keeps spaces, casing, digits & symbols verbatim."""
    if val is None:
        return ""
    s = str(val)
    return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", s).strip()


def normalize_seller_key(exact_name):
    """Internal deduplication key only — never used for display or Excel Exact Seller Name."""
    if not exact_name:
        return ""
    return re.sub(r"[^a-z0-9]", "", str(exact_name).lower())


def extract_contacts_and_bio_flags(about_text, exact_name):
    about_text = clean_raw_text(about_text)
    emails = sorted(
        set(re.findall(r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}", about_text))
    )
    domains = []
    for d in re.findall(
        r"(?:https?://)?(?:www\.)?[a-zA-Z0-9-]+\.(?:com|in|co\.in|net|org|store|shop)\b",
        about_text,
        flags=re.IGNORECASE,
    ):
        dl = d.lower()
        if "flipkart." in dl:
            continue
        if any(dl in e.lower() for e in emails):
            continue
        domains.append(d)

    clues = emails + sorted(set(domains))
    norm_bio = normalize_seller_key(about_text)
    norm_name = normalize_seller_key(exact_name)

    has_address_dump = bool(
        re.search(
            r"\b(flat\s*no|street\s*no|ground\s*floor|plot\s*no|p\s*no|sector\s*\d|apartment|gali\s*no|house\s*no|mahipalpur)\b",
            about_text,
            re.IGNORECASE,
        )
    )
    is_weak_bio = (
        not about_text
        or len(about_text) < 25
        or (norm_bio and norm_bio == norm_name)
        or has_address_dump
    )
    has_brand_cue = (
        not is_weak_bio
        and len(about_text) >= 50
        and bool(
            re.search(
                r"\b(brand|designs?|develops?|manufactur|head\s*office|power\s*bank|earphones?|speaker|accessories|electronics|store|support\s*team)\b",
                about_text,
                re.IGNORECASE,
            )
        )
    )

    if clues and has_brand_cue:
        bio_flag = "Contact + Brand Cue"
    elif has_address_dump:
        bio_flag = "Raw Address Dump"
    elif is_weak_bio:
        bio_flag = "Weak / Empty Bio"
    elif has_brand_cue:
        bio_flag = "Brand Cue"
    else:
        bio_flag = "Standard Bio"

    return {
        "contact_clue": ", ".join(clues) if clues else "",
        "is_weak_bio": is_weak_bio,
        "has_brand_cue": has_brand_cue,
        "bio_flag": bio_flag,
    }


def score_seller(seller, seller_products, hot_threshold=None):
    threshold = HOT_LEAD_THRESHOLD if hot_threshold is None else hot_threshold
    exact_name = clean_raw_text(seller.get("exact_seller_name"))

    base_out = {
        "score": 0,
        "tier": "SKIP",
        "sq_pq_gap": None,
        "est_annual_velocity": None,
        "sponsored_p3_plus": False,
        "contact_clue": "",
        "bio_flag": "",
        "signals": "",
        "pitch": "",
    }

    if not exact_name:
        base_out["signals"] = "Missing seller name"
        return base_out

    # Hard disqualifier 1: official / mega-retailer
    if EXCLUDE_SELLER_REGEX.search(exact_name):
        base_out["signals"] = "Official brand / mega-retailer excluded"
        base_out["pitch"] = "Skip cold outreach"
        return base_out

    # Hard disqualifier 2: all scraped prices outside sweet-spot
    prices = [p.get("Price (INR)") for p in seller_products if p.get("Price (INR)") is not None]
    if prices and all((pr < PRICE_MIN or pr > PRICE_MAX) for pr in prices):
        base_out["signals"] = f"Out of price band (Rs.{min(prices)}-Rs.{max(prices)})"
        base_out["pitch"] = "Skip (margin filter)"
        return base_out

    sq = seller.get("service_quality")
    pq = seller.get("product_quality")
    qs = seller.get("quality_score")
    ss = seller.get("speed_score")
    sold_num = seller.get("sold_num")
    tenure_mo = seller.get("tenure_months")
    about_text = seller.get("about_seller") or ""

    # Hard disqualifier 3: dead / broken operations
    if (
        ss is not None and ss < 65
        and sq is not None and sq < 3.5
        and sold_num is not None and sold_num < 300
    ):
        base_out["signals"] = "Low speed, poor service & tiny volume (likely inactive)"
        base_out["pitch"] = "Skip (operations risk)"
        return base_out

    signals = []
    pitches = []
    score = 0

    sq_pq_gap = None
    if sq is not None and pq is not None:
        sq_pq_gap = round(sq - pq, 2)
        # Signal 1: Service vs Product Quality gap
        if sq >= 4.0 and pq <= 3.7 and sq_pq_gap >= 0.8:
            score += 25
            signals.append(f"SQ {sq} vs PQ {pq} gap ({sq_pq_gap})")
            pitches.append("Listing accuracy & return-reduction audit")
        elif sq >= 4.0 and pq <= 3.9 and sq_pq_gap >= 0.5:
            score += 12
            signals.append(f"SQ {sq} vs PQ {pq} mild gap ({sq_pq_gap})")
            pitches.append("Product positioning & A+ image revamp")

    # Signal 2: Quality Score weakness
    if qs is not None:
        if qs < 60:
            score += 22
            signals.append(f"Critical QS {qs}%")
            pitches.append("Account health rescue")
        elif qs < 78:
            score += 14
            signals.append(f"Below-avg QS {qs}%")
        elif qs < 85:
            score += 6
            signals.append(f"Moderate QS {qs}%")

    # Signal 3: Operational dispatch readiness
    if ss is not None:
        if ss >= 85:
            score += 10
            signals.append(f"Strong Speed {ss}%")
        elif ss >= 80:
            score += 5
            signals.append(f"Decent Speed {ss}%")

    # Signal 4: Velocity vs tenure
    est_annual_velocity = None
    if sold_num is not None and tenure_mo and tenure_mo > 0:
        est_annual_velocity = int(round(sold_num / (tenure_mo / 12.0)))
        if tenure_mo >= 24 and est_annual_velocity < 600:
            score += 18
            signals.append(f"Stagnant velocity (~{est_annual_velocity}/yr)")
            pitches.append("SEO, ads & growth scaling")
        elif tenure_mo <= 18 and sold_num >= 2000 and (qs is None or qs < 75):
            score += 18
            signals.append(f"High volume ({sold_num}) + low QS risk")
            pitches.append("Urgent catalog & QC alignment")
        elif tenure_mo >= 24 and est_annual_velocity < 1500:
            score += 8
            signals.append(f"Room to scale (~{est_annual_velocity}/yr)")

    # Signal 5: Ranking & listing weaknesses
    sponsored_p3_plus = False
    if seller_products:
        pages = [p.get("Search Page") or 0 for p in seller_products]
        deepest_page = max(pages) if pages else 0
        if deepest_page >= 5:
            score += 18
            signals.append(f"Buried on Page {deepest_page}")
            pitches.append("Keyword & ranking recovery")
        elif deepest_page >= 3:
            score += 12
            signals.append(f"Low rank (Page {deepest_page})")
            pitches.append("Search rank & visibility boost")

        if any(p.get("Sponsored") and (p.get("Search Page") or 0) >= 3 for p in seller_products):
            sponsored_p3_plus = True
            score += 6
            signals.append("Sponsored ad still on Page 3+")
            pitches.append("Flipkart Ads optimization")

        img_counts = [p["Image Count"] for p in seller_products if p.get("Image Count") is not None]
        if img_counts and min(img_counts) <= 3:
            score += 8
            signals.append(f"Low images ({min(img_counts)})")
            pitches.append("Infographic & product shoot")

        if any(p.get("F-Assured") is False for p in seller_products):
            score += 6
            signals.append("No F-Assured badge")

        if any(
            (p.get("Discount %") or 0) >= 55 and (p.get("Review Count") or 0) < 100
            for p in seller_products
        ):
            score += 7
            signals.append("Heavy discount + low reviews")

        hl_counts = [p["Highlights Count"] for p in seller_products if p.get("Highlights Count") is not None]
        if hl_counts and min(hl_counts) <= 2:
            score += 5
            signals.append("Weak highlights/bullets")

        if any(p.get("Stock Warning") for p in seller_products):
            score += 4
            signals.append("Low stock / OOS flag")

    # Signal 6: About Seller & Contact Clue
    bio_info = extract_contacts_and_bio_flags(about_text, exact_name)
    if bio_info["contact_clue"]:
        score += 10
        signals.append("Public contact in About Seller")
    if bio_info["has_brand_cue"]:
        score += 6
        signals.append("Brand/store clue in bio")
        pitches.append("Brand-building & store revamp")
    if bio_info["is_weak_bio"]:
        score += 8
        signals.append(bio_info["bio_flag"])
        pitches.append("Store bio & trust revamp")

    score = min(100, score)

    if score >= threshold:
        tier = "HOT LEAD"
    elif score >= 45:
        tier = "WARM LEAD"
    elif score >= 25:
        tier = "GROWTH PITCH"
    else:
        tier = "LOW / MONITOR"

    unique_pitches = list(dict.fromkeys(pitches))
    pitch_text = " | ".join(unique_pitches) if unique_pitches else "General catalog audit"
    if pq is not None and pq <= 2.5:
        pitch_text += " (verify stock quality first)"

    return {
        "score": score,
        "tier": tier,
        "sq_pq_gap": sq_pq_gap,
        "est_annual_velocity": est_annual_velocity,
        "sponsored_p3_plus": sponsored_p3_plus,
        "contact_clue": bio_info["contact_clue"],
        "bio_flag": bio_info["bio_flag"],
        "signals": " | ".join(signals),
        "pitch": pitch_text,
    }
