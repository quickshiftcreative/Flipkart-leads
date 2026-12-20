import re
from collections import Counter
from datetime import datetime
from urllib.parse import parse_qs, urlencode, urlparse, urlunparse
from xml.sax.saxutils import escape

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

from config import HOT_LEAD_THRESHOLD, IST, infer_category_from_keyword, norm_cat_token
from scoring import score_seller

HOT_COLUMNS = [
    "Exact Seller Name",
    "Main Category",
    "Sub-Category",
    "Lead Score",
    "Priority Tier",
    "Seller Rating",
    "Tenure",
    "Product Sold",
    "Est. Annual Velocity",
    "Quality Score %",
    "Speed Score %",
    "Product Quality",
    "Service Quality",
    "SQ-PQ Gap",
    "Products Scraped",
    "Deepest Page",
    "Best Rank",
    "Worst Rank",
    "Sponsored P3+",
    "Keywords",
    "Sample Price (INR)",
    "Sample Discount %",
    "Sample Product Rating",
    "Sample Review Count",
    "Min Image Count",
    "Min Highlights Count",
    "F-Assured",
    "Stock Warning",
    "Other Sellers Seen",
    "Public Contact Clue",
    "Bio Flag",
    "Pain Signals",
    "Recommended Pitch",
    "About Seller (Raw)",
    "Sample Product URL",
    "All Product URLs",
    "Normalized Key",
    "First Seen",
    "Last Updated",
]


def clean_flipkart_url(url):
    """Produces a short, valid clickable Flipkart URL by keeping pid and stripping tracking clutter."""
    s = str(url or "").strip()
    if not s:
        return ""
    if not s.startswith("http"):
        return ""
    try:
        parsed = urlparse(s)
        if "flipkart.com" in parsed.netloc.lower():
            qs = parse_qs(parsed.query)
            if qs.get("pid"):
                clean_q = urlencode({"pid": qs["pid"][0]})
                return urlunparse(("https", parsed.netloc, parsed.path, "", clean_q, ""))
    except Exception:
        pass
    return s


def _pick_min(vals):
    clean = [v for v in vals if v is not None]
    return min(clean) if clean else None


def _pick_max(vals):
    clean = [v for v in vals if v is not None]
    return max(clean) if clean else None


def _row_matches_category_filter(main_cats, sub_cats, keywords_str, req_main, req_sub):
    mc_req = str(req_main or "ALL").strip()
    sc_req = str(req_sub or "ALL").strip()

    if mc_req.upper() != "ALL":
        mc_norm = norm_cat_token(mc_req)
        row_main_norms = [norm_cat_token(c) for c in main_cats]
        if not any(mc_norm == rm or mc_norm in rm or rm in mc_norm for rm in row_main_norms if rm):
            return False

    sub_tokens = [t.strip() for t in re.split(r"[\r\n,]+", sc_req) if t.strip() and t.strip().upper() != "ALL"]
    if sub_tokens:
        haystack = [norm_cat_token(c) for c in sub_cats] + [norm_cat_token(keywords_str)]
        matched = False
        for tok in sub_tokens:
            tn = norm_cat_token(tok)
            if any(tn and (tn in h or h in tn) for h in haystack if h):
                matched = True
                break
        if not matched:
            return False

    return True


def build_hot_leads_dataframe(
    sellers_map,
    products_list,
    hot_threshold=None,
    main_category="ALL",
    sub_category="ALL",
    pdf_scope="ALL_SAVED_HOT_LEADS",
):
    threshold = HOT_LEAD_THRESHOLD if hot_threshold is None else hot_threshold
    prods_by_seller = {}
    for p in products_list:
        k = p.get("Normalized Key") or ""
        if k:
            prods_by_seller.setdefault(k, []).append(p)

    rows = []
    tier_counts = {"HOT LEAD": 0, "WARM LEAD": 0, "GROWTH PITCH": 0, "LOW / MONITOR": 0, "SKIP": 0}
    filter_active = str(pdf_scope or "").upper() == "ONLY_SELECTED_CATEGORY"

    for norm_key, s in sellers_map.items():
        if not norm_key:
            continue
        sp = prods_by_seller.get(norm_key, [])
        res = score_seller(s, sp, hot_threshold=threshold)
        tier_counts[res["tier"]] = tier_counts.get(res["tier"], 0) + 1

        if res["tier"] != "HOT LEAD":
            continue

        main_cats = []
        sub_cats = []
        for p in sp:
            mc = str(p.get("Main Category") or "").strip()
            sc = str(p.get("Sub-Category") or "").strip()
            if not mc or not sc:
                inf_mc, inf_sc = infer_category_from_keyword(p.get("Keyword") or "")
                mc = mc or inf_mc
                sc = sc or inf_sc
            if mc:
                main_cats.append(mc)
            if sc:
                sub_cats.append(sc)

        unique_main = list(dict.fromkeys(main_cats)) or ["Uncategorized"]
        unique_sub = list(dict.fromkeys(sub_cats)) or ["Uncategorized"]
        keywords_str = ", ".join(dict.fromkeys(str(p.get("Keyword")) for p in sp if p.get("Keyword")))

        if filter_active and not _row_matches_category_filter(
            unique_main, unique_sub, keywords_str, main_category, sub_category
        ):
            continue

        sp_sorted = sorted(sp, key=lambda x: (x.get("Search Page") or 999, x.get("Rank on Page") or 999))
        sample = sp_sorted[0] if sp_sorted else {}

        clean_urls = []
        for p in sp_sorted:
            cu = clean_flipkart_url(p.get("Product URL") or "")
            if cu and cu not in clean_urls:
                clean_urls.append(cu)
        sample_url = clean_urls[0] if clean_urls else ""

        other_sellers = ", ".join(
            dict.fromkeys(
                name.strip()
                for p in sp
                for name in str(p.get("Other Sellers Seen") or "").split(",")
                if name.strip()
            )
        )

        f_assured_val = ""
        if sp:
            if any(p.get("F-Assured") is True for p in sp) and not any(p.get("F-Assured") is False for p in sp):
                f_assured_val = "Yes"
            elif any(p.get("F-Assured") is False for p in sp):
                f_assured_val = "No" if not any(p.get("F-Assured") is True for p in sp) else "Mixed"

        rows.append(
            {
                "Exact Seller Name": str(s.get("exact_seller_name") or ""),
                "Main Category": ", ".join(unique_main),
                "Sub-Category": ", ".join(unique_sub),
                "Lead Score": res["score"],
                "Priority Tier": "HOT LEAD",
                "Seller Rating": s.get("seller_rating"),
                "Tenure": s.get("tenure_raw") or "",
                "Product Sold": s.get("sold_raw") or "",
                "Est. Annual Velocity": res["est_annual_velocity"],
                "Quality Score %": s.get("quality_score"),
                "Speed Score %": s.get("speed_score"),
                "Product Quality": s.get("product_quality"),
                "Service Quality": s.get("service_quality"),
                "SQ-PQ Gap": res["sq_pq_gap"],
                "Products Scraped": len(sp),
                "Deepest Page": _pick_max([p.get("Search Page") for p in sp]),
                "Best Rank": _pick_min([p.get("Rank on Page") for p in sp]),
                "Worst Rank": _pick_max([p.get("Rank on Page") for p in sp]),
                "Sponsored P3+": "Yes" if res["sponsored_p3_plus"] else "No",
                "Keywords": keywords_str,
                "Sample Price (INR)": sample.get("Price (INR)"),
                "Sample Discount %": sample.get("Discount %"),
                "Sample Product Rating": sample.get("Product Rating"),
                "Sample Review Count": sample.get("Review Count"),
                "Min Image Count": _pick_min([p.get("Image Count") for p in sp]),
                "Min Highlights Count": _pick_min([p.get("Highlights Count") for p in sp]),
                "F-Assured": f_assured_val,
                "Stock Warning": "Yes" if any(p.get("Stock Warning") for p in sp) else "No",
                "Other Sellers Seen": other_sellers,
                "Public Contact Clue": res["contact_clue"],
                "Bio Flag": res["bio_flag"],
                "Pain Signals": res["signals"],
                "Recommended Pitch": res["pitch"],
                "About Seller (Raw)": s.get("about_seller") or "",
                "Sample Product URL": sample_url,
                "All Product URLs": " | ".join(clean_urls[:5]),
                "Normalized Key": norm_key,
                "First Seen": s.get("first_seen") or "",
                "Last Updated": str(s.get("last_updated") or ""),
            }
        )

    df = pd.DataFrame(rows, columns=HOT_COLUMNS)
    if not df.empty:
        df = df.sort_values(
            by=["Lead Score", "SQ-PQ Gap", "Products Scraped"],
            ascending=[False, False, False],
            na_position="last",
        ).reset_index(drop=True)
    return df, tier_counts


def export_hot_excel(df_hot, xlsx_path):
    """Exports 1 consolidated sheet: HOT_LEADS only, with exact raw Seller Name and clickable hyperlinks."""
    xlsx_path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(xlsx_path, engine="openpyxl") as writer:
        df_hot.to_excel(writer, sheet_name="HOT_LEADS", index=False)

    wb = load_workbook(xlsx_path)
    ws = wb["HOT_LEADS"]
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    header_fill = PatternFill("solid", fgColor="111827")
    header_font = Font(bold=True, color="FFFFFF", size=10)
    zebra_fill = PatternFill("solid", fgColor="F9FAFB")
    hot_fill = PatternFill("solid", fgColor="DCFCE7")
    hot_font = Font(bold=True, color="166534", size=9)
    link_font = Font(color="1D4ED8", underline="single", size=9)

    headers = [cell.value for cell in ws[1]]
    tier_col = headers.index("Priority Tier") + 1
    exact_name_col = headers.index("Exact Seller Name") + 1
    url_col = headers.index("Sample Product URL") + 1
    literal_text_cols = {
        exact_name_col,
        headers.index("About Seller (Raw)") + 1,
        headers.index("Public Contact Clue") + 1,
        headers.index("Normalized Key") + 1,
    }
    wrap_cols = {
        headers.index("Main Category") + 1,
        headers.index("Sub-Category") + 1,
        headers.index("Keywords") + 1,
        headers.index("Other Sellers Seen") + 1,
        headers.index("Pain Signals") + 1,
        headers.index("Recommended Pitch") + 1,
        headers.index("About Seller (Raw)") + 1,
        headers.index("All Product URLs") + 1,
    }

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 28

    for r in range(2, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(row=r, column=c)
            if r % 2 == 1:
                cell.fill = zebra_fill
            cell.alignment = Alignment(
                vertical="top",
                wrap_text=(c in wrap_cols),
                horizontal="left",
            )
            if c in literal_text_cols and cell.value is not None:
                cell.value = str(cell.value)
                cell.data_type = "s"
                cell.number_format = "@"

        t_cell = ws.cell(row=r, column=tier_col)
        t_cell.fill = hot_fill
        t_cell.font = hot_font
        t_cell.alignment = Alignment(horizontal="center", vertical="top")

        u_cell = ws.cell(row=r, column=url_col)
        u_val = str(u_cell.value or "").strip()
        if u_val.startswith("http"):
            u_cell.hyperlink = u_val
            u_cell.font = link_font

    for col_idx, col_name in enumerate(headers, start=1):
        col_letter = get_column_letter(col_idx)
        max_len = len(str(col_name or ""))
        for r in range(2, min(ws.max_row + 1, 250)):
            val = ws.cell(row=r, column=col_idx).value
            if val is not None:
                max_len = max(max_len, min(46, len(str(val))))
        ws.column_dimensions[col_letter].width = max(12, min(46, max_len + 3))

    wb.save(xlsx_path)


def _fmt_val(val, suffix=""):
    if val is None or (isinstance(val, float) and pd.isna(val)) or str(val).strip() == "":
        return "-"
    if isinstance(val, float) and val.is_integer():
        return f"{int(val)}{suffix}"
    return f"{val}{suffix}"


def _pdf_safe(val, max_len=None, preserve_spaces=False):
    """Converts glyphs unsupported by Helvetica while preserving letters, numbers, case & spacing."""
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return "-"
    s = str(val)
    replacements = {
        "\u20b9": "Rs.",
        "\u2605": "*",
        "\u2022": "|",
        "\u00b7": "|",
        "\u2013": "-",
        "\u2014": "-",
        "\u2018": "'",
        "\u2019": "'",
        "\u201c": '"',
        "\u201d": '"',
    }
    for src, dst in replacements.items():
        s = s.replace(src, dst)
    s = s.encode("latin-1", "replace").decode("latin-1")
    if max_len and len(s) > max_len:
        s = s[: max_len - 3] + "..."
    out = escape(s)
    if preserve_spaces:
        out = out.replace("  ", " &nbsp;")
    return out


def _pdf_footer(canvas, doc, title):
    canvas.saveState()
    canvas.setFont("Helvetica", 6.8)
    canvas.setFillColor(colors.HexColor("#6B7280"))
    canvas.drawString(10, 7, f"{title}  |  HOT LEADS ONLY  |  Clickable Flipkart Product Links")
    canvas.drawRightString(doc.pagesize[0] - 10, 7, f"Page {doc.page}")
    canvas.restoreState()


def export_hot_pdf(
    df_hot,
    pdf_path,
    report_title,
    hot_threshold=HOT_LEAD_THRESHOLD,
    scope_label="ALL SAVED HOT LEADS",
):
    """Exports ONE clean, forward-ready Landscape A4 PDF with compact margins, categories & clickable links."""
    pdf_path.parent.mkdir(parents=True, exist_ok=True)
    doc = SimpleDocTemplate(
        str(pdf_path),
        pagesize=landscape(A4),
        leftMargin=10,
        rightMargin=10,
        topMargin=12,
        bottomMargin=18,
        title=report_title,
    )

    styles = {
        "title": ParagraphStyle("title", fontName="Helvetica-Bold", fontSize=13, textColor=colors.white, leading=16),
        "subtitle": ParagraphStyle("subtitle", fontName="Helvetica", fontSize=7.4, textColor=colors.HexColor("#D1D5DB"), leading=10),
        "kpi_lbl": ParagraphStyle("kpi_lbl", fontName="Helvetica-Bold", fontSize=6.2, textColor=colors.HexColor("#6B7280"), alignment=1),
        "kpi_val": ParagraphStyle("kpi_val", fontName="Helvetica-Bold", fontSize=10.5, textColor=colors.HexColor("#111827"), alignment=1),
        "cat_bar": ParagraphStyle("cat_bar", fontName="Helvetica", fontSize=6.8, textColor=colors.HexColor("#1F2937"), leading=9.2),
        "th": ParagraphStyle("th", fontName="Helvetica-Bold", fontSize=6.4, textColor=colors.white, leading=8.0, alignment=0),
        "cell": ParagraphStyle("cell", fontName="Helvetica", fontSize=6.0, textColor=colors.HexColor("#111827"), leading=7.8),
        "cell_bold": ParagraphStyle("cell_bold", fontName="Helvetica-Bold", fontSize=6.5, textColor=colors.HexColor("#111827"), leading=8.2),
        "score": ParagraphStyle("score", fontName="Helvetica-Bold", fontSize=7.6, textColor=colors.HexColor("#166534"), alignment=1, leading=9.2),
        "empty": ParagraphStyle("empty", fontName="Helvetica", fontSize=9.2, textColor=colors.HexColor("#374151"), alignment=1, spaceBefore=20),
    }

    now_ist = datetime.now(IST).strftime("%Y-%m-%d %H:%M IST")
    story = []

    # Header banner (820pt exact usable width on Landscape A4 with 10pt side margins)
    banner = Table(
        [
            [Paragraph(_pdf_safe(report_title), styles["title"])],
            [
                Paragraph(
                    _pdf_safe(
                        f"Generated: {now_ist}  |  Scope: {scope_label}  |  Filter: HOT LEAD ONLY (Score >= {hot_threshold}/100)  |  Source: Flipkart"
                    ),
                    styles["subtitle"],
                )
            ],
        ],
        colWidths=[820],
    )
    banner.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#111827")),
                ("LEFTPADDING", (0, 0), (-1, -1), 10),
                ("RIGHTPADDING", (0, 0), (-1, -1), 10),
                ("TOPPADDING", (0, 0), (0, 0), 8),
                ("BOTTOMPADDING", (0, 0), (0, 0), 1),
                ("TOPPADDING", (0, 1), (0, 1), 1),
                ("BOTTOMPADDING", (0, 1), (0, 1), 7),
            ]
        )
    )
    story.append(banner)
    story.append(Spacer(1, 3.5 * mm))

    total_hot = len(df_hot)
    avg_score = round(float(df_hot["Lead Score"].mean()), 1) if total_hot else 0
    with_contact = int((df_hot["Public Contact Clue"].fillna("").astype(str).str.strip() != "").sum()) if total_hot else 0
    spon_p3 = int((df_hot["Sponsored P3+"] == "Yes").sum()) if total_hot else 0

    cat_counter = Counter()
    if total_hot:
        for val in df_hot["Main Category"].fillna("Uncategorized").astype(str):
            for c in val.split(","):
                c = c.strip()
                if c:
                    cat_counter[c] += 1
    cat_count = len(cat_counter)

    kpi_tbl = Table(
        [
            [
                Paragraph("TOTAL HOT LEADS", styles["kpi_lbl"]),
                Paragraph("AVG LEAD SCORE", styles["kpi_lbl"]),
                Paragraph("WITH PUBLIC CONTACT", styles["kpi_lbl"]),
                Paragraph("SPONSORED ON PAGE 3+", styles["kpi_lbl"]),
                Paragraph("MAIN CATEGORIES", styles["kpi_lbl"]),
            ],
            [
                Paragraph(str(total_hot), styles["kpi_val"]),
                Paragraph(f"{avg_score} / 100", styles["kpi_val"]),
                Paragraph(str(with_contact), styles["kpi_val"]),
                Paragraph(str(spon_p3), styles["kpi_val"]),
                Paragraph(str(cat_count), styles["kpi_val"]),
            ],
        ],
        colWidths=[164, 164, 164, 164, 164],
    )
    kpi_tbl.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#F3F4F6")),
                ("BOX", (0, 0), (-1, -1), 0.6, colors.HexColor("#D1D5DB")),
                ("INNERGRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#E5E7EB")),
                ("TOPPADDING", (0, 0), (-1, 0), 4),
                ("BOTTOMPADDING", (0, 0), (-1, 0), 1),
                ("TOPPADDING", (0, 1), (-1, 1), 1),
                ("BOTTOMPADDING", (0, 1), (-1, 1), 5),
            ]
        )
    )
    story.append(kpi_tbl)

    if cat_counter:
        cat_summary_txt = "  |  ".join(f"{k}: {v}" for k, v in cat_counter.most_common(12))
        cat_tbl = Table(
            [[Paragraph(f"<b>Category Breakdown:</b> {_pdf_safe(cat_summary_txt)}", styles["cat_bar"])]],
            colWidths=[820],
        )
        cat_tbl.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#EFF6FF")),
                    ("BOX", (0, 0), (-1, -1), 0.4, colors.HexColor("#BFDBFE")),
                    ("LEFTPADDING", (0, 0), (-1, -1), 8),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 8),
                    ("TOPPADDING", (0, 0), (-1, -1), 3.5),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 3.5),
                ]
            )
        )
        story.append(Spacer(1, 2 * mm))
        story.append(cat_tbl)

    story.append(Spacer(1, 3.5 * mm))

    if df_hot.empty:
        story.append(
            Paragraph(
                f"No HOT LEADS (Score >= {hot_threshold}) matched for scope '{_pdf_safe(scope_label)}'. "
                "Check GitHub Actions summary for scraped counts, blocks, or try a lower hot_threshold.",
                styles["empty"],
            )
        )
    else:
        col_widths = [20, 80, 78, 32, 118, 132, 84, 128, 148]  # Exact sum = 820pt
        header_row = [
            Paragraph("#", styles["th"]),
            Paragraph("Exact Seller Name", styles["th"]),
            Paragraph("Category / Sub-Cat", styles["th"]),
            Paragraph("Score", styles["th"]),
            Paragraph("Seller Metrics", styles["th"]),
            Paragraph("Ranking &amp; Listing", styles["th"]),
            Paragraph("Contact &amp; Bio", styles["th"]),
            Paragraph("Pain Signals &amp; Pitch", styles["th"]),
            Paragraph("About Seller &amp; Product Links", styles["th"]),
        ]
        table_data = [header_row]

        for idx, row in df_hot.iterrows():
            cat_html = (
                f"<b>Main:</b> {_pdf_safe(row['Main Category'], 55)}<br/>"
                f"<b>Sub:</b> {_pdf_safe(row['Sub-Category'], 70)}"
            )
            seller_metrics = (
                f"<b>Rate:</b> {_fmt_val(row['Seller Rating'], '*')} | <b>Ten:</b> {_pdf_safe(row['Tenure'])}<br/>"
                f"<b>Sold:</b> {_pdf_safe(row['Product Sold'])} ({_fmt_val(row['Est. Annual Velocity'], '/yr')})<br/>"
                f"<b>QS:</b> {_fmt_val(row['Quality Score %'], '%')} | <b>SS:</b> {_fmt_val(row['Speed Score %'], '%')}<br/>"
                f"<b>PQ:</b> {_fmt_val(row['Product Quality'], '*')} | <b>SQ:</b> {_fmt_val(row['Service Quality'], '*')} | <b>Gap:</b> {_fmt_val(row['SQ-PQ Gap'])}"
            )
            listing_metrics = (
                f"<b>Pg:</b> {_fmt_val(row['Deepest Page'])} (R {_fmt_val(row['Best Rank'])}-{_fmt_val(row['Worst Rank'])}) | <b>Prods:</b> {_fmt_val(row['Products Scraped'])}<br/>"
                f"<b>Spon P3+:</b> {_pdf_safe(row['Sponsored P3+'])} | <b>F-Assur:</b> {_pdf_safe(row['F-Assured'])} | <b>OOS:</b> {_pdf_safe(row['Stock Warning'])}<br/>"
                f"<b>Price:</b> Rs.{_fmt_val(row['Sample Price (INR)'])} | <b>Disc:</b> {_fmt_val(row['Sample Discount %'], '%')}<br/>"
                f"<b>Prod:</b> {_fmt_val(row['Sample Product Rating'], '*')} ({_fmt_val(row['Sample Review Count'])} rev)<br/>"
                f"<b>Imgs:</b> {_fmt_val(row['Min Image Count'])} | <b>HL:</b> {_fmt_val(row['Min Highlights Count'])}<br/>"
                f"<b>Kw:</b> {_pdf_safe(row['Keywords'], 70)}"
            )
            other_sel = str(row.get("Other Sellers Seen") or "").strip()
            if other_sel:
                listing_metrics += f"<br/><b>Other:</b> {_pdf_safe(other_sel, 50)}"

            contact_html = (
                f"<b>Clue:</b> {_pdf_safe(row['Public Contact Clue'] or '-', 60)}<br/>"
                f"<b>Bio:</b> {_pdf_safe(row['Bio Flag'])}<br/>"
                f"<b>First:</b> {_pdf_safe(row['First Seen'])}<br/>"
                f"<b>Upd:</b> {_pdf_safe(row['Last Updated'])}"
            )
            pitch_html = (
                f"<b>Signals:</b> {_pdf_safe(row['Pain Signals'], 190)}<br/>"
                f"<b>Pitch:</b> {_pdf_safe(row['Recommended Pitch'], 160)}"
            )

            all_urls = [u.strip() for u in str(row.get("All Product URLs") or "").split("|") if u.strip().startswith("http")]
            if not all_urls:
                single_u = str(row.get("Sample Product URL") or "").strip()
                if single_u.startswith("http"):
                    all_urls = [single_u]

            links_html_parts = []
            for u_idx, u_raw in enumerate(all_urls[:2], start=1):
                u_href = escape(u_raw, {'"': "&quot;"})
                lbl = "Open Product on Flipkart" if len(all_urls) == 1 else f"Open Product #{u_idx}"
                links_html_parts.append(f'<a href="{u_href}" color="#1D4ED8"><u>{lbl}</u></a>')
            link_block = f"<br/>{'  |  '.join(links_html_parts)}" if links_html_parts else "<br/>No link saved"

            about_html = f"{_pdf_safe(row['About Seller (Raw)'] or '-', 240)}{link_block}"

            table_data.append(
                [
                    Paragraph(str(idx + 1), styles["cell"]),
                    Paragraph(_pdf_safe(row["Exact Seller Name"], preserve_spaces=True), styles["cell_bold"]),
                    Paragraph(cat_html, styles["cell"]),
                    Paragraph(f"{_fmt_val(row['Lead Score'])}<br/>HOT", styles["score"]),
                    Paragraph(seller_metrics, styles["cell"]),
                    Paragraph(listing_metrics, styles["cell"]),
                    Paragraph(contact_html, styles["cell"]),
                    Paragraph(pitch_html, styles["cell"]),
                    Paragraph(about_html, styles["cell"]),
                ]
            )

        tbl = Table(table_data, colWidths=col_widths, repeatRows=1, splitByRow=1)
        style_cmds = [
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#111827")),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("GRID", (0, 0), (-1, -1), 0.32, colors.HexColor("#D1D5DB")),
            ("LEFTPADDING", (0, 0), (-1, -1), 3.0),
            ("RIGHTPADDING", (0, 0), (-1, -1), 3.0),
            ("TOPPADDING", (0, 0), (-1, 0), 4.5),
            ("BOTTOMPADDING", (0, 0), (-1, 0), 4.5),
            ("TOPPADDING", (0, 1), (-1, -1), 3.5),
            ("BOTTOMPADDING", (0, 1), (-1, -1), 3.5),
        ]
        for r in range(1, len(table_data)):
            bg = colors.HexColor("#FFFFFF") if r % 2 == 1 else colors.HexColor("#F9FAFB")
            style_cmds.append(("BACKGROUND", (0, r), (-1, r), bg))
            style_cmds.append(("BACKGROUND", (3, r), (3, r), colors.HexColor("#DCFCE7")))
        tbl.setStyle(TableStyle(style_cmds))
        story.append(tbl)

    on_page = lambda canvas, d: _pdf_footer(canvas, d, report_title)
    doc.build(story, onFirstPage=on_page, onLaterPages=on_page)
