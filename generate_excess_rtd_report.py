"""
Frido Excess RTD Report Generator
SKUs where RTD inventory covers MORE than 15 days of sales (overall).
Shows RTD inventory + regional avg sale, broken down by facility location.

Filter  : overall RTD DOI > 15  (rtdInvt / ceil(avgSale) > 15)
Excludes: Dead stock, No Demand, websiteStatus != Live
"""

import json
import math
import os
import urllib.request
from datetime import datetime, timezone
from pathlib import Path

import pandas as pd
import xlsxwriter
from google.cloud import bigquery

# ── Config ────────────────────────────────────────────────────────────────────

INV_JSON_URL = "https://frido-navigator.vercel.app/inv-data-7d.json"
OUTPUT_DIR   = Path(__file__).parent

LOCATION_ORDER = ["PNQ", "GGN", "BLR", "MUM", "KOL", "HYD", "CHN"]

RTD_DOI_THRESHOLD = 15  # SKUs with RTD DOI > this are included

# ── Fetch JSON ────────────────────────────────────────────────────────────────

def fetch_inv_json():
    print(f"Fetching dashboard JSON: {INV_JSON_URL}")
    cron_secret = os.environ.get("CRON_SECRET", "")
    req = urllib.request.Request(INV_JSON_URL)
    if cron_secret:
        req.add_header("x-cron-secret", cron_secret)
    with urllib.request.urlopen(req, timeout=60) as r:
        data = json.load(r)
    print(f"  asOf           : {data.get('asOf', '?')}")
    print(f"  snapshotUpdated: {data.get('lastSnapshotUpdated', '?')}")
    print(f"  avgSaleWindow  : {data.get('avgSaleWindow', '?')}")
    print(f"  Total SKUs     : {len(data.get('skus', []))}")
    return data

# ── Fetch Weight from BigQuery ────────────────────────────────────────────────

def fetch_weight_map():
    """Returns {Product_Code: weight_gms (float)} from item master."""
    print("Fetching Weight_gms from BigQuery...")
    sa_path = os.environ.get("GOOGLE_APPLICATION_CREDENTIALS", "")
    if not sa_path:
        # Try local sa_key.json relative to this script's parent (frido-dashboard-01)
        default = Path(__file__).parent.parent / "frido-dashboard-01" / "sa_key.json"
        if default.exists():
            os.environ["GOOGLE_APPLICATION_CREDENTIALS"] = str(default)
    client = bigquery.Client(project="frido-429506")
    query = """
        SELECT Product_Code, CAST(Weight_gms AS FLOAT64) AS weight_gms
        FROM `frido-429506.sharepoint_to_gcp.Frido_Item_Master__frido_item_sku_master`
        WHERE Product_Code IS NOT NULL AND Weight_gms IS NOT NULL AND Weight_gms != ''
    """
    weight_map = {}
    for row in client.query(query).result():
        weight_map[row["Product_Code"]] = row["weight_gms"] or 0
    print(f"  Loaded weights for {len(weight_map)} SKUs")
    return weight_map

# ── Helpers ───────────────────────────────────────────────────────────────────

def rtd_doi(rtd_invt, avg_sale):
    """RTD DOI = floor(rtdInvt / ceil(avgSale))"""
    denom = math.ceil(avg_sale or 0)
    if denom == 0:
        return None
    return math.floor((rtd_invt or 0) / denom)

def regular_locations(s):
    """
    Mirrors regularLocations() in InventoryHealthPage.jsx:
    Aggregate only facilityType=Regular per location,
    merge avgSale from s.locations[].
    """
    facilities = s.get("facilities", [])
    if not facilities:
        return s.get("locations", [])

    by_loc = {}
    for f in facilities:
        if f.get("facilityType") != "Regular":
            continue
        loc = f.get("location", "")
        if loc not in LOCATION_ORDER:
            continue
        if loc not in by_loc:
            by_loc[loc] = {"location": loc, "totalInvt": 0, "rtdInvt": 0,
                           "rawInvt": 0, "rawBlockedInvt": 0,
                           "avgSale": 0, "doi": 0, "rtdDoi": 0, "stockStatus": ""}
        acc = by_loc[loc]
        acc["totalInvt"]      += f.get("totalInvt",      0) or 0
        acc["rtdInvt"]        += f.get("rtdInvt",        0) or 0
        acc["rawInvt"]        += f.get("rawInvt",        0) or 0
        acc["rawBlockedInvt"] += f.get("rawBlockedInvt", 0) or 0

    for l in s.get("locations", []):
        loc = l.get("location", "")
        if loc in by_loc:
            acc = by_loc[loc]
            acc["avgSale"] = l.get("avgSale", 0) or 0
            total = acc["totalInvt"]
            avg   = acc["avgSale"]
            denom = math.ceil(avg or 0)
            acc["doi"]    = math.floor(total / denom) if denom > 0 else (None if total > 0 else 0)
            acc["rtdDoi"] = rtd_doi(acc["rtdInvt"], avg)
            if total == 0:
                acc["stockStatus"] = "Out of Stock"
            elif avg == 0:
                acc["stockStatus"] = "No Demand"
            elif acc["doi"] is None:
                acc["stockStatus"] = "No Demand"
            elif acc["doi"] <= 2:
                acc["stockStatus"] = "Critical"
            elif acc["doi"] <= 15:
                acc["stockStatus"] = "Low"
            elif acc["doi"] <= 45:
                acc["stockStatus"] = "Sufficient"
            else:
                acc["stockStatus"] = "Excess"

    return list(by_loc.values())

# ── Build Detail Rows ─────────────────────────────────────────────────────────

def build_detail_rows(data, weight_map=None):
    skus = data.get("skus", [])
    detail_rows = []

    if weight_map is None:
        weight_map = {}

    for s in skus:
        # Skip dead / no demand / spare parts
        if s.get("isDead"):
            continue
        if s.get("websiteStatus") != "Live":
            continue
        category_lower = (s.get("category") or "").lower()
        if "spare" in category_lower or "spare" in (s.get("subCategory") or "").lower():
            continue
        if category_lower in ("ergo furniture", "mobility"):
            continue

        overall_avg_sale = s.get("avgSale", 0) or 0
        overall_rtd      = s.get("rtdInvt", 0) or 0

        # Overall RTD DOI filter
        overall_rtd_doi = rtd_doi(overall_rtd, overall_avg_sale)
        if overall_rtd_doi is None:
            continue
        if overall_rtd_doi <= RTD_DOI_THRESHOLD:
            continue
        if overall_avg_sale == 0:
            continue

        # Sum only Regular FC facilities (excludes Frido Stores, Dark Stores, etc.)
        reg_total = 0
        reg_rtd   = 0
        reg_raw   = 0
        reg_blocked = 0
        for f in s.get("facilities", []):
            if f.get("facilityType") != "Regular":
                continue
            reg_total   += f.get("totalInvt",      0) or 0
            reg_rtd     += f.get("rtdInvt",        0) or 0
            reg_raw     += f.get("rawInvt",        0) or 0
            reg_blocked += f.get("rawBlockedInvt", 0) or 0

        all_fc_total      = round(reg_total)
        all_fc_rtd        = round(reg_rtd)
        all_fc_raw        = round(reg_raw)
        all_fc_blocked    = round(reg_blocked)
        all_fc_avg        = overall_avg_sale
        all_fc_doi        = math.floor(reg_total / math.ceil(overall_avg_sale)) if overall_avg_sale else 0
        all_fc_excess_rtd = max(0, round(reg_rtd - (overall_avg_sale * RTD_DOI_THRESHOLD)))

        sku_code  = s.get("sku", "")
        vol_weight = weight_map.get(sku_code, 0) or 0

        for loc in regular_locations(s):
            location   = loc.get("location", "")
            total_invt = loc.get("totalInvt", 0) or 0
            rtd_invt   = loc.get("rtdInvt",   0) or 0
            avg_sale   = loc.get("avgSale",   0) or 0

            if total_invt == 0 and avg_sale == 0:
                continue

            loc_rtd_doi = rtd_doi(rtd_invt, avg_sale)

            loc_rtd_invt = round(rtd_invt)
            loc_excess_rtd = max(0, round(rtd_invt - (avg_sale * RTD_DOI_THRESHOLD)))
            detail_rows.append({
                "category":          s.get("category",    ""),
                "sub_category":      s.get("subCategory", ""),
                "product_id":        sku_code,
                "location":          location,
                "rtd_invt":          loc_rtd_invt,
                "excess_rtd_inv":    loc_excess_rtd,
                "raw_invt":          round(loc.get("rawInvt",        0) or 0),
                "raw_blocked":       round(loc.get("rawBlockedInvt", 0) or 0),
                "total_invt":        round(total_invt),
                "avg_sale":          avg_sale,
                "doi":               loc.get("doi",    0) or 0,
                "rtd_doi":           loc_rtd_doi if loc_rtd_doi is not None else 0,
                "stock_status":      loc.get("stockStatus", ""),
                # SKU-level totals
                "all_fc_total":      all_fc_total,
                "all_fc_rtd":        all_fc_rtd,
                "all_fc_excess_rtd": all_fc_excess_rtd,
                "all_fc_raw":        all_fc_raw,
                "all_fc_blocked":    all_fc_blocked,
                "all_fc_avg_sale":   all_fc_avg,
                "all_fc_doi":        all_fc_doi,
                "all_fc_rtd_doi":    rtd_doi(reg_rtd, overall_avg_sale) or 0,
                # Weight columns
                "vol_weight":        vol_weight,
                "vol_consumed_rtd":  round(vol_weight * loc_rtd_invt),
            })

    return detail_rows

# ── Excel Writer ──────────────────────────────────────────────────────────────

def safe_int(val):
    try:
        if val is None:
            return 0
        f = float(val)
        return 0 if (f != f) else int(f)
    except (TypeError, ValueError):
        return 0

def write_excel(detail_rows, report_date, output_path):
    date_str = report_date.strftime("%d %b %Y")

    NAV = "#1A3A5C"
    GRY = "#F5F5F5"
    WHT = "#FFFFFF"
    GRN = "#D9EAD3"
    BLU = "#CFE2F3"
    YEL = "#FFF2CC"
    ORA = "#FCE5CD"

    wb = xlsxwriter.Workbook(str(output_path))
    wb.set_properties({"title": f"Frido Excess RTD Report {date_str}"})

    def fmt(bold=False, bg=WHT, fc="#222222", num_fmt=None, align="left",
            border=1, wrap=False, size=10):
        d = {
            "font_name": "Aptos Narrow", "font_size": size, "font_color": fc,
            "bg_color": bg, "bold": bold, "align": align, "valign": "vcenter",
            "border": border, "border_color": "#CCCCCC", "text_wrap": wrap,
        }
        if num_fmt:
            d["num_format"] = num_fmt
        return wb.add_format(d)

    F = {
        "hdr":   fmt(bold=True,  bg=NAV, fc="#FFFFFF", align="center", size=10),
        "hdr_s": fmt(bold=True,  bg="#2E5C8A", fc="#FFFFFF", align="center", size=9),
        "cell":  fmt(),
        "num":   fmt(align="right"),
        "num_b": fmt(bold=True, align="right"),
        "grn":   fmt(bg=GRN, align="right"),
        "blu":   fmt(bg=BLU, align="right"),
        "yel":   fmt(bg=YEL, align="right"),
        "ora":   fmt(bg=ORA, align="right"),
        "tot_t": fmt(bold=True, bg=GRY),
        "tot_n": fmt(bold=True, bg=GRY, align="right"),
        "title": fmt(bold=True, size=13, fc=NAV, border=0),
        "sub":   fmt(size=9, fc="#666666", border=0),
    }

    df = pd.DataFrame(detail_rows)

    # ── Sheet 1: Pivot (SKU × Location) ──────────────────────────────────────
    ws1 = wb.add_worksheet("Summary")
    ws1.set_zoom(85)
    ws1.freeze_panes(3, 3)

    ws1.merge_range("A1:C1", f"Frido — Excess RTD Report   |   {date_str}", F["title"])
    ws1.write("D1", f"RTD DOI > {RTD_DOI_THRESHOLD} days (overall)  |  Regular FCs only  |  Live SKUs", F["sub"])

    # Build pivot: one row per SKU, columns per location
    pivot_skus = df.drop_duplicates("product_id")[
        ["category", "sub_category", "product_id",
         "all_fc_total", "all_fc_rtd", "all_fc_excess_rtd", "all_fc_avg_sale",
         "all_fc_doi", "all_fc_rtd_doi", "vol_weight"]
    ].copy()
    pivot_skus["vol_consumed_rtd"] = pivot_skus["vol_weight"] * pivot_skus["all_fc_rtd"]

    # Merge per-location values wide
    for loc in LOCATION_ORDER:
        loc_df = df[df["location"] == loc][["product_id", "rtd_invt", "excess_rtd_inv", "avg_sale", "rtd_doi"]].copy()
        loc_df = loc_df.rename(columns={
            "rtd_invt":      f"{loc}_rtd",
            "excess_rtd_inv": f"{loc}_excess_rtd",
            "avg_sale":      f"{loc}_avg",
            "rtd_doi":       f"{loc}_rtd_doi",
        })
        pivot_skus = pivot_skus.merge(loc_df, on="product_id", how="left")

    pivot_skus = pivot_skus.sort_values("vol_weight", ascending=False)

    # Header row 2: group labels (4 cols per loc now)
    hdr2_cols = ["Category", "Sub-category", "Product ID"]
    for loc in LOCATION_ORDER:
        hdr2_cols += [loc, "", "", ""]
    hdr2_cols += ["All FCs", "", "", "", "", "", "Weight", ""]

    # Header row 3: field labels
    hdr3_cols = ["Category", "Sub-category", "Product ID"]
    for loc in LOCATION_ORDER:
        hdr3_cols += ["RTD Invt", "Excess RTD Inv", "Avg Sale", "RTD DOI"]
    hdr3_cols += ["Total Invt", "RTD Invt", "Excess RTD Inv", "Avg Sale", "Total DOI", "RTD DOI",
                  "Vol Weight in GMs", "Vol. consumed by RTD in GMs"]

    # Write headers
    ws1.set_row(1, 22)
    ws1.set_row(2, 18)
    col = 0
    for h in hdr2_cols:
        ws1.write(1, col, h, F["hdr"])
        col += 1

    col = 0
    for h in hdr3_cols:
        ws1.write(2, col, h, F["hdr_s"])
        col += 1

    # Column widths
    ws1.set_column(0, 0, 18)   # category
    ws1.set_column(1, 1, 24)   # sub-category
    ws1.set_column(2, 2, 18)   # product id
    for i in range(3, 3 + len(LOCATION_ORDER) * 3 + 5):
        ws1.set_column(i, i, 10)

    # Data rows
    rtd_doi_high_fmt = F["ora"]
    rtd_doi_ok_fmt   = F["num"]

    for r_idx, (_, row) in enumerate(pivot_skus.iterrows()):
        base_row = r_idx + 3
        ws1.write(base_row, 0, row["category"],    F["cell"])
        ws1.write(base_row, 1, row["sub_category"], F["cell"])
        ws1.write(base_row, 2, row["product_id"],  F["cell"])
        col = 3
        for loc in LOCATION_ORDER:
            rtd   = safe_int(row.get(f"{loc}_rtd",        0))
            exc   = safe_int(row.get(f"{loc}_excess_rtd", 0))
            avg   = row.get(f"{loc}_avg",     0) or 0
            rdoi  = row.get(f"{loc}_rtd_doi", 0) or 0
            ws1.write(base_row, col,     rtd,  F["num"])
            ws1.write(base_row, col + 1, exc,  F["ora"] if exc > 0 else F["num"])
            avg_disp = round(float(avg), 1) if avg and avg == avg else 0
            ws1.write(base_row, col + 2, avg_disp if avg_disp else "-", F["num"])
            ws1.write(base_row, col + 3, safe_int(rdoi) if rdoi else "-",
                      rtd_doi_high_fmt if rdoi and rdoi > 30 else rtd_doi_ok_fmt)
            col += 4
        # All FCs
        ws1.write(base_row, col,     safe_int(row["all_fc_total"]),      F["num_b"])
        ws1.write(base_row, col + 1, safe_int(row["all_fc_rtd"]),        F["num_b"])
        ws1.write(base_row, col + 2, safe_int(row["all_fc_excess_rtd"]), F["ora"])
        ws1.write(base_row, col + 3, round(row["all_fc_avg_sale"], 1),   F["num_b"])
        ws1.write(base_row, col + 4, safe_int(row["all_fc_doi"]),        F["num_b"])
        ws1.write(base_row, col + 5, safe_int(row["all_fc_rtd_doi"]),    F["grn"])
        ws1.write(base_row, col + 6, safe_int(row["vol_weight"]),        F["num"])
        ws1.write(base_row, col + 7, safe_int(row["vol_consumed_rtd"]),  F["num"])

    # Totals
    tr = len(pivot_skus) + 3
    ws1.write(tr, 0, "TOTAL", F["tot_t"])
    ws1.write(tr, 1, f"{len(pivot_skus)} SKUs", F["tot_t"])
    ws1.write(tr, 2, "", F["tot_t"])
    col = 3
    for loc in LOCATION_ORDER:
        ws1.write(tr, col,     safe_int(pivot_skus.get(f"{loc}_rtd",        pd.Series([0])).sum()), F["tot_n"])
        ws1.write(tr, col + 1, safe_int(pivot_skus.get(f"{loc}_excess_rtd", pd.Series([0])).sum()), F["tot_n"])
        ws1.write(tr, col + 2, "",                                                                   F["tot_t"])
        ws1.write(tr, col + 3, "",                                                                   F["tot_t"])
        col += 4
    ws1.write(tr, col,     safe_int(pivot_skus["all_fc_total"].sum()),        F["tot_n"])
    ws1.write(tr, col + 1, safe_int(pivot_skus["all_fc_rtd"].sum()),          F["tot_n"])
    ws1.write(tr, col + 2, safe_int(pivot_skus["all_fc_excess_rtd"].sum()),   F["tot_n"])
    ws1.write(tr, col + 3, "",                                                F["tot_t"])
    ws1.write(tr, col + 4, "",                                                F["tot_t"])
    ws1.write(tr, col + 5, "",                                                F["tot_t"])
    ws1.write(tr, col + 6, "",                                                F["tot_t"])
    ws1.write(tr, col + 7, safe_int(pivot_skus["vol_consumed_rtd"].sum()),    F["tot_n"])

    # ── Location sheets ────────────────────────────────────────────────────────
    for loc in LOCATION_ORDER:
        loc_df = df[df["location"] == loc].copy()
        if loc_df.empty:
            continue

        ws_loc = wb.add_worksheet(loc)
        ws_loc.set_zoom(90)
        ws_loc.freeze_panes(2, 3)

        LOC_COLS = [
            ("Product ID",                  "product_id",       16, "txt"),
            ("Category",                    "category",         14, "txt"),
            ("Sub-category",                "sub_category",     24, "txt"),
            ("RTD Invt",                    "rtd_invt",         10, "num"),
            ("Excess RTD Inv",              "excess_rtd_inv",   14, "num"),
            ("RAW Invt",                    "raw_invt",         10, "num"),
            ("RAW Blocked",                 "raw_blocked",      10, "num"),
            ("Avg Sale (B2C)",              "avg_sale",         12, "num"),
            ("Total DOI",                   "doi",              10, "num"),
            ("RTD DOI",                     "rtd_doi",          10, "num"),
            ("Stock Status",                "stock_status",     14, "txt"),
            ("All-FC RTD",                  "all_fc_rtd",       12, "num"),
            ("All-FC Excess RTD Inv",       "all_fc_excess_rtd", 18, "num"),
            ("All-FC Avg Sale",             "all_fc_avg_sale",  14, "num"),
            ("All-FC RTD DOI",              "all_fc_rtd_doi",   12, "num"),
            ("Vol Weight in GMs",           "vol_weight",       18, "num"),
            ("Vol. consumed by RTD in GMs", "vol_consumed_rtd", 24, "num"),
        ]

        ws_loc.merge_range(0, 0, 0, 2,
            f"{loc} — Excess RTD  |  {date_str}  |  RTD DOI > {RTD_DOI_THRESHOLD}d", F["title"])
        ws_loc.set_row(1, 22)
        for c, (label, _, width, _) in enumerate(LOC_COLS):
            ws_loc.write(1, c, label, F["hdr"])
            ws_loc.set_column(c, c, width)

        loc_sorted = loc_df.sort_values("vol_weight", ascending=False)
        for r_idx, (_, row) in enumerate(loc_sorted.iterrows()):
            base_row = r_idx + 2
            for c, (_, field, _, ftype) in enumerate(LOC_COLS):
                val = row.get(field, "")
                if ftype == "num":
                    ws_loc.write(base_row, c, safe_int(val), F["num"])
                else:
                    ws_loc.write(base_row, c, str(val) if val is not None else "", F["cell"])

        tr_loc = len(loc_sorted) + 2
        ws_loc.write(tr_loc, 0, "TOTAL", F["tot_t"])
        for c, (_, field, _, ftype) in enumerate(LOC_COLS[1:], start=1):
            if ftype == "num":
                try:
                    ws_loc.write(tr_loc, c, round(loc_sorted[field].sum()), F["tot_n"])
                except Exception:
                    ws_loc.write(tr_loc, c, "", F["tot_t"])
            else:
                ws_loc.write(tr_loc, c, "", F["tot_t"])

    wb.close()
    print(f"  Excel written: {output_path}")


# ── Main ──────────────────────────────────────────────────────────────────────

def main():
    today = datetime.now(timezone.utc).date()

    print(f"\n{'='*60}")
    print(f"  Frido Excess RTD Report -- {today.strftime('%d %b %Y')}")
    print(f"  Filter: RTD DOI > {RTD_DOI_THRESHOLD} days (overall)")
    print(f"{'='*60}\n")

    data = fetch_inv_json()
    weight_map = fetch_weight_map()

    print(f"\nBuilding rows (RTD DOI > {RTD_DOI_THRESHOLD})...")
    detail_rows = build_detail_rows(data, weight_map)
    unique_skus = len({r["product_id"] for r in detail_rows})
    print(f"  {unique_skus} SKUs  ({len(detail_rows)} location-rows)")

    if not detail_rows:
        print("  No matching SKUs.")
        return None, {}

    output_filename = f"excess_rtd_DOI_{today.strftime('%d_%b_%Y')}.xlsx"
    output_path     = OUTPUT_DIR / output_filename

    print(f"\nWriting Excel: {output_filename}")
    write_excel(detail_rows, today, output_path)

    stats = {
        "sku_count":   unique_skus,
        "row_count":   len(detail_rows),
        "report_date": today.strftime("%d %b %Y"),
        "as_of":       data.get("asOf", ""),
        "detail_rows": detail_rows,
    }

    print(f"\n{'='*60}")
    print(f"  DONE -- {unique_skus} SKUs  |  {len(detail_rows)} location rows")
    print(f"  Saved: {output_path}")
    print(f"{'='*60}\n")

    return output_path, stats


if __name__ == "__main__":
    main()
