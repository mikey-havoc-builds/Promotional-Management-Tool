"""Build the compressed seed data (data/seed/*.csv.gz) from the source extracts.

Source files (all in one folder, e.g. PromoMgmt/Data_Tables):
    BIS.xlsb                      current stock / range / replen snapshot, one row per product variant x warehouse
    SNO_Sales_Qty / _Rev / _GM / _Txns / _Cust .xlsb   monthly sales by product variant x warehouse code
    Daily_Inv_2025 / 2026 .xlsb   daily on hand - roll these up first with data_build/daily_inv.py (see README)
    Promo_Hist.xlsx               the promotions "Database" sheet

Usage:  python data_build/build_seed.py --src <Data_Tables folder> [--out data/seed] [--cache /tmp/xlsb_cache]
The big .xlsb files are streamed to gzip CSV first (cached in --cache so re-runs are fast).
"""
import argparse, csv, gzip, pathlib, re, sys
import pandas as pd

HERE = pathlib.Path(__file__).resolve().parent


def warehouse_codes():
    """store code -> name (from the Promo Sheets Hotspots tab) and BIS warehouse name -> store code.
    265-xxxx = retail branch ('Retail <name>' in BIS); 155-4007 / 155-4008 = the South / North Island CDCs."""
    df = pd.read_csv(HERE / "warehouse_codes.csv", dtype=str)
    n2c = {(n if c.startswith("155") else "Retail " + n): c for c, n in zip(df.code, df.name)}
    return df, n2c
RANGE_RANK = {"Core Range": 4, "Local Range": 3, "Planned Range": 2, "Not Ranged": 1}


def xlsb_to_csv(src, dst):
    from pyxlsb import open_workbook
    with open_workbook(str(src)) as wb, wb.get_sheet(1) as sh, gzip.open(dst, "wt", newline="") as f:
        w = csv.writer(f)
        for row in sh.rows(sparse=False):
            w.writerow([c.v for c in row])


def cached_csv(src, cache):
    dst = pathlib.Path(cache) / (pathlib.Path(src).stem + ".csv.gz")
    if not dst.exists():
        print("converting", src, flush=True)
        xlsb_to_csv(src, dst)
    return dst


def clean_code(s):
    s = s.astype("string").str.strip()
    return s.str.replace(r"\.0$", "", regex=True)


def is_cdc(name, ltype):
    if name.startswith("National 3PL DC"):
        return True
    if ltype != "CDC / Mill / Other":
        return False
    n = name or ""
    if re.search(r"Mill|Bulk|Blending|Offsite|Port\b|Online|Store|Trading|Procurement|Central Stock|Pallet|Fuel|Support|Courier|Inghams|Pure Oil|Izone DC|Haydn", n):
        return False
    return bool(re.search(r"\bDC\b|CDC|Hub|3PL", n))


def build_bis(src_csv, out):
    b = pd.read_csv(src_csv, dtype=str, low_memory=False)
    b = b.iloc[:, 1:]                                       # first column is a blank spacer
    b = b[b["Product Number"].notna() & b["Warehouse"].notna()]
    b["Product Number"] = clean_code(b["Product Number"])
    for c in ["AVAILABLE_ON_HAND_QUANTITY_EA", "AVAILABLE_ON_HAND_VALUE", "National Price", "WAC", "PLANNING_FLOOR",
              "Min Order Qty", "Preferred Vendor Replacement Cost"]:
        b[c] = pd.to_numeric(b[c], errors="coerce")
    # ---- locations: retail branches and the distribution centres; "DO NOT USE" and non-stocking sites dropped
    wh = b.drop_duplicates("Warehouse")[["Warehouse", "Location Type", "Region Name"]].copy()
    wh = wh[~wh["Warehouse"].str.match(r"^zz?[ _]?DO NOT USE|^zDO", na=False)]
    wh["warehouse_type"] = None
    wh.loc[wh["Location Type"] == "Retail", "warehouse_type"] = "Retail"
    wh.loc[[is_cdc(n, t) for n, t in zip(wh["Warehouse"], wh["Location Type"])], "warehouse_type"] = "CDC"
    wh = wh[wh["warehouse_type"].notna()]
    _, n2c = warehouse_codes()
    wh["code"] = wh["Warehouse"].map(lambda n: n2c.get(n, n))          # branches without a store code keep their name as the code
    wh["name"] = wh["Warehouse"].str.replace(r"^Retail ", "", regex=True)
    wh["region"] = wh["Region Name"]
    # a CDC with no region of its own takes the region of the branches it supplies
    locs = wh[["code", "name", "region", "warehouse_type"]].sort_values("code")
    locs.to_csv(out / "locations.csv.gz", index=False)
    keep_wh = set(wh["Warehouse"])
    code_of = dict(zip(wh["Warehouse"], wh["code"]))
    b = b[b["Warehouse"].isin(keep_wh)].copy()
    b["location_code"] = b["Warehouse"].map(code_of)

    # ---- product master (one row per product number)
    def first(s):
        s = s.dropna()
        return s.iloc[0] if len(s) else None
    g = b.groupby("Product Number")
    pm = pd.DataFrame({
        "product_code": g.size().index,
        "description": g["Product Name"].agg(first).values,
        "l1": g["L1 Category Name"].agg(first).values, "l2": g["L2 Category Name"].agg(first).values,
        "l3": g["L3 Category Name"].agg(first).values,
        "vendor": g["Preferred Vendor"].agg(first).values,
        "national_price": g["National Price"].median().values,
        "cost_price": g["Preferred Vendor Replacement Cost"].median().fillna(g["WAC"].median()).values,
        "moq": g["Min Order Qty"].max().values,
        "variant_count": g["Product Variant Number"].nunique().values})
    pm["moq"] = pm["moq"].round().astype("Int64")
    pm.to_csv(out / "products_bis.csv.gz", index=False)

    # ---- replen settings + stock, one row per product x location (variants combined)
    b["rank"] = b["CORE_RANGE_TYPE"].map(RANGE_RANK).fillna(0)
    b["tier"] = b["DEMAND_TIER"]
    b["method"] = b["tier"].map(lambda t: None if pd.isna(t) else ("Kanban" if str(t).startswith("K") else "Forecast"))
    b["stopped"] = b["BRANCH_STOPPED_FOR_PURCHASE"]
    ranged_mask = b["rank"] > 1
    b = b[ranged_mask | (b["AVAILABLE_ON_HAND_QUANTITY_EA"].fillna(0) != 0)].copy()      # drop never-ranged, no-stock rows
    b = b.sort_values("rank", ascending=False)
    g = b.groupby(["Product Number", "location_code"], sort=False)
    rs = pd.DataFrame({
        "range_type": g["CORE_RANGE_TYPE"].first(),
        "replen_method": g["method"].first(),
        "stopped_for_purchase": g["stopped"].agg(lambda s: "Yes" if (s == "Yes").all() else "No"),
        "open_for_replen": g["OPEN_FOR_REPLENISHMENT"].first(),
        "planning_floor": g["PLANNING_FLOOR"].sum(min_count=1),
        "main_warehouse": g["MAIN_WAREHOUSE"].first(),
        "supply_tier": g["tier"].first(),
        "on_hand_qty": g["AVAILABLE_ON_HAND_QUANTITY_EA"].sum(min_count=1),
        "on_hand_value": g["AVAILABLE_ON_HAND_VALUE"].sum(min_count=1)}).reset_index()
    rs = rs.rename(columns={"Product Number": "product_code", "location_code": "location_code"})
    rs.loc[rs["range_type"] == "Not Ranged", ["range_type"]] = None
    rs.drop(columns=["on_hand_qty", "on_hand_value"]).to_csv(out / "replen_settings.csv.gz", index=False)
    st = rs[rs["on_hand_qty"].notna() & (rs["on_hand_qty"] != 0)][["product_code", "location_code", "on_hand_qty", "on_hand_value"]]
    st.to_csv(out / "location_stock.csv.gz", index=False)
    print("BIS: locations", len(locs), "products", len(pm), "replen rows", len(rs), "stock rows", len(st))
    return pm


def read_flat(path, val, codes, log=print):
    """SNO_Sales_*.xlsb: PRODUCT_SK (variant), WAREHOUSE_SK (store code), then one column per month ('2025-01-01').
    Returns product x warehouse x month with variants added together."""
    from pyxlsb import open_workbook
    rows, hdr = [], None
    with open_workbook(str(path)) as wb, wb.get_sheet(1) as sh:
        for row in sh.rows(sparse=False):
            v = [c.v for c in row]
            if hdr is None:
                hdr = [str(x).strip("'") for x in v]
                continue
            if v[0] and v[1] in codes:
                rows.append(v)
    df = pd.DataFrame(rows, columns=hdr)
    df["product_code"] = df[hdr[0]].astype(str).str.split(" ").str[0]
    df = df.rename(columns={hdr[1]: "location_code"}).drop(columns=[hdr[0]])
    m = df.melt(id_vars=["product_code", "location_code"], var_name="month", value_name=val)
    m[val] = pd.to_numeric(m[val], errors="coerce")
    m = m[m[val].notna() & (m[val] != 0)]
    return m.groupby(["product_code", "location_code", "month"], as_index=False)[val].sum()


def build_sales(src_dir, out):
    cdf, _ = warehouse_codes()
    codes = set(cdf.code)
    src = pathlib.Path(src_dir)
    s = None
    for val, f in (("qty", "SNO_Sales_Qty"), ("revenue", "SNO_Sales_Rev"), ("gm", "SNO_Sales_GM"),
                   ("transactions", "SNO_Sales_Txns"), ("customers", "SNO_Sales_Cust")):
        d = read_flat(src / f"{f}.xlsb", val, codes)
        print(f, "rows", len(d), "months", d.month.min(), "->", d.month.max(), flush=True)
        s = d if s is None else s.merge(d, on=["product_code", "location_code", "month"], how="outer")
    s = s[(s[["qty", "revenue", "gm"]].fillna(0) != 0).any(axis=1)]
    for c in ("transactions", "customers"):
        s[c] = s[c].round().astype("Int64")
    for c in ("qty", "revenue", "gm"):
        s[c] = s[c].round(2)
    s.to_csv(out / "sales_monthly.csv.gz", index=False)
    # products that sell but are not in BIS still need a master row (the loader inserts stubs)
    pd.DataFrame({"product_code": sorted(s.product_code.unique())}).to_csv(out / "products_sales.csv.gz", index=False)
    print("sales rows", len(s))


def build_hist(src, out):
    raw = pd.read_excel(src, sheet_name="Database", header=None)
    hr = next(i for i in range(min(15, len(raw))) if (raw.iloc[i] == "Promo Month").any())
    h = raw.iloc[hr + 1:].copy()
    h.columns = [str(c).strip() for c in raw.iloc[hr]]
    h = h.dropna(subset=["Promo Month", "Product Code"])
    cols = {"Promo Month": "promo_month", "Product Code": "product_code", "Product Name": "product_name", "L1": "l1", "L2": "l2",
            "L3": "l3", "Vendor": "vendor", "Classification": "classification", "Product Owner": "product_owner",
            "National Price excl GST": "national_price", "Vendor replacement cost": "vendor_cost", "MOQ": "moq",
            "Ranged Locations": "ranged_locations", "In CDC": "in_cdc", "Promotional Type": "promo_type",
            "Promotional Intent": "promo_intent", "Hotspot": "hotspot", "Promotional Cost": "promo_cost_override",
            "Uplift %": "uplift_pct", "Uplift Qty": "promo_qty_input", "BDF Applied": "bdf_applied",
            "Presentation Qty SM": "pres_qty_small", "Presentation Qty MD": "pres_qty_medium", "Presentation Qty LG": "pres_qty_large",
            "Market in 1": "market_in_1", "Market in 2": "market_in_2", "Market in 3": "market_in_3",
            "Discount %": "discount_pct", "Discount $": "discount_amt", "Promotional Price": "promo_price",
            "x4y Qty 1": "x4y_qty_1", "x4y Qty 2": "x4y_qty_2", "x4y Qty 3": "x4y_qty_3",
            "x4y $ 1": "x4y_amt_1", "x4y $ 2": "x4y_amt_2", "x4y $ 3": "x4y_amt_3",
            "x&y Qty 1": "xy_qty_1", "x&y Qty 2": "xy_qty_2", "x&y Qty 3": "xy_qty_3",
            "x&y % off 1": "xy_pct_1", "x&y % off 2": "xy_pct_2", "x&y % off 3": "xy_pct_3",
            "LY Sls Qty": "ly_qty", "LY Sls Rev": "ly_rev", "LY Sls GM": "ly_gm",
            "Promo Sls qty": "promo_qty", "Promo Sls Rev": "promo_rev", "Promo Sls GM": "promo_gm",
            "LY SOH Qty Retail": "ly_soh_qty_retail", "Promo SOH Qty Retail": "promo_soh_qty_retail",
            "Promo SOH $ Retail": "promo_soh_val_retail", "Promo SOH Qty CDC": "promo_soh_qty_cdc", "Promo SOH $ CDC": "promo_soh_val_cdc"}
    h = h[list(cols)].rename(columns=cols)
    h["promo_month"] = pd.to_datetime(h["promo_month"]).dt.to_period("M").dt.to_timestamp().dt.date
    h["product_code"] = clean_code(h["product_code"])
    for c in ("moq", "ranged_locations", "pres_qty_small", "pres_qty_medium", "pres_qty_large"):
        h[c] = pd.to_numeric(h[c], errors="coerce").round().astype("Int64")
    h["source"] = "history"
    h = h.sort_values(["promo_month", "product_code"])
    h.to_csv(out / "promotions_history.csv.gz", index=False)
    h[["product_code", "product_name", "l1", "l2", "l3", "vendor", "classification", "product_owner", "national_price", "vendor_cost", "promo_month"]] \
        .sort_values("promo_month").drop_duplicates("product_code", keep="last") \
        .to_csv(out / "products_history.csv.gz", index=False)
    print("promotion history rows", len(h), "products", h.product_code.nunique())


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--src", required=True)
    ap.add_argument("--out", default=str(pathlib.Path(__file__).resolve().parents[1] / "data" / "seed"))
    ap.add_argument("--cache", default="/tmp/xlsb_cache")
    ap.add_argument("--inv", nargs="*", default=[], help="monthly SOH/OOS files made by data_build/daily_inv.py (one per year)")
    a = ap.parse_args()
    out = pathlib.Path(a.out); out.mkdir(parents=True, exist_ok=True)
    pathlib.Path(a.cache).mkdir(parents=True, exist_ok=True)
    src = pathlib.Path(a.src)
    pm = build_bis(cached_csv(src / "BIS.xlsb", a.cache), out)
    build_sales(src, out)
    build_hist(src / "Promo_Hist.xlsx", out)
    if a.inv:
        inv = pd.concat([pd.read_csv(f, dtype={"product_code": str}) for f in a.inv])
        inv = inv.drop_duplicates(["product_code", "location_code", "month"], keep="last")
        inv.to_csv(out / "inventory_monthly.csv.gz", index=False)
        print("inventory rows", len(inv))
