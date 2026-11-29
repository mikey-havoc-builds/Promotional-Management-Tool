# Promo Management Tool

A promotional planning tool in two forms that share the same logic:

| | |
|---|---|
| `excel/MM_Promo_Tool.xlsx` + `excel/PromoMacros.bas` | The original Excel tool (Input form, SOH Form Calculator, Dashboard2) and the VBA module for its Add / Update / Load buttons (import into an `.xlsm`). |
| `app/`, `db/` | The online version: PostgreSQL database, FastAPI backend, and an HTML input form and dashboard that read from and write to the database. |

## Run it

```bash
docker compose up --build                       # Postgres + web app on http://localhost:8000
docker compose run --rm web python -m app.seed                 # real data (see "Real data" below)
# or the small sample workbook:  docker compose run --rm web python -m app.importer excel/MM_Promo_Tool.xlsx --reset
```

Without Docker (needs PostgreSQL 14+):

```bash
createdb promo && psql promo -f db/schema.sql
pip install -r requirements.txt
export DATABASE_URL=postgresql://postgres:promo@localhost:5432/promo
python -m app.seed                 # real data (or: python -m app.importer excel/MM_Promo_Tool.xlsx --reset for the sample)
uvicorn app.main:app --reload
```

* Input form: `http://localhost:8000/`   * Dashboard: `http://localhost:8000/dashboard`   * API docs: `/docs`

Tests: `pip install -r requirements-dev.txt && pytest` (uses a throw-away `promo_test` database; set
`TEST_DATABASE_BASE` to a connection template such as `postgresql://postgres:promo@localhost:5432/{db}`).

## Database (`db/schema.sql`)

`product_master`, `locations` (+ `branch_size` view), `hotspots`, `replen_settings`, `location_stock`,
`sales_monthly`, `inventory_monthly` (start / end / average SOH, OOS events and days), `forecast_monthly` (retained / current), `lists`, `alert_definitions`
and `promotions` (one row per product per promo month - the Excel `Database` sheet).
Monthly tables store the month the figures describe (the workbook's `Oct 25 Sales Qty` column becomes `2025-10-01`).
`python -m app.importer` loads all of this from the workbook, so the sheets can still be used to seed or refresh data.

## Real data (`data_build/`, `app/seed.py`)

The demo database is loaded from the extracts in `PromoMgmt/Data_Tables`:

| Source file | Goes into |
|---|---|
| `BIS.xlsb` (stock / range / replen snapshot, variant x warehouse) | `product_master` (one row per product number, with variant count), `locations`, `replen_settings`, `location_stock` |
| `SNO_Sales_Qty / Rev / GM / Txns / Cust .xlsb` (monthly, product variant x warehouse code) | `sales_monthly` (qty, revenue, GM, transactions, customers) |
| `Daily_Inv_2025 / 2026 .xlsb` (daily on hand, variant x warehouse code) | `inventory_monthly`: start / end / average SOH, # OOS events, # OOS days |
| `Promo_Hist.xlsx` (Database sheet) | `promotions` with `source='history'` (duplicates and blank type/intent kept as-is) |

```bash
pip install -r requirements-data.txt
# 1. roll each daily inventory file up to monthly (slow: ~20 min per file, ~1GB RAM)
python data_build/daily_inv.py "<Data_Tables>/Daily_Inv_2025.xlsb" inv2025.csv.gz --keep keep.csv.gz
python data_build/daily_inv.py "<Data_Tables>/Daily_Inv_2026.xlsb" inv2026.csv.gz --keep keep.csv.gz
# 2. build the seed files (BIS, sales, Promo_Hist + the two inventory roll-ups) -> data/seed/*.csv.gz
python data_build/build_seed.py --src "<Data_Tables>" --inv inv2025.csv.gz inv2026.csv.gz
# 3. load them (dropdown lists / HotSpots panel come from the workbook; every data table is replaced)
python -m app.seed
```

(`--keep` is optional: a CSV of product_code, location_code pairs that are ranged, so ranged items with no stock all year still show as out of stock.)

How the extracts are mapped:
* **Warehouse codes:** `data_build/warehouse_codes.csv` maps store codes (`265-1011`) to branch names (taken from the Promo Sheets Hotspots tab); `155-4008` / `155-4007` are the North / South Island CDCs. Branches without a store code (agencies, event sales) keep their BIS name as their code. Sales and inventory rows for any other warehouse code are dropped.
* **Locations:** retail branches plus distribution centres; "DO NOT USE", real-estate, port, mill and bulk-store sites are dropped.
* **Variants:** sales and inventory are added up to product number. Customers and transactions are summed across variants (a customer buying two variants counts twice).
* **SOH / OOS:** per product x warehouse x month. Start / End = on hand on the first / last day, Average = mean daily on hand, OOS days = days at or below zero, OOS events = runs of consecutive such days that begin in the month. All-zero rows are kept only for ranged pairs.
* `replen_settings` is combined to product x location (best range across variants; floors and stock summed). `replen_method` is derived from the demand tier: `K*` = Kanban, everything else = Forecast.
* **Not in the extracts, so empty:** forecasts (`forecast_monthly` - the "forecast less than promo qty" alert fires until loaded) and branch hotspot spaces (`hotspots` - branch size falls back to Small and the form uses all ranged branches).
* `data/seed/` is git-ignored: it holds real cost, stock and sales figures. Rebuild it from the source files rather than committing it to a public repository.

The dashboard shows, for retail branches, last year vs actual: Start / End / Average SOH, # OOS events and # OOS days (KPI tiles and detail columns).

## Business rules (same as the Excel tool)

* **LY** = sales / inventory for the promo month minus 12 months. **Promo qty** = Promo Qty, or `ROUND(LY qty x (1 + uplift))`.
  Promo revenue = qty x promo price; GM = revenue - qty x cost (or the promo cost override).
* **Branch size**: Large if total hotspot spaces > 50, Small if < 33, else Medium (a size set on `locations.branch_size` overrides this).
* **Promo SOH per product-location** (retail branches that have the chosen hotspot type; if the hotspot type has no spaces
  defined, e.g. Bargain Bin, every ranged retail location for the product):
  not ranged or stopped for purchase -> 0; Kanban: min pres > floor -> (forecast >= min pres ? min pres + 1 : min pres), else keep floor;
  Forecast: min pres >= forecast -> min pres + 1, else min pres + forecast / 4. "Forecast" is the current system forecast x (1 + uplift).
* **Selection counts** (from `replen_settings`): *# Ranged locations* = locations with Core Range or Local Range; *In CDC* = Yes if the product has a
  Planned range at warehouse 155-4007 or 155-4008, else No; *# Variants* = unique product codes for the selected product.
* **SOH change / added inventory** = new SOH minus the location's current on-hand (`location_stock`), never below 0
  (e.g. new 5 vs on-hand 2 -> +3; new 5 vs on-hand 8 -> 0). The Excel "Change" column for Ave SOH shows the total.
* **Pre-promotion alerts** (one line each, wording from `alert_definitions`): Negative GM; Lower GM than last year (hidden while
  Negative GM shows); Not enough CDC inventory; Sales less than increased inventory; Forecast less than Promo Qty.
* **Saving**: type, intent and hotspot required; exactly one of Uplift % / Promo Qty; presentation qty unless Bargain Bin / Shelf only;
  discount / multi-buy rules by type; the current and past months are locked (New Zealand time); alerts ask for confirmation.
* **HotSpots panel** (right of the form, as on Input2): every hotspot position with its number of Spots. The form's Hotspot dropdown lists these positions
  (e.g. `Aisle End - Hotspot 3`), so each promotion is assigned to a spot. *Used* = number of products assigned to that spot in the selected month, and turns red
  when Used is greater than Spots. SOH branches and "# SKUs already in Hotspot" still work at hotspot-type level (the text before ` - `).
* **Dashboard**: filters L1 / Vendor / Owner / Hotspot, detail level L1 -> Product - Warehouse, 1- or 2-month window
  (month 2 promo = LY of month 2), warehouse promo allocated by last-year share.

## Notes

* No login yet - put the app behind your network / SSO or add authentication before exposing it.
* Promo SOH $ is quantity x vendor cost; CDC promo SOH is not forecast (blank in the Excel tool too).
