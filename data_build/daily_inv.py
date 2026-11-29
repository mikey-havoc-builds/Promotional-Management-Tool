"""Roll a Daily_Inv_<year>.xlsb extract (product variant x warehouse x day of on-hand qty) up to monthly SOH / out-of-stock figures.

    python data_build/daily_inv.py Daily_Inv_2025.xlsb out.csv.gz [--keep keep_pairs.csv.gz]

Per product x warehouse x month (variants of a product are added together):
    start_qty / end_qty   on hand on the first / last day of the month
    avg_qty               average daily on hand
    oos_events            number of out-of-stock runs that BEGIN in the month (a run = consecutive days at or below zero)
    oos_days              days at or below zero
Only warehouses in warehouse_codes.csv are kept; all-zero product x warehouse rows are kept only if listed in --keep
(the ranged pairs from the BIS snapshot), so never-ranged items do not show as permanently out of stock.
"""
import argparse, csv, gzip, pathlib, sys
from datetime import date
import numpy as np

HERE = pathlib.Path(__file__).resolve().parent


def load_codes():
    with open(HERE / "warehouse_codes.csv") as f:
        return {r["code"] for r in csv.DictReader(f)}


def process(src, dst, keep=None, log=sys.stderr):
    from pyxlsb import open_workbook
    codes = load_codes()
    acc, n = {}, 0
    with open_workbook(str(src)) as wb, wb.get_sheet(1) as sh:
        days = None
        for row in sh.rows(sparse=False):
            vals = [c.v for c in row]
            if days is None:
                days = [date(int(str(v)[:4]), int(str(v)[4:6]), int(str(v)[6:8])) for v in vals[2:] if v not in (None, "")]
                continue
            n += 1
            if n % 100000 == 0:
                print("rows", n, "keys", len(acc), file=log, flush=True)
            if not vals[0] or vals[1] not in codes:
                continue
            prod = str(vals[0]).split(" ")[0].strip()
            a = np.array([0 if v is None or v == "" else v for v in vals[2:2 + len(days)]], dtype=np.float32)
            bad = np.abs(a) > 1e7                      # corrupt cells in the extract (e.g. 1e13): repeat the previous day instead
            if bad.any():
                idx = np.where(~bad, np.arange(len(a)), 0)
                np.maximum.accumulate(idx, out=idx)
                a = np.where(bad.all(), 0, a[idx]).astype(np.float32)
            k = (prod, vals[1])
            if k in acc:
                acc[k] += a
            else:
                acc[k] = a
    months = {}
    for i, d in enumerate(days):
        months.setdefault(date(d.year, d.month, 1), []).append(i)
    with gzip.open(dst, "wt", newline="") as f:
        w = csv.writer(f)
        w.writerow(["product_code", "location_code", "month", "start_qty", "end_qty", "avg_qty", "oos_events", "oos_days"])
        out = 0
        for (prod, wh), a in acc.items():
            if not a.any() and not (keep and (prod, wh) in keep):
                continue
            z = a <= 0
            starts = z & ~np.r_[False, z[:-1]]
            for m, idx in months.items():
                s, e = idx[0], idx[-1] + 1
                w.writerow([prod, wh, m.isoformat(), round(float(a[s]), 2), round(float(a[e - 1]), 2),
                            round(float(a[s:e].mean()), 2), int(starts[s:e].sum()), int(z[s:e].sum())])
                out += 1
    print("rows read", n, "product x warehouse kept", len(acc), "output rows", out, file=log)


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("src"); ap.add_argument("dst"); ap.add_argument("--keep")
    a = ap.parse_args()
    keep = None
    if a.keep:
        with gzip.open(a.keep, "rt") as f:
            keep = {(r["product_code"], r["location_code"]) for r in csv.DictReader(f)}
    process(a.src, a.dst, keep)
