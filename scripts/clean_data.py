"""Step 1 - Clean raw data (this also reproduces the 'Task 02' baseline numbers).
Usage: python scripts/clean_data.py [raw_csv] [out_dir]
Rules (documented in README):
  R1 exact duplicate rows removed (keep first)
  R2 category trimmed + Title-cased
  R3 rows with unparseable date excluded
  R4 rows with missing / non-positive unit_price excluded
Outputs: retail-sales-clean.csv, excluded-rows.csv, cleaning-summary.json
"""
import sys, json, pandas as pd
raw = sys.argv[1] if len(sys.argv) > 1 else "data/raw/retail-sales-raw.csv"
out = sys.argv[2] if len(sys.argv) > 2 else "data/processed"
d = pd.read_csv(raw, dtype=str, keep_default_na=False)
n_raw = len(d)
if n_raw == 0:
    print("WARNING: input has no records - nothing to clean. No output written.")
    sys.exit(0)
d = d.apply(lambda s: s.str.strip())
dups = d.duplicated(keep="first"); n_dup = int(dups.sum()); d = d[~dups].copy()
d["category"] = d["category"].str.title()
d["date_parsed"] = pd.to_datetime(d["date"], format="%Y-%m-%d", errors="coerce")
d["unit_price_n"] = pd.to_numeric(d["unit_price"], errors="coerce")
bad_date = d["date_parsed"].isna()
bad_price = d["unit_price_n"].isna() | (d["unit_price_n"] <= 0)
d["exclusion_reason"] = ""
d.loc[bad_date, "exclusion_reason"] = "R3 invalid date"
d.loc[bad_price, "exclusion_reason"] += (d.loc[bad_price, "exclusion_reason"].ne("").map({True: "; ", False: ""})
                                         + "R4 missing/invalid unit_price")
cols = ["order_id","date","region","category","quantity","unit_price","unit_cost","returned"]
d[d.exclusion_reason != ""][cols + ["exclusion_reason"]].to_csv(f"{out}/excluded-rows.csv", index=False)
c = d[d.exclusion_reason == ""].copy()
for k in ["quantity","unit_price","unit_cost","returned"]:
    c[k] = pd.to_numeric(c[k])
c["date"] = c["date_parsed"].dt.strftime("%Y-%m-%d")
c["month"] = c["date_parsed"].dt.strftime("%Y-%m")
c["revenue"] = (c.quantity * c.unit_price).round(2)
c["cogs"] = (c.quantity * c.unit_cost).round(2)
c = c.sort_values(["date","order_id"])
c[cols + ["month","revenue","cogs"]].to_csv(f"{out}/retail-sales-clean.csv", index=False)
s = dict(raw_rows=n_raw, duplicates_removed=n_dup, excluded_invalid_date=int(bad_date.sum()),
         excluded_missing_price=int((d.unit_price_n.isna()).sum()),
         excluded_total=int((d.exclusion_reason != "").sum()), clean_rows=len(c),
         date_min=c.date.min(), date_max=c.date.max())
json.dump(s, open(f"{out}/cleaning-summary.json", "w"), indent=2)
print(json.dumps(s, indent=2))
