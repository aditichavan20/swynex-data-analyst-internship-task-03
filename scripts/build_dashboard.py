"""Step 3 - Build the self-contained dashboard (data embedded) from the clean CSV."""
import json, pandas as pd
c = pd.read_csv("data/processed/retail-sales-clean.csv")
rows = c[["region","category","month","quantity","returned","revenue","cogs"]].values.tolist()
html = open("scripts/dashboard_template.html", encoding="utf-8").read()
html = html.replace("/*DATA*/[]", json.dumps(rows, separators=(",", ":")))
html = html.replace("DATE_RANGE", json.dumps(f"{c.date.min()} to {c.date.max()}"))
open("dashboard/dashboard.html", "w", encoding="utf-8").write(html)
print("dashboard/dashboard.html written,", len(html)//1024, "KB")
