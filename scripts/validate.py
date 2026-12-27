"""Step 4 - Run validation tests; writes validation/validation-results.csv, evidence files, filled dashboard-validation.xlsx.
Pass/fail is computed from observed values - nothing is hardcoded as passed."""
import os, csv, json, subprocess, tempfile, sys
import pandas as pd, openpyxl
from playwright.sync_api import sync_playwright
sys.path.insert(0, "scripts"); from kpi_baseline import kpis, TASK02_BASELINE
EV = "validation/evidence"; c = pd.read_csv("data/processed/retail-sales-clean.csv"); res = []
def add(i, case, exp, obs, ok, ev): res.append(dict(test_id=i, test_case=case, expected=exp, observed=obs, pass_fail="PASS" if ok else "FAIL", evidence=ev))
def cards(pg):  # read the 4 KPI cards as numbers
    t = pg.inner_text("#cards").split("\n"); v = [t[i] for i in range(len(t)) if t[i] and t[i][0].isdigit() or (t[i] and t[i][0] == "-")]
    return dict(net=float(v[0].split()[0].replace(",", "")), gp=float(v[1].split()[0].replace(",", "")),
                margin=float(v[2].rstrip("%")), rr=float(v[3].rstrip("%")))
def setf(pg, m, r): pg.select_option("#fm", m); pg.select_option("#fr", r)
def close(a, e, tol): return abs(a - e) <= tol
with sync_playwright() as p:
    launch_options = {"args": ["--no-sandbox"]}
    if os.environ.get("CHROMIUM_PATH"):
        launch_options["executable_path"] = os.environ["CHROMIUM_PATH"]
    b = p.chromium.launch(**launch_options); pg = b.new_page(viewport={"width": 1200, "height": 800}); pg.set_content(open("dashboard/dashboard.html", encoding="utf-8").read())
    # ---- T01 normal: all filters
    k = kpis(c); o = cards(pg)
    ok = (close(k["net_sales"], TASK02_BASELINE["net_sales"], .005) and close(k["gross_profit"], TASK02_BASELINE["gross_profit"], .005) and close(k["margin_pct"], TASK02_BASELINE["margin_pct"], .000001) and close(k["return_rate"], TASK02_BASELINE["return_rate"], .000001) and close(o["net"], k["net_sales"], .5) and close(o["gp"], k["gross_profit"], .5) and close(o["margin"], k["margin_pct"]*100, .05) and close(o["rr"], k["return_rate"]*100, .05))
    add("T01", "Normal input - All/All dashboard KPIs and independent baseline vs completed Task 02 totals",
        f"Task 02: net_sales={TASK02_BASELINE['net_sales']:.2f}; gross_profit={TASK02_BASELINE['gross_profit']:.2f}; margin={TASK02_BASELINE['margin_pct']*100:.2f}%; return_rate={TASK02_BASELINE['return_rate']*100:.2f}%",
        f"net_sales={o['net']:.0f}; gross_profit={o['gp']:.0f}; margin={o['margin']}%; return_rate={o['rr']}%", ok, "evidence/shot_all.png; evidence/kpi_sweep.csv")
    # ---- T02 empty input to cleaning script
    with tempfile.TemporaryDirectory() as t:
        open(f"{t}/empty.csv", "w").write("order_id,date,region,category,quantity,unit_price,unit_cost,returned\n")
        r = subprocess.run([sys.executable, "scripts/clean_data.py", f"{t}/empty.csv", t], capture_output=True, text=True)
        wrote = [f for f in os.listdir(t) if f != "empty.csv"]
    open(f"{EV}/T02_empty_input_log.txt", "w").write(f"returncode={r.returncode}\nstdout={r.stdout}\nstderr={r.stderr}\nfiles_written={wrote}\n")
    add("T02", "Missing/empty input - header-only CSV passed to clean_data.py",
        "Script exits cleanly (code 0) with a clear warning, no traceback, no output files", f"returncode={r.returncode}; stdout='{r.stdout.strip()}'; traceback={'Traceback' in r.stderr}; files_written={wrote}",
        r.returncode == 0 and "WARNING" in r.stdout and "Traceback" not in r.stderr and wrote == [], f"evidence/T02_empty_input_log.txt")
    # ---- T03 constraint violation (invalid date / missing price / duplicates in raw)
    raw = pd.read_csv("data/raw/retail-sales-raw.csv", dtype=str, keep_default_na=False); ex = pd.read_csv("data/processed/excluded-rows.csv", dtype=str, keep_default_na=False)
    n_dup = int(raw.duplicated().sum()); bad_raw = raw.drop_duplicates(); bad_raw = bad_raw[(bad_raw.date == "invalid-date") | (bad_raw.unit_price == "")]
    leaked = [i for i in ex.order_id if i in set(c.order_id)]
    exp_rows = len(raw) - n_dup - len(bad_raw)
    ok = len(ex) == len(bad_raw) and len(c) == exp_rows and c.order_id.is_unique and not leaked and (c.unit_price > 0).all()
    add("T03", "Constraint violation - raw file has 25 duplicate rows, 10 invalid dates, 8 missing unit_price (17 distinct bad rows)",
        f"Rows violating constraints excluded and logged; clean rows = 525-{n_dup}-{len(bad_raw)} = {exp_rows}; order_id unique; no excluded order in KPIs",
        f"excluded-rows.csv={len(ex)}; clean rows={len(c)}; order_id unique={c.order_id.is_unique}; excluded ids found in clean data={len(leaked)}", ok, "data/processed/excluded-rows.csv; data/processed/cleaning-summary.json")
    # ---- T04 manual subset West + 2026-03 (hand calc with csv module, independent of pandas pipeline)
    seen, rows = set(), []
    for r in csv.DictReader(open("data/raw/retail-sales-raw.csv")):
        key = tuple(r.values())
        if key in seen: continue
        seen.add(key)
        if r["region"] == "West" and r["date"].startswith("2026-03") and r["unit_price"]: rows.append(r)
    ns = sum(int(r["quantity"]) * float(r["unit_price"]) for r in rows if r["returned"] == "0")
    cg = sum(int(r["quantity"]) * float(r["unit_cost"]) for r in rows if r["returned"] == "0")
    mgp = ns - cg; mrr = sum(r["returned"] == "1" for r in rows) / len(rows) * 100
    with open(f"{EV}/T04_manual_subset_West_2026-03.csv", "w", newline="") as f:
        w = csv.DictWriter(f, rows[0].keys()); w.writeheader(); w.writerows(rows)
    setf(pg, "2026-03", "West"); o = cards(pg); n_sel = pg.inner_text("#sel")
    pg.screenshot(path=f"{EV}/shot_West_2026-03.png", full_page=True)
    ok = close(o["net"], ns, .5) and close(o["gp"], mgp, .5) and close(o["rr"], mrr, .05) and f"{len(rows)} orders" in n_sel
    add("T04", "Filter vs manually calculated subset - Region=West, Month=2026-03",
        f"{len(rows)} orders; net_sales={ns:.0f}; gross_profit={mgp:.0f}; return_rate={mrr:.1f}% (hand-calculated from raw rows in T04 csv)",
        f"{n_sel.split(' (')[0]}; net_sales={o['net']:.0f}; gross_profit={o['gp']:.0f}; return_rate={o['rr']}%", ok, "evidence/T04_manual_subset_West_2026-03.csv; evidence/shot_West_2026-03.png")
    # ---- T05 no-data state
    pg.evaluate("dash.st.region='Nowhere'; dash.render()")
    vis = pg.is_visible("#nodata"); o = pg.inner_text("#cards"); pg.screenshot(path=f"{EV}/shot_no_data.png", full_page=True)
    ok = vis and "NaN" not in o and "Infinity" not in o and "0.0%" in o
    add("T05", "No-data state - filter combination with zero orders", "Warning banner shown; KPI cards show 0 / 0.0% (no NaN/Infinity)",
        f"banner_visible={vis}; NaN_in_cards={'NaN' in o}; Infinity_in_cards={'Infinity' in o}; cards='{o.replace(chr(10),' | ')}'", ok, "evidence/shot_no_data.png")
    # ---- T06 reset
    setf(pg, "2026-04", "South"); pg.click("#reset"); o = cards(pg); sel = (pg.input_value("#fm"), pg.input_value("#fr")); k = kpis(c)
    ok = sel == ("All", "All") and close(o["net"], k["net_sales"], .5) and not pg.is_visible("#nodata")
    add("T06", "Reset filters after selecting South / 2026-04", "Both dropdowns return to All; KPIs equal All/All totals", f"dropdowns={sel}; net_sales={o['net']:.0f}", ok, "observed by scripts/validate.py (Playwright clicks Reset filters); see evidence/kpi_sweep.csv for All/All values")
    # ---- T07 full sweep of every region x month in the dashboard
    sweep = []; allok = True
    for m in ["All"] + sorted(c.month.unique()):
        for g in ["All", "East", "North", "South", "West"]:
            sub = c[(c.region == g) | (g == "All")]; sub = sub[(sub.month == m) | (m == "All")]; k = kpis(sub); setf(pg, m, g); o = cards(pg)
            good = close(o["net"], k["net_sales"], .5) and close(o["gp"], k["gross_profit"], .5) and close(o["rr"], k["return_rate"]*100, .05) and close(o["margin"], k["margin_pct"]*100, .05)
            allok &= good; sweep.append(dict(month=m, region=g, expected_net=k["net_sales"], observed_net=o["net"], expected_gp=round(k["gross_profit"], 2), observed_gp=o["gp"],
                                             expected_return_pct=round(k["return_rate"]*100, 1), observed_return_pct=o["rr"], status="PASS" if good else "FAIL"))
    pd.DataFrame(sweep).to_csv(f"{EV}/kpi_sweep.csv", index=False)
    add("T07", "Filter sweep - all 30 Month x Region combinations in the dashboard", "Every combination matches the pandas baseline (net, GP, margin %, return %)", f"{sum(s['status']=='PASS' for s in sweep)}/{len(sweep)} combinations match", allok, "evidence/kpi_sweep.csv")
    b.close()
# ---- T08 workbook reconciliation sheet (formulas recalculated by LibreOffice)
z = openpyxl.load_workbook("dashboard/kpi-dashboard-workbook.xlsx", data_only=True)["Reconciliation"]
st = [z.cell(r, col).value for r in range(4, 34) for col in (5, 11, 15)]
add("T08", "Excel workbook - Reconciliation sheet (30 filters x net sales / gross profit / return rate)", "All 90 comparisons PASS (difference < 0.005)", f"{st.count('PASS')}/{len(st)} PASS; overall cell='{z['B35'].value}'", all(s == "PASS" for s in st) and len(st) == 90, "dashboard/kpi-dashboard-workbook.xlsx > Reconciliation")
pd.DataFrame(res).to_csv("validation/validation-results.csv", index=False)
# ---- fill the supplied template: validation/dashboard-validation.xlsx (actual = value OBSERVED in the HTML dashboard)
sw = pd.DataFrame(sweep); wb = openpyxl.load_workbook("validation/dashboard-validation-template.xlsx"); ws = wb.active
ws["A2"] = "Expected = independent pandas baseline reconciled to completed Task 02 totals. Actual = net sales card read from dashboard/dashboard.html with that filter applied. SYNTHETIC data."
ws["A2"].font = openpyxl.styles.Font(name="Arial", italic=True, size=9)
hdr_font = ws["A4"].font if ws["A4"].value else None
rows_ = [("All", "All", "All"), ("North", "North", "All"), ("East", "East", "All"), ("South", "South", "All"), ("West", "West", "All"),
         ("Month 2026-01", "All", "2026-01"), ("Month 2026-02", "All", "2026-02"), ("Month 2026-03", "All", "2026-03"), ("Month 2026-04", "All", "2026-04"), ("Month 2026-05", "All", "2026-05"),
         ("West | 2026-03", "West", "2026-03"), ("South | 2026-04", "South", "2026-04")]
for i, (nm, g, m) in enumerate(rows_, 4):
    row = sw[(sw.region == g) & (sw.month == m)].iloc[0]
    ws.cell(i, 1, nm).font = openpyxl.styles.Font(name="Arial"); ws.cell(i, 2, float(row.expected_net)).font = openpyxl.styles.Font(name="Arial", color="0000FF")
    ws.cell(i, 3, float(row.observed_net)).font = openpyxl.styles.Font(name="Arial", color="0000FF")
    ws.cell(i, 4, f"=C{i}-B{i}"); ws.cell(i, 5, f'=IF(ABS(D{i})<0.5,"PASS","FAIL")')
    for j in (2, 3, 4): ws.cell(i, j).number_format = "#,##0.00"
wb.save("validation/dashboard-validation.xlsx")
print(pd.DataFrame(res)[["test_id", "pass_fail"]].to_string(index=False))
