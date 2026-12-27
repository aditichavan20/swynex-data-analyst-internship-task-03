"""Independent KPI baseline (pandas), reconciled to the completed Task 02 totals.
KPI definitions (documented in README):
  net_sales     = sum(quantity*unit_price) of NON-returned orders
  gross_profit  = net_sales - sum(quantity*unit_cost) of NON-returned orders
  margin_pct    = gross_profit / net_sales
  return_rate   = returned orders / all orders (order-count basis)

Known Task 02 totals: net sales 699180.00; gross profit 244662.88;
margin 34.99%; return rate 8.07%. Currency is unspecified (source units).
"""
import pandas as pd
TASK02_BASELINE = {"net_sales": 699180.00, "gross_profit": 244662.88, "margin_pct": 0.3499283160273463, "return_rate": 0.08074534161490683}
def kpis(df):
    k = df[df.returned == 0]
    ns = k.revenue.sum(); gp = ns - k.cogs.sum()
    return dict(orders=len(df), net_sales=round(ns, 2), gross_profit=round(gp, 2),
                margin_pct=(gp / ns if ns else 0.0), return_rate=(df.returned.mean() if len(df) else 0.0))
if __name__ == "__main__":
    c = pd.read_csv("data/processed/retail-sales-clean.csv")
    print("ALL", kpis(c))
    for r, g in c.groupby("region"): print(r, kpis(g))
