#!/usr/bin/env bash
# Reproduce every output from the raw CSV. Run from the repository root.
set -e
export PYTHONPATH=scripts
python scripts/clean_data.py
python scripts/kpi_baseline.py
python scripts/build_workbook.py
# Recalculate cached Excel formula values before the workbook reconciliation test.
if command -v libreoffice >/dev/null 2>&1; then
  RECALC_DIR="$(mktemp -d)"
  libreoffice --headless --convert-to xlsx --outdir "$RECALC_DIR" dashboard/kpi-dashboard-workbook.xlsx >/dev/null
  cp "$RECALC_DIR/kpi-dashboard-workbook.xlsx" dashboard/kpi-dashboard-workbook.xlsx
  rm -rf "$RECALC_DIR"
else
  echo "WARNING: LibreOffice not found; open/save the workbook in Excel or LibreOffice before checking cached formula values."
fi
python scripts/build_dashboard.py
python scripts/validate.py
