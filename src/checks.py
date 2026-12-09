"""Checks as code for P7. Recomputes every headline number from the raw CSV
and verifies the workbook structure (live formulas, tables, charts)."""
import csv, subprocess, sys, tempfile
from pathlib import Path
from openpyxl import load_workbook
BASE = Path(__file__).resolve().parents[1]
rows = list(csv.DictReader(open(BASE / "data" / "raw" / "sales_SAMPLE.csv")))
fails = []
ran = []
def check(name, cond, detail=""):
    ran.append(name)
    print(("PASS " if cond else "FAIL ") + name + (f" — {detail}" if detail else ""))
    if not cond: fails.append(name)
def tot(month): return sum(int(r["amount_pkr"]) for r in rows if r["date"].startswith(month))
check("row count = 560", len(rows) == 560, str(len(rows)))
check("Jul revenue = 1,987,250", tot("2026-07") == 1987250, str(tot("2026-07")))
check("Aug revenue = 2,471,500", tot("2026-08") == 2471500, str(tot("2026-08")))
check("Sep revenue = 2,862,500", tot("2026-09") == 2862500, str(tot("2026-09")))
check("grand total = 7,321,250", sum(tot(m) for m in ["2026-07","2026-08","2026-09"]) == 7321250)
check("Sep orders = 205", sum(1 for r in rows if r["date"].startswith("2026-09")) == 205)
mom = tot("2026-09")/tot("2026-08")-1
check("Sep MoM growth ~ +15.8%", abs(mom - 0.1582) < 0.001, f"{mom:.2%}")
check("Sep category sums = Sep total", sum(sum(int(r["amount_pkr"]) for r in rows if r["date"].startswith("2026-09") and r["category"]==c) for c in sorted({r["category"] for r in rows})) == tot("2026-09"))
check("Sep top category = Furniture", max(((c, sum(int(r["amount_pkr"]) for r in rows if r["date"].startswith("2026-09") and r["category"]==c)) for c in sorted({r["category"] for r in rows})), key=lambda x: x[1])[0] == "Furniture")
wb = load_workbook(BASE / "outputs" / "monthly_report_SAMPLE.xlsx")
check("sheets = Data, Summary, Monthly Trend", wb.sheetnames == ["Data", "Summary", "Monthly Trend"], str(wb.sheetnames))
check("Data rows = 561 incl header", wb["Data"].max_row == 561, str(wb["Data"].max_row))
check("Summary B5 is a live formula", isinstance(wb["Summary"]["B5"].value, str) and wb["Summary"]["B5"].value.startswith("="), str(wb["Summary"]["B5"].value))
check("Summary B7 is a growth formula", isinstance(wb["Summary"]["B7"].value, str) and "B5/B6" in wb["Summary"]["B7"].value)
check("Summary has a chart", len(wb["Summary"]._charts) >= 1)
check("Monthly Trend has a chart", len(wb["Monthly Trend"]._charts) >= 1)
check("Apps Script file exists", (BASE / "apps_script" / "monthly_report_automation.gs").exists())
# A client file with only ONE month must still build (no previous month):
# previous-month revenue 0, growth formula shows "n/a" instead of crashing.
def _one_month_builds():
    import shutil
    with tempfile.TemporaryDirectory() as td:
        root = Path(td)
        (root / "src").mkdir(); (root / "data" / "raw").mkdir(parents=True); (root / "outputs").mkdir()
        shutil.copy(BASE / "src" / "build_report.py", root / "src" / "build_report.py")
        with open(root / "data" / "raw" / "sales_SAMPLE.csv", "w", newline="") as f:
            w = csv.DictWriter(f, fieldnames=["order_id", "date", "product", "category", "qty", "unit_price_pkr", "amount_pkr"])
            w.writeheader()
            w.writerows([r for r in rows if r["date"].startswith("2026-09")])
        r = subprocess.run([sys.executable, "src/build_report.py"], cwd=root, capture_output=True, text=True)
        if r.returncode != 0:
            return False, r.stderr.strip().splitlines()[-1] if r.stderr else "build failed"
        one = load_workbook(root / "outputs" / "monthly_report_SAMPLE.xlsx")
        b6, b7 = one["Summary"]["B6"].value, one["Summary"]["B7"].value
        return (b6 == 0 and isinstance(b7, str) and '"n/a"' in b7), f"B6={b6}, B7={b7}"
_ok, _detail = _one_month_builds()
check("one-month file still builds (prev 0, growth n/a)", _ok, _detail)
print(f"\n{len(ran) - len(fails)} of {len(ran)} checks passed" if not fails else f"\n{len(fails)} failures out of {len(ran)} checks")
sys.exit(1 if fails else 0)
