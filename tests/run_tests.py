#!/usr/bin/env python3
"""Tests for Restaurant Multi-Branch Finance ERP (SAMPLE suite).

Run: python3 tests/run_tests.py
Checks JS core logic via node, calculation assertions, workbook structure,
and LibreOffice headless recalculation (check cells = 0, no formula errors).
"""
import csv
import json
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
PASS = FAIL = 0
FAILURES = []


def check(name, cond, detail=""):
    global PASS, FAIL
    if cond:
        PASS += 1
        print(f"PASS  {name}")
    else:
        FAIL += 1
        FAILURES.append(name)
        print(f"FAIL  {name}  {detail}")


def approx(a, b, tol=0.01):
    return a is not None and abs(float(a) - float(b)) <= tol


# ---------- files & honesty ----------
for name in ["index.html", "README.md", "preview.svg", "sample-data.csv",
             "build_workbook.py", "restaurant-multi-branch-finance-erp.xlsx"]:
    check(f"file exists: {name}", (ROOT / name).is_file())

html = (ROOT / "index.html").read_text(encoding="utf-8")
check("index.html is Arabic RTL", 'lang="ar" dir="rtl"' in html)
check("index.html has no external CDN/scripts",
      not re.search(r'<script[^>]+src=|<link[^>]+href="http', html))
check("index.html marks SAMPLE", html.count("SAMPLE") >= 5)
check("index.html generic branches only",
      all(b in html for b in ["فرع أ", "فرع ب", "فرع ج"]))
for banned in ["Ampersand", "Dumbo", "City Garden", "ODAK", "Shebin",
               "شيبين", "Odoo", "SAP", "QuickBooks", "Xero", "Power BI"]:
    check(f"index.html does not claim/mention: {banned}", banned not in html)
for tab in ["لوحة المؤشرات", "التسوية اليومية", "العمولات", "فروق النقدية",
            "المصروفات", "P&L الفروع", "مقارنة الفروع", "الفحوصات الصفرية"]:
    check(f"module present: {tab}", tab in html)
for feat in ["localStorage", "btnExport", "fileImport", "btnReset", "btnClear",
             "@media print", "dailyForm", "expForm"]:
    check(f"feature present: {feat}", feat in html)

# ---------- extract JS core & run with node ----------
m = re.search(r"/\* CORE START \*/(.*?)/\* CORE END \*/", html, re.S)
check("JS core block extractable", bool(m))
core_js = m.group(1) if m else ""
node = shutil.which("node")
results = {}
if node and core_js:
    with tempfile.TemporaryDirectory() as td:
        core_path = Path(td) / "core.js"
        core_path.write_text(core_js, encoding="utf-8")
        r = subprocess.run([node, "--check", str(core_path)],
                           capture_output=True, text=True)
        check("node --check extracted core JS", r.returncode == 0, r.stderr[:300])
        # also syntax-check the full inline script
        script = re.search(r"<script>(.*?)</script>", html, re.S).group(1)
        full_path = Path(td) / "full.js"
        full_path.write_text(script, encoding="utf-8")
        r = subprocess.run([node, "--check", str(full_path)],
                           capture_output=True, text=True)
        check("node --check full inline script", r.returncode == 0, r.stderr[:300])

        runner = Path(td) / "run.js"
        runner.write_text(f"""
const C = require({json.dumps(str(core_path))});
const d = C.SEED.daily, e = C.SEED.expenses, s = C.SEED.settings;
const total = C.pnlFor("", d, e, s);
const perBranch = C.BRANCHES.map(b => C.pnlFor(b, d, e, s));
const comm = C.commissionsOf(d, s);
const checks = C.zeroChecks(d, e, s);
const filtered = C.filterRows(d, {{branch: "فرع أ", month: "2026-12", search: ""}});
const searched = C.filterRows(e, {{branch: "", month: "", search: "صيانة"}});
const csv = C.toCSV(d);
const reparsed = C.parseCSV(csv);
const edited = C.pnlFor("", d.concat([{{id:"X",date:"2026-12-07",branch:"فرع أ",
  sales:10000,cash:4000,card:3000,gateway:1000,delivery:1900,
  followStatus:"قيد المتابعة — اليوم التالي",note:"test"}}]), e, s);
console.log(JSON.stringify({{daily:d.length, expenses:e.length, total, perBranch,
  comm, checks, filtered:filtered.length, searched:searched.length,
  reparsed:reparsed.length, reparsedSales:C.sumBy(reparsed,"sales"),
  editedRevenue:edited.revenue, editedDiff:edited.difference,
  firstColl:C.collectionsOf(d[0]), firstDiff:C.differenceOf(d[0])}}));
""", encoding="utf-8")
        r = subprocess.run([node, str(runner)], capture_output=True, text=True)
        check("node core runner executes", r.returncode == 0, r.stderr[:300])
        if r.returncode == 0:
            results = json.loads(r.stdout.strip().splitlines()[-1])
else:
    check("node available for JS tests", False, "node not found")

if results:
    t = results["total"]
    check("seed daily rows = 18", results["daily"] == 18)
    check("seed expense rows = 12", results["expenses"] == 12)
    check("revenue = 425000", approx(t["revenue"], 425000), str(t["revenue"]))
    check("collections = 424590", approx(t["collections"], 424590), str(t["collections"]))
    check("difference = 410", approx(t["difference"], 410), str(t["difference"]))
    check("commissions = 14205.25", approx(results["comm"]["total"], 14205.25),
          str(results["comm"]))
    check("gateway base = 60610", approx(results["comm"]["gatewayBase"], 60610))
    check("delivery base = 84600", approx(results["comm"]["deliveryBase"], 84600))
    check("food = 152600", approx(t["food"], 152600))
    check("labor = 118700", approx(t["labor"], 118700))
    check("other opex = 35000", approx(t["otherOpex"], 35000))
    check("net = 104494.75", approx(t["net"], 104494.75), str(t["net"]))
    check("prime cost % = 63.84", approx(t["primeCostPct"], 63.84), str(t["primeCostPct"]))
    check("net margin % = 24.59", approx(t["netMarginPct"], 24.59), str(t["netMarginPct"]))
    branch_rev = [p["revenue"] for p in results["perBranch"]]
    check("branch revenues A/B/C", branch_rev == [200950, 134200, 89850], str(branch_rev))
    check("branch revenues sum to total", approx(sum(branch_rev), t["revenue"]))
    check("all 5 zero checks = 0.00",
          len(results["checks"]) == 5 and all(abs(c["value"]) < 0.005 for c in results["checks"]),
          str(results["checks"]))
    check("branch filter فرع أ = 6 rows", results["filtered"] == 6)
    check("search filter صيانة = 1 expense", results["searched"] == 1)
    check("CSV round-trip rows = 18", results["reparsed"] == 18)
    check("CSV round-trip sales preserved", approx(results["reparsedSales"], 425000))
    check("live-entry: +10000 sale moves revenue", approx(results["editedRevenue"], 435000))
    check("live-entry: difference moves to 510", approx(results["editedDiff"], 510))

# ---------- sample-data.csv matches seed ----------
with open(ROOT / "sample-data.csv", encoding="utf-8-sig", newline="") as f:
    rows = list(csv.DictReader(f))
check("sample-data.csv rows = 18", len(rows) == 18)
check("sample-data.csv sales total = 425000",
      approx(sum(float(r["sales"]) for r in rows), 425000))
check("sample-data.csv collections+difference = sales",
      approx(sum(float(r["cash"]) + float(r["card"]) + float(r["gateway"])
                 + float(r["delivery"]) for r in rows), 424590))

# ---------- workbook structure ----------
from openpyxl import load_workbook
wb = load_workbook(ROOT / "restaurant-multi-branch-finance-erp.xlsx")
expected_sheets = ["شرح", "إعدادات", "تسوية يومية", "مصروفات",
                   "P&L فروع", "لوحة المؤشرات", "فحوصات"]
check("workbook sheets (7, Arabic RTL names)", wb.sheetnames == expected_sheets,
      str(wb.sheetnames))
check("all sheets RTL", all(wb[s].sheet_view.rightToLeft for s in wb.sheetnames))
daily_ws = wb["تسوية يومية"]
check("daily collection formula H5", str(daily_ws["H5"].value).startswith("=IF"))
check("daily difference formula I5", "$C5-$H5" in str(daily_ws["I5"].value))
check("daily frozen panes", daily_ws.freeze_panes == "C5")
check("daily auto-filter", bool(daily_ws.auto_filter.ref))
pnl_ws = wb["P&L فروع"]
check("P&L revenue uses SUMIFS", "SUMIFS" in str(pnl_ws["B5"].value))
check("P&L commission uses settings %", "إعدادات" in str(pnl_ws["B12"].value))
check("settings gateway % = 2.5%", approx(wb["إعدادات"]["B5"].value, 0.025))
check("settings delivery % = 15%", approx(wb["إعدادات"]["B6"].value, 0.15))
formula_count = sum(1 for ws in wb.worksheets for row in ws.iter_rows()
                    for c in row if isinstance(c.value, str) and c.value.startswith("="))
check("workbook live formulas > 150", formula_count > 150, str(formula_count))
ext_links = [c.value for ws in wb.worksheets for row in ws.iter_rows() for c in row
             if isinstance(c.value, str) and ("http" in c.value or "[" in c.value)]
check("workbook no external links", not ext_links, str(ext_links[:3]))

# ---------- LibreOffice headless recalculation ----------
soffice = shutil.which("soffice") or shutil.which("libreoffice")
if soffice:
    with tempfile.TemporaryDirectory() as td:
        r = subprocess.run(
            [soffice, "--headless", "--calc", "--convert-to", "xlsx",
             "--outdir", td, str(ROOT / "restaurant-multi-branch-finance-erp.xlsx")],
            capture_output=True, text=True, timeout=180)
        converted = Path(td) / "restaurant-multi-branch-finance-erp.xlsx"
        check("LibreOffice headless convert/recalc", r.returncode == 0 and converted.is_file(),
              (r.stdout + r.stderr)[:300])
        if converted.is_file():
            wb2 = load_workbook(converted, data_only=True)
            chk = wb2["فحوصات"]
            vals = [chk.cell(row=r, column=2).value for r in range(5, 11)]
            check("LibreOffice: all 6 check cells = 0",
                  all(v is not None and abs(float(v)) < 0.01 for v in vals), str(vals))
            status = [chk.cell(row=r, column=3).value for r in range(5, 11)]
            check("LibreOffice: check statuses green ✓",
                  all(s and "✓" in str(s) for s in status), str(status))
            pnl2 = wb2["P&L فروع"]
            check("LibreOffice: P&L revenue E5 = 425000", approx(pnl2["E5"].value, 425000),
                  str(pnl2["E5"].value))
            check("LibreOffice: P&L net E17 = 104494.75", approx(pnl2["E17"].value, 104494.75),
                  str(pnl2["E17"].value))
            check("LibreOffice: prime % E11 ≈ 63.84%",
                  pnl2["E11"].value is not None and approx(pnl2["E11"].value * 100, 63.84, 0.05),
                  str(pnl2["E11"].value))
            errors = []
            for ws in wb2.worksheets:
                for row in ws.iter_rows():
                    for c in row:
                        if isinstance(c.value, str) and c.value.startswith("#"):
                            errors.append(f"{ws.title}!{c.coordinate}={c.value}")
            check("LibreOffice: no formula errors anywhere", not errors, str(errors[:5]))
else:
    check("LibreOffice available for recalc test", False, "soffice not found")

print(f"\n{PASS} passed, {FAIL} failed")
if FAILURES:
    print("Failures:", ", ".join(FAILURES))
sys.exit(1 if FAIL else 0)
