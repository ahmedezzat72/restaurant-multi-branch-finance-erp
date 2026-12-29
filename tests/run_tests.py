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
      not re.search(r'<script[^>]+src=|<link[^>]+href="http', html)
      and "cdn.jsdelivr" not in html and "ExcelJS" not in html)
check("index.html marks SAMPLE", html.count("SAMPLE") >= 5)
check("index.html generic branches only",
      all(b in html for b in ["فرع أ", "فرع ب", "فرع ج"]))
for banned in ["Ampersand", "Dumbo", "City Garden", "ODAK", "Shebin",
               "شيبين", "Odoo", "SAP", "QuickBooks", "Xero", "Power BI"]:
    check(f"index.html does not claim/mention: {banned}", banned not in html)
for tab in ["لوحة المؤشرات", "التسوية اليومية", "العمولات", "فروق النقدية",
            "المصروفات", "P&L الفروع", "مقارنة الفروع", "التقرير الشهري",
            "الفحوصات الصفرية", "دليل الاستخدام", "رقابة يومية v3", "تسويات وموازنة v4"]:
    check(f"module present: {tab}", tab in html)
for feat in ["localStorage", "btnExport", "btnExportExp", "fileImport", "fileImportExp",
             "btnLoadDemo", "btnClear", "btnBackup", "fileRestore", "btnMonthlyPrint",
             "إعادة تهيئة / مسح كل البيانات", "تحميل بيانات تجريبية SAMPLE",
             "v4 2026-12-29", "blankState", "creditSummary", "ingredientAlerts", "checklistProgress", "importPreview",
             "settlementSummary", "budgetVsActual", "branchScorecard", "parseV4CSV", "fileImportV4", "btnExportV4",
             "tabular-nums", "min-height:44px", "prefers-reduced-motion", "يقرأ داخل متصفحك فقط",
             "مفتوح — بانتظار التسوية", "تمت التسوية",
             "@media print", "dailyForm", "expForm", "branchForm"]:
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
const ranking = C.branchRanking(d, e, s);
const period = C.periodComparison(d, e, s, "2026-12");
const aging = C.differenceAging(d, "2026-12-26");
const badImport = C.parseDailyCSV("date,branch,sales,cash\\n2026-13-40,فرع أ,-5,0\\n2026-12-01,فرع أ,1000,900\\n2026-12-01,فرع أ,1000,1000", []);
const arExp = C.parseExpensesCSV("التاريخ,الفرع,التصنيف,المبلغ\\n2026-12-02,فرع ب,مرافق,1234");
const expRound = C.parseExpensesCSV(C.toExpensesCSV(e));
const backup = C.makeBackup({{daily:d, expenses:e, credits:C.SEED.credits, ingredients:C.SEED.ingredients, checklists:C.SEED.checklists, settings:s, branches:C.BRANCHES, meta:{{mode:"demo"}}}});
const oldBackup = C.validateBackup({{state:{{daily:d, expenses:e, settings:{{gatewayPct:2.5,deliveryPct:15}}, branches:C.BRANCHES}}}});
const credit = C.creditSummary(C.SEED.credits, "2026-12-27");
const ing = C.ingredientAlerts(C.SEED.ingredients, 10);
const chkSum = C.checklistSummary(C.SEED.checklists);
const badCredit = C.validateCreditRow({{branch:"فرع أ",supplier:"x",claimDate:"2026-12-01",item:"y",reason:"نقص تسليم",qty:1,agreedPrice:10,appliedAmount:20,status:"بانتظار رد المورد"}});
const dupCheck = C.validateChecklistRow(C.SEED.checklists[0], C.SEED.checklists, "NEW");
const restored = C.validateBackup(JSON.parse(JSON.stringify(backup)));
const badBackup = C.validateBackup({{x:1}});
const dupWarn = C.validateDailyRow({{date:"2026-12-01",branch:"فرع أ",sales:100,cash:100,card:0,gateway:0,delivery:0,followStatus:"مطابقة — لا يوجد فرق"}}, d, "NEW");
const varFlag = C.varianceFlag({{sales:10000,cash:0,card:0,gateway:0,delivery:0}});
const settle = C.settlementSummary(C.SEED.settlements, 1, "2026-12-29");
const budgets = C.SEED.budgets.map(b=>C.budgetVsActual(b,d,e,s));
const score = C.branchScorecard(C.SEED.ops,d,e,s,C.BRANCHES,"2026-12");
const v4checks = C.v4ZeroChecks({{...C.SEED,branches:C.BRANCHES}});
const settleCsv = C.parseV4CSV("settlements", C.toV4CSV("settlements",C.SEED.settlements), []);
const budgetCsv = C.parseV4CSV("budgets", C.toV4CSV("budgets",C.SEED.budgets), []);
const opsCsv = C.parseV4CSV("ops", C.toV4CSV("ops",C.SEED.ops), []);
const badV4 = C.parseV4CSV("ops","date,branch,orders,covers,labor_hours\\n2026-13-01,فرع أ,-1,2,3\\n2026-12-01,فرع أ,1,2,3", C.SEED.ops);
const dupSettle = C.validateSettlementRow(C.SEED.settlements[0], C.SEED.settlements, "NEW");
const dupBudget = C.validateBudgetRow(C.SEED.budgets[0], C.SEED.budgets, "NEW");
const dupOps = C.validateOpsRow(C.SEED.ops[0], C.SEED.ops, "NEW");
const backupV4 = C.makeBackup({{...C.SEED,branches:C.BRANCHES,meta:{{mode:"demo"}}}});
const restoredV4 = C.validateBackup(JSON.parse(JSON.stringify(backupV4)));
const xml = C.buildSpreadsheetML([{{name:"t",headers:["a"],rows:[[1]]}}], "T");
console.log(JSON.stringify({{daily:d.length, expenses:e.length, total, perBranch,
  comm, checks, filtered:filtered.length, searched:searched.length,
  reparsed:reparsed.length, reparsedSales:C.sumBy(reparsed,"sales"),
  editedRevenue:edited.revenue, editedDiff:edited.difference,
  firstColl:C.collectionsOf(d[0]), firstDiff:C.differenceOf(d[0]),
  version:C.APP_VERSION, ranking:ranking.map(p=>[p.rank,p.branch,p.netMarginPct]),
  periodPrev:period.prevMonth, periodDeltaRev:period.delta.revenue.value,
  agingCount:aging.count, agingTotal:aging.totalOpen,
  agingOld:aging.buckets[3].count,
  badRows:badImport.rows.length, badErrors:badImport.errors.length,
  badWarnings:badImport.warnings.length,
  arExpAmount:arExp.rows.length?arExp.rows[0].amount:null,
  expRoundRows:expRound.rows.length,
  backupOk:restored.ok, backupDaily:restored.ok?restored.state.daily.length:0,
  backupCredits:restored.ok?restored.state.credits.length:0, oldBackupOk:oldBackup.ok, oldCredits:oldBackup.ok?oldBackup.state.credits.length:-1,
  creditPending:credit.pendingAmount, creditCount:credit.pendingCount, creditClaimed:credit.totalClaimed,
  ingAlerts:ing.alertCount, ingImpact:ing.monthlyImpact, chkClosed:chkSum.closed, chkIncomplete:chkSum.incomplete,
  badCreditOk:badCredit.ok, dupCheckOk:dupCheck.ok,
  badBackupOk:badBackup.ok, dupWarnings:dupWarn.warnings.length,
  varFlag:!!varFlag, xmlOk:xml.includes("Excel.Sheet")&&xml.includes("urn:schemas-microsoft-com:office:spreadsheet"),
  validDate:C.isValidISODate("2026-02-29"), validDate2:C.isValidISODate("2024-02-29"),
  settleCount:settle.count,settleOpen:settle.openCount,settleGross:settle.gross,
  settleExpected:settle.expected,settleOpenVariance:settle.openVariance,
  settleTopPlatform:settle.platforms[0].platform,settleTopTake:settle.platforms[0].effectiveTakePct,
  budgetTargets:budgets.map(b=>b.targetSales),budgetPrime:budgets.map(b=>b.primeBudgetPct),
  budgetForecast:budgets.map(b=>b.forecastAttainmentPct),budgetBE:budgets.map(b=>b.breakEvenSales),
  budgetRequired:budgets.map(b=>b.requiredDailySales),
  scoreAvg:score.map(r=>r.avgCheck),scoreSPLH:score.map(r=>r.salesPerLaborHour),
  scoreRemainingPct:score.map(r=>r.remainingPct),scoreOrders:score.map(r=>r.orders),
  v4checks:v4checks.map(c=>c.value),
  settleCsvRows:settleCsv.rows.length,budgetCsvRows:budgetCsv.rows.length,opsCsvRows:opsCsv.rows.length,
  badV4Rows:badV4.rows.length,badV4Errors:badV4.errors,
  dupSettleOk:dupSettle.ok,dupBudgetOk:dupBudget.ok,dupOpsOk:dupOps.ok,
  restoredV4Ok:restoredV4.ok,restoredSettle:restoredV4.ok?restoredV4.state.settlements.length:0,
  restoredBudgets:restoredV4.ok?restoredV4.state.budgets.length:0,
  restoredOps:restoredV4.ok?restoredV4.state.ops.length:0,
  oldSettle:oldBackup.ok?oldBackup.state.settlements.length:-1}}));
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
    check("v4 version marker", results["version"] == "v4 2026-12-29")
    check("branch ranking by margin A>B>C",
          [r[1] for r in results["ranking"]] == ["فرع أ", "فرع ب", "فرع ج"]
          and [r[0] for r in results["ranking"]] == [1, 2, 3], str(results["ranking"]))
    check("period comparison prev month", results["periodPrev"] == "2026-11")
    check("period comparison revenue delta vs empty prev",
          approx(results["periodDeltaRev"], 425000))
    check("aging: 2 open differences", results["agingCount"] == 2)
    check("aging: open total = 180", approx(results["agingTotal"], 180))
    check("aging: both >7 days at 2026-12-26", results["agingOld"] == 2)
    check("CSV import rejects bad date/negative rows", results["badRows"] == 2
          and results["badErrors"] >= 2, str(results))
    check("CSV import duplicate branch+date warning", results["badWarnings"] >= 1)
    check("CSV import Arabic headers (expenses)", approx(results["arExpAmount"], 1234))
    check("expenses CSV round-trip = 12", results["expRoundRows"] == 12)
    check("JSON backup validates + restores 18 rows",
          results["backupOk"] and results["backupDaily"] == 18)
    check("JSON backup rejects garbage", not results["badBackupOk"])
    check("duplicate warning on manual entry", results["dupWarnings"] >= 1)
    check("variance flag on huge shortfall", results["varFlag"])
    check("SpreadsheetML export builder", results["xmlOk"])
    check("v3 pending supplier credit = 1410 in 2 claims", approx(results["creditPending"],1410) and results["creditCount"]==2)
    check("v3 total claimed = 2910", approx(results["creditClaimed"],2910))
    check("v3 ingredient alert 1 impact 8100", results["ingAlerts"]==1 and approx(results["ingImpact"],8100))
    check("v3 checklist closed 1 incomplete 1", results["chkClosed"]==1 and results["chkIncomplete"]==1)
    check("v3 credit over-applied rejected", results["badCreditOk"] is False)
    check("v3 duplicate branch-day checklist rejected", results["dupCheckOk"] is False)
    check("v3 backup carries credits", results["backupCredits"]==3)
    check("v2 backup migrates with empty v3 lists", results["oldBackupOk"] and results["oldCredits"]==0)
    check("v4 settlements 4 gross 102300 expected 87472",
          results["settleCount"]==4 and approx(results["settleGross"],102300) and approx(results["settleExpected"],87472), str(results))
    check("v4 settlements open 2 variance 250",
          results["settleOpen"]==2 and approx(results["settleOpenVariance"],250))
    check("v4 platform take-rate ranking",
          "SAMPLE ب" in results["settleTopPlatform"] and approx(results["settleTopTake"],20.25))
    check("v4 budget targets A/B/C",
          results["budgetTargets"]==[1014000,684000,476000], str(results["budgetTargets"]))
    check("v4 budget prime % A 63.61", approx(results["budgetPrime"][0],63.61))
    check("v4 budget forecast attainment A 102.39", approx(results["budgetForecast"][0],102.39))
    check("v4 budget break-even A 827586.21", approx(results["budgetBE"][0],827586.21))
    check("v4 budget required daily A 32522", approx(results["budgetRequired"][0],32522))
    check("v4 scorecard orders A/B/C", results["scoreOrders"]==[518,374,265], str(results["scoreOrders"]))
    check("v4 scorecard avg check A 387.93", approx(results["scoreAvg"][0],387.93))
    check("v4 scorecard sales per labor hour A 626.01", approx(results["scoreSPLH"][0],626.01))
    check("v4 scorecard remaining % C 32.57", approx(results["scoreRemainingPct"][2],32.57))
    check("v4 zero checks all zero", len(results["v4checks"])==3 and all(abs(v)<0.005 for v in results["v4checks"]), str(results["v4checks"]))
    check("v4 CSV round-trips settlements/budgets/ops",
          results["settleCsvRows"]==4 and results["budgetCsvRows"]==3 and results["opsCsvRows"]==18)
    check("v4 CSV numbered row errors + duplicate rejected",
          results["badV4Rows"]==0 and any("سطر 2" in e for e in results["badV4Errors"])
          and any("سطر 3" in e for e in results["badV4Errors"]), str(results["badV4Errors"]))
    check("v4 duplicates rejected",
          results["dupSettleOk"] is False and results["dupBudgetOk"] is False and results["dupOpsOk"] is False)
    check("v4 JSON backup carries settlements/budgets/ops",
          results["restoredV4Ok"] and results["restoredSettle"]==4 and results["restoredBudgets"]==3 and results["restoredOps"]==18)
    check("old backup migrates with empty v4 lists", results["oldSettle"]==0)
    check("date validation leap years",
          results["validDate"] is False and results["validDate2"] is True)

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
expected_sheets = ["الرئيسية", "إعدادات", "تسوية يومية", "مصروفات",
                   "P&L فروع", "لوحة المؤشرات", "فحوصات", "تقرير شهري",
                   "ائتمان مورد", "اسعار مكونات", "اغلاق يوم", "تسويات منصات",
                   "موازنة وتوقع", "تشغيل يومي", "بطاقة فروع", "دليل الاستخدام"]
check("workbook sheets (16, Home first, guide last, v4)", wb.sheetnames == expected_sheets,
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
check("workbook v4 title", "v4" in str(wb.properties.title))
check("workbook Home active", wb.active.title == "الرئيسية")
check("workbook back-to-home links", all(wb[s]["A3"].hyperlink for s in wb.sheetnames[1:]))
check("v4 settlement expected formula", "F5-G5-I5" in str(wb["تسويات منصات"]["N5"].value))
check("v4 budget target formula", "C5*D5" in str(wb["موازنة وتوقع"]["Q5"].value))
check("v4 budget actual month-aware formula", "TEXT" in str(wb["موازنة وتوقع"]["X5"].value))
check("v4 scorecard remaining formula", "B5-B5*I5-M5" in str(wb["بطاقة فروع"]["N5"].value))
check("v3 credit remaining formula", "MAX" in str(wb["ائتمان مورد"]["P5"].value))
check("v3 ingredient alert formula uses settings", "إعدادات" in str(wb["اسعار مكونات"]["M5"].value))
check("v3 checklist close formula", "مقفل وموقع" in str(wb["اغلاق يوم"]["L5"].value))
check("monthly report sheet has live P&L links",
      "P&L فروع" in str(wb["تقرير شهري"]["B5"].value))
check("monthly report open-difference count formula",
      "COUNTIF" in str(wb["تقرير شهري"]["B20"].value))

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
            vals = [chk.cell(row=r, column=2).value for r in range(5, 14)]
            check("LibreOffice: all 9 check cells = 0",
                  all(v is not None and abs(float(v)) < 0.01 for v in vals), str(vals))
            status = [chk.cell(row=r, column=3).value for r in range(5, 14)]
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
            rep_ws = wb2["تقرير شهري"]
            check("LibreOffice: report revenue B5 = branch A 200950",
                  approx(rep_ws["B5"].value, 200950), str(rep_ws["B5"].value))
            check("LibreOffice: report open differences = 2",
                  approx(rep_ws["B20"].value, 2), str(rep_ws["B20"].value))
            check("LibreOffice: v3 pending credit = 1410", approx(wb2["ائتمان مورد"]["P26"].value,1410), str(wb2["ائتمان مورد"]["P26"].value))
            check("LibreOffice: v3 ingredient alert impact = 8100", approx(wb2["اسعار مكونات"]["H26"].value,8100), str(wb2["اسعار مكونات"]["H26"].value))
            check("LibreOffice: v3 incomplete checklists = 1", approx(wb2["اغلاق يوم"]["L26"].value,1), str(wb2["اغلاق يوم"]["L26"].value))
            check("LibreOffice: v4 settlement expected total = 87472",
                  approx(wb2["تسويات منصات"]["N26"].value,87472), str(wb2["تسويات منصات"]["N26"].value))
            check("LibreOffice: v4 open settlement variance = 250",
                  approx(wb2["تسويات منصات"]["P27"].value,250), str(wb2["تسويات منصات"]["P27"].value))
            check("LibreOffice: v4 budget target total = 2174000",
                  approx(wb2["موازنة وتوقع"]["Q26"].value,2174000), str(wb2["موازنة وتوقع"]["Q26"].value))
            check("LibreOffice: v4 budget actual A month-aware = 200950",
                  approx(wb2["موازنة وتوقع"]["X5"].value,200950), str(wb2["موازنة وتوقع"]["X5"].value))
            check("LibreOffice: v4 scorecard avg check A = 387.93",
                  approx(wb2["بطاقة فروع"]["F5"].value,387.93), str(wb2["بطاقة فروع"]["F5"].value))
            check("LibreOffice: report open amount = 180",
                  approx(rep_ws["B21"].value, 180), str(rep_ws["B21"].value))
else:
    check("LibreOffice available for recalc test", False, "soffice not found")

print(f"\n{PASS} passed, {FAIL} failed")
if FAILURES:
    print("Failures:", ", ".join(FAILURES))
sys.exit(1 if FAIL else 0)

# --- Ahmed formatted Excel export check ---
def _excel_export_check():
    import pathlib as _p
    _html = (_p.Path(__file__).resolve().parent.parent / "index.html").read_text(encoding="utf-8")
    assert "AHMED-EXCEL-EXPORT:START" in _html, "excel export block missing"
    assert "تصدير تقرير Excel" in _html, "excel export button missing"
    assert "__ahmedExcelExport" in _html and "SpreadsheetML" in _html, "excel export logic missing"
    assert "cdn.jsdelivr" not in _html and "ExcelJS" not in _html, "external CDN must be gone in v2"
    print("PASS formatted Excel export present")
_excel_export_check()

