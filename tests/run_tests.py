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
            "المصروفات", "أرباح وخسائر الفروع", "مقارنة الفروع", "التقرير الشهري",
            "فحص الفروق", "دليل الاستخدام", "الرقابة اليومية", "تسويات المنصات والموازنة", "بطاقة الفروع الأسبوعية", "استهلاك وهالك وتحويلات"]:
    check(f"module present: {tab}", tab in html)
for feat in ["localStorage", "btnExport", "btnExportExp", "fileImport", "fileImportExp",
             "btnLoadDemo", "btnClear", "btnBackup", "fileRestore", "btnMonthlyPrint",
             "إعادة تهيئة / مسح كل البيانات", "تحميل بيانات تجريبية SAMPLE",
             "v6 2027-01-01", "blankState", "weeklyScorecard", "weeklyExportSheet", "weeklyZeroChecks", "v6Summary", "v6ZeroChecks", "usageCalc", "wasteValue", "transferCalc",
             "setWeeklyPrime", "setWeeklyDrop", "setWeeklyColl", "normalizeWeeklySettings", "creditSummary", "ingredientAlerts", "checklistProgress", "importPreview",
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
const weekly = C.weeklyScorecard(d, e, s, C.BRANCHES);
const weeklyLoose = C.weeklyScorecard(d, e, {{...s, weeklyPrimeMaxPct:75, weeklySalesDropPct:20, weeklyCollectionsMinPct:98}}, C.BRANCHES);
const weeklySheet = C.weeklyExportSheet(d, e, s, C.BRANCHES);
const weeklyChecks = C.weeklyZeroChecks(d, e, s, C.BRANCHES);
const v6 = C.v6Summary(C.SEED, "2026-12-06");
const v6checks = C.v6ZeroChecks(C.SEED);
const usageCsv = C.parseV4CSV("usages", C.toV4CSV("usages",C.SEED.usages), []);
const wasteCsv = C.parseV4CSV("wastes", C.toV4CSV("wastes",C.SEED.wastes), []);
const transferCsv = C.parseV4CSV("transfers", C.toV4CSV("transfers",C.SEED.transfers), []);
const badTransfer = C.validateTransferRow({{dispatchDate:"2026-12-05",receiveDate:"2026-12-04",fromBranch:"فرع أ",toBranch:"فرع أ",item:"x",dispatchedQty:1,receivedQty:0,unitCost:1,status:"في الطريق"}});
const v6sheets = C.v6ExportSheets(C.SEED);
const zeroSales = C.weeklyScorecard([], [{{id:"Z",date:"2026-12-01",branch:"فرع أ",category:"تكلفة طعام ومشروبات",amount:100}}], s, C.BRANCHES);
const gapWeek = C.weeklyScorecard([
  {{id:"G1",date:"2026-11-24",branch:"فرع أ",sales:1000,cash:1000,card:0,gateway:0,delivery:0}},
  {{id:"G2",date:"2026-12-08",branch:"فرع أ",sales:500,cash:500,card:0,gateway:0,delivery:0}}], [], s, C.BRANCHES);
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
  oldSettle:oldBackup.ok?oldBackup.state.settlements.length:-1,
  weeklyWeeks:weekly.weeks.map(w=>[w.weekStart,w.weekEnd,w.sales]),
  weeklyRows:weekly.rows.map(r=>[r.weekStart,r.rank,r.branch,r.sales,r.avgDailySales,
    r.avgDailyChangePct,r.collectionsPct,r.foodPct,r.laborPct,r.primePct,
    r.primeChangePts,r.contributionPct,r.netMarginPct,r.alerts.map(a=>a.type)]),
  weeklyAlertCount:weekly.alerts.length,
  weeklyLooseAlerts:weeklyLoose.alerts.length,
  weeklyThresholds:weekly.thresholds,
  weeklySheetName:weeklySheet.name,weeklySheetRows:weeklySheet.rows.length,
  weeklySheetHeaders:weeklySheet.headers.length,
  weeklySheetAlert:weeklySheet.rows[2][19],
  weeklyCheckValues:weeklyChecks.map(c=>c.value),
  zeroSalesPrime:zeroSales.rows.length?zeroSales.rows[0].primePct:"none",
  gapPrev:gapWeek.rows.length>1?gapWeek.rows[1].prevWeekStart:"none",
  weekStartSunday:C.weekStartOf("2026-12-06"),weekStartMonday:C.weekStartOf("2026-11-23"),
  restoredThresholds:restoredV4.ok?[restoredV4.state.settings.weeklyPrimeMaxPct,
    restoredV4.state.settings.weeklySalesDropPct,restoredV4.state.settings.weeklyCollectionsMinPct]:null,
  v6Over:v6.overUsageValue,v6Net:v6.usageVarianceValue,v6Waste:v6.wasteTotal,
  v6Transit:v6.inTransitValue,v6TransitCount:v6.inTransitCount,v6Shortage:v6.shortageValue,
  v6Age:v6.transfers[0].ageDays,v6checks:v6checks.map(c=>c.value),
  v6CsvRows:[usageCsv.rows.length,wasteCsv.rows.length,transferCsv.rows.length],
  v6CsvErrors:[usageCsv.errors.length,wasteCsv.errors.length,transferCsv.errors.length],
  badTransferOk:badTransfer.ok,v6SheetNames:v6sheets.map(x=>x.name),
  restoredV6:restoredV4.ok?[restoredV4.state.usages.length,restoredV4.state.wastes.length,restoredV4.state.transfers.length]:null,
  oldV6:oldBackup.ok?[oldBackup.state.usages.length,oldBackup.state.wastes.length,oldBackup.state.transfers.length]:null,
  oldThresholds:oldBackup.ok?[oldBackup.state.settings.weeklyPrimeMaxPct,
    oldBackup.state.settings.weeklySalesDropPct,oldBackup.state.settings.weeklyCollectionsMinPct]:null}}));
""", encoding="utf-8")
        r = subprocess.run([node, str(runner)], capture_output=True, text=True)
        check("node core runner executes", r.returncode == 0, r.stderr[:300])
        if r.returncode == 0:
            results = json.loads(r.stdout.strip().splitlines()[-1])
else:
    check("node available for JS tests", False, "node not found")

if results:
    t = results["total"]
    check("seed daily rows = 36 (two weeks)", results["daily"] == 36)
    check("seed expense rows = 24 (two weeks)", results["expenses"] == 24)
    check("revenue = 854000 (two SAMPLE weeks)", approx(t["revenue"], 854000), str(t["revenue"]))
    check("collections = 852240", approx(t["collections"], 852240), str(t["collections"]))
    check("difference = 1760", approx(t["difference"], 1760), str(t["difference"]))
    check("commissions = 29193.25", approx(results["comm"]["total"], 29193.25),
          str(results["comm"]))
    check("gateway base = 121330", approx(results["comm"]["gatewayBase"], 121330))
    check("delivery base = 174400", approx(results["comm"]["deliveryBase"], 174400))
    check("food = 314330", approx(t["food"], 314330))
    check("labor = 235070", approx(t["labor"], 235070))
    check("other opex = 69400", approx(t["otherOpex"], 69400))
    check("net = 206006.75", approx(t["net"], 206006.75), str(t["net"]))
    check("prime cost % = 64.33", approx(t["primeCostPct"], 64.33), str(t["primeCostPct"]))
    check("net margin % = 24.12", approx(t["netMarginPct"], 24.12), str(t["netMarginPct"]))
    branch_rev = [p["revenue"] for p in results["perBranch"]]
    check("branch revenues A/B/C (two weeks)", branch_rev == [380950, 287200, 185850], str(branch_rev))
    check("branch revenues sum to total", approx(sum(branch_rev), t["revenue"]))
    check("all 5 zero checks = 0.00",
          len(results["checks"]) == 5 and all(abs(c["value"]) < 0.005 for c in results["checks"]),
          str(results["checks"]))
    check("branch filter فرع أ = 6 rows", results["filtered"] == 6)
    check("search filter صيانة = 2 expenses (two weeks)", results["searched"] == 2)
    check("CSV round-trip rows = 36", results["reparsed"] == 36)
    check("CSV round-trip sales preserved", approx(results["reparsedSales"], 854000))
    check("live-entry: +10000 sale moves revenue", approx(results["editedRevenue"], 864000))
    check("live-entry: difference moves to 1860", approx(results["editedDiff"], 1860))
    check("v6 version marker", results["version"] == "v6 2027-01-01")
    check("branch ranking by margin A>B>C",
          [r[1] for r in results["ranking"]] == ["فرع أ", "فرع ب", "فرع ج"]
          and [r[0] for r in results["ranking"]] == [1, 2, 3], str(results["ranking"]))
    check("period comparison prev month", results["periodPrev"] == "2026-11")
    check("period comparison Dec vs Nov revenue delta = -4000",
          approx(results["periodDeltaRev"], -4000))
    check("aging: 2 open differences", results["agingCount"] == 2)
    check("aging: open total = 180", approx(results["agingTotal"], 180))
    check("aging: both >7 days at 2026-12-26", results["agingOld"] == 2)
    check("CSV import rejects bad date/negative rows", results["badRows"] == 2
          and results["badErrors"] >= 2, str(results))
    check("CSV import duplicate branch+date warning", results["badWarnings"] >= 1)
    check("CSV import Arabic headers (expenses)", approx(results["arExpAmount"], 1234))
    check("expenses CSV round-trip = 24", results["expRoundRows"] == 24)
    check("JSON backup validates + restores 36 rows",
          results["backupOk"] and results["backupDaily"] == 36)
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
          results["settleCsvRows"]==4 and results["budgetCsvRows"]==3 and results["opsCsvRows"]==36)
    check("v4 CSV numbered row errors + duplicate rejected",
          results["badV4Rows"]==0 and any("سطر 2" in e for e in results["badV4Errors"])
          and any("سطر 3" in e for e in results["badV4Errors"]), str(results["badV4Errors"]))
    check("v4 duplicates rejected",
          results["dupSettleOk"] is False and results["dupBudgetOk"] is False and results["dupOpsOk"] is False)
    check("v4 JSON backup carries settlements/budgets/ops",
          results["restoredV4Ok"] and results["restoredSettle"]==4 and results["restoredBudgets"]==3 and results["restoredOps"]==36)
    check("old backup migrates with empty v4 lists", results["oldSettle"]==0)
    check("v5 weekly weeks Mon-Sun x2 sales 429000/425000",
          results["weeklyWeeks"] == [["2026-11-23", "2026-11-29", 429000],
                                     ["2026-11-30", "2026-12-06", 425000]],
          str(results["weeklyWeeks"]))
    check("v5 weekStartOf Sunday/Monday",
          results["weekStartSunday"] == "2026-11-30" and results["weekStartMonday"] == "2026-11-23")
    wr = {(r[0], r[2]): r for r in results["weeklyRows"]}
    check("v5 weekly ratio math A latest food/labor/prime/contribution",
          approx(wr[("2026-11-30", "فرع أ")][7], 35.78) and approx(wr[("2026-11-30", "فرع أ")][8], 27.82)
          and approx(wr[("2026-11-30", "فرع أ")][9], 63.60)
          and approx(wr[("2026-11-30", "فرع أ")][11], 33.03), str(results["weeklyRows"]))
    check("v5 weekly prime C prior week = 72% collections 98.75%",
          approx(wr[("2026-11-23", "فرع ج")][9], 72) and approx(wr[("2026-11-23", "فرع ج")][6], 98.75))
    check("v5 weekly ranking latest by contribution A>B>C",
          [wr[("2026-11-30", b)][1] for b in ["فرع أ", "فرع ب", "فرع ج"]] == [1, 2, 3])
    check("v5 weekly prev-period variance B avg daily -12.29% prime -1.99pts",
          approx(wr[("2026-11-30", "فرع ب")][5], -12.29)
          and approx(wr[("2026-11-30", "فرع ب")][10], -1.99), str(wr[("2026-11-30", "فرع ب")]))
    check("v5 weekly first week has no prev comparison",
          wr[("2026-11-23", "فرع أ")][5] is None and wr[("2026-11-23", "فرع أ")][10] is None)
    check("v5 weekly alerts = 4 at default thresholds 65/10/99",
          results["weeklyAlertCount"] == 4
          and results["weeklyThresholds"] == {"weeklyPrimeMaxPct": 65,
              "weeklySalesDropPct": 10, "weeklyCollectionsMinPct": 99},
          str(results["weeklyThresholds"]))
    check("v5 weekly alert types prime/collections/salesDrop",
          wr[("2026-11-23", "فرع ب")][13] == ["prime"]
          and wr[("2026-11-23", "فرع ج")][13] == ["prime", "collections"]
          and wr[("2026-11-30", "فرع ب")][13] == ["salesDrop"])
    check("v5 weekly thresholds configurable (loose limits clear alerts)",
          results["weeklyLooseAlerts"] == 0)
    check("v5 weekly zero checks = 0",
          len(results["weeklyCheckValues"]) == 2
          and all(abs(v) < 0.005 for v in results["weeklyCheckValues"]))
    check("v5 weekly export sheet present with 6 branch-weeks + alert text",
          results["weeklySheetName"] == "بطاقة الفروع الأسبوعية"
          and results["weeklySheetRows"] == 6 and results["weeklySheetHeaders"] == 20
          and "تنبيه" in results["weeklySheetAlert"], str(results["weeklySheetAlert"]))
    check("v5 weekly zero-sales ratios are null not zero", results["zeroSalesPrime"] is None)
    check("v5 weekly gap week does not compare to older week", results["gapPrev"] is None)
    check("v5 backup carries weekly thresholds",
          results["restoredThresholds"] == [65, 10, 99], str(results["restoredThresholds"]))
    check("old backup migrates with default weekly thresholds",
          results["oldThresholds"] == [65, 10, 99], str(results["oldThresholds"]))
    check("v6 usage over/net variance = 4812/4020",
          approx(results["v6Over"], 4812) and approx(results["v6Net"], 4020), str(results["v6Over"]))
    check("v6 waste total = 730", approx(results["v6Waste"], 730))
    check("v6 transfers in transit 3960 x1 shortage 72 age 1",
          approx(results["v6Transit"], 3960) and results["v6TransitCount"] == 1
          and approx(results["v6Shortage"], 72) and results["v6Age"] == 1)
    check("v6 zero checks = 0", len(results["v6checks"]) == 3
          and all(abs(v) < 0.005 for v in results["v6checks"]))
    check("v6 CSV round-trip usages/wastes/transfers 3 each no errors",
          results["v6CsvRows"] == [3, 3, 3] and results["v6CsvErrors"] == [0, 0, 0],
          str(results["v6CsvErrors"]))
    check("v6 transfer validation rejects same branch + receive before dispatch",
          results["badTransferOk"] is False)
    check("v6 export sheets 3", results["v6SheetNames"] == ["فرق الاستهلاك", "سجل الهالك", "تحويلات الفروع"])
    check("v6 backup carries usages/wastes/transfers, old backup migrates empty",
          results["restoredV6"] == [3, 3, 3] and results["oldV6"] == [0, 0, 0],
          str(results["restoredV6"]) + str(results["oldV6"]))
    check("date validation leap years",
          results["validDate"] is False and results["validDate2"] is True)

# ---------- sample-data.csv matches seed ----------
with open(ROOT / "sample-data.csv", encoding="utf-8-sig", newline="") as f:
    rows = list(csv.DictReader(f))
check("sample-data.csv rows = 36", len(rows) == 36)
check("sample-data.csv sales total = 854000",
      approx(sum(float(r["sales"]) for r in rows), 854000))
check("sample-data.csv collections+difference = sales",
      approx(sum(float(r["cash"]) + float(r["card"]) + float(r["gateway"])
                 + float(r["delivery"]) for r in rows), 852240))

# ---------- workbook structure ----------
from openpyxl import load_workbook
wb = load_workbook(ROOT / "restaurant-multi-branch-finance-erp.xlsx")
expected_sheets = ["الرئيسية", "إعدادات", "تسوية يومية", "مصروفات",
                   "أرباح وخسائر الفروع", "لوحة المؤشرات", "فحص الفروق", "تقرير شهري",
                   "مبالغ منتظرة من الموردين", "أسعار مكونات", "إغلاق يوم", "تسويات منصات التوصيل",
                   "موازنة وتوقع", "تشغيل يومي", "بطاقة مقارنة الفروع", "بطاقة أسبوعية",
                   "فرق الاستهلاك", "سجل الهالك", "تحويلات الفروع", "دليل الاستخدام"]
check("workbook sheets (20, Home first, guide last, v6)", wb.sheetnames == expected_sheets,
      str(wb.sheetnames))
check("all sheets RTL", all(wb[s].sheet_view.rightToLeft for s in wb.sheetnames))
daily_ws = wb["تسوية يومية"]
check("daily collection formula H5", str(daily_ws["H5"].value).startswith("=IF"))
check("daily difference formula I5", "$C5-$H5" in str(daily_ws["I5"].value))
check("daily frozen panes", daily_ws.freeze_panes == "C5")
check("daily auto-filter", bool(daily_ws.auto_filter.ref))
pnl_ws = wb["أرباح وخسائر الفروع"]
check("أرباح وخسائر revenue uses SUMIFS", "SUMIFS" in str(pnl_ws["B5"].value))
check("أرباح وخسائر commission uses settings %", "إعدادات" in str(pnl_ws["B12"].value))
check("settings gateway % = 2.5%", approx(wb["إعدادات"]["B5"].value, 0.025))
check("settings delivery % = 15%", approx(wb["إعدادات"]["B6"].value, 0.15))
formula_count = sum(1 for ws in wb.worksheets for row in ws.iter_rows()
                    for c in row if isinstance(c.value, str) and c.value.startswith("="))
check("workbook live formulas > 150", formula_count > 150, str(formula_count))
ext_links = [c.value for ws in wb.worksheets for row in ws.iter_rows() for c in row
             if isinstance(c.value, str) and ("http" in c.value or "[" in c.value)]
check("workbook no external links", not ext_links, str(ext_links[:3]))
check("workbook v6 title", "v6" in str(wb.properties.title))
check("workbook Home active", wb.active.title == "الرئيسية")
check("workbook back-to-home links", all(wb[s]["A3"].hyperlink for s in wb.sheetnames[1:]))
check("v4 settlement expected formula", "F5-G5-I5" in str(wb["تسويات منصات التوصيل"]["N5"].value))
check("v4 budget target formula", "C5*D5" in str(wb["موازنة وتوقع"]["Q5"].value))
check("v4 budget actual month-aware formula", "TEXT" in str(wb["موازنة وتوقع"]["X5"].value))
check("v4 scorecard remaining formula", "B5-B5*I5-M5" in str(wb["بطاقة مقارنة الفروع"]["N5"].value))
check("v3 credit remaining formula", "MAX" in str(wb["مبالغ منتظرة من الموردين"]["P5"].value))
check("v3 ingredient alert formula uses settings", "إعدادات" in str(wb["أسعار مكونات"]["M5"].value))
check("v3 checklist close formula", "مقفل وموقع" in str(wb["إغلاق يوم"]["L5"].value))
check("monthly report sheet has live P&L links",
      "أرباح وخسائر الفروع" in str(wb["تقرير شهري"]["B5"].value))
check("settings weekly prime threshold = 65%", approx(wb["إعدادات"]["B11"].value, 0.65))
check("settings weekly sales-drop threshold = 10%", approx(wb["إعدادات"]["B12"].value, 0.10))
check("settings weekly collections threshold = 99%", approx(wb["إعدادات"]["B13"].value, 0.99))
check("v5 weekly sales SUMIFS formula", "SUMIFS" in str(wb["بطاقة أسبوعية"]["D5"].value))
check("v5 weekly alert formula uses settings thresholds",
      "إعدادات" in str(wb["بطاقة أسبوعية"]["R5"].value)
      and "$B$11" in str(wb["بطاقة أسبوعية"]["R5"].value))
check("v5 weekly ranking RANK formula", "RANK" in str(wb["بطاقة أسبوعية"]["E21"].value))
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
            chk = wb2["فحص الفروق"]
            vals = [chk.cell(row=r, column=2).value for r in range(5, 16)]
            check("LibreOffice: all 11 check cells = 0",
                  all(v is not None and abs(float(v)) < 0.01 for v in vals), str(vals))
            status = [chk.cell(row=r, column=3).value for r in range(5, 16)]
            check("LibreOffice: check statuses green ✓",
                  all(s and "✓" in str(s) for s in status), str(status))
            pnl2 = wb2["أرباح وخسائر الفروع"]
            check("LibreOffice: P&L revenue E5 = 854000", approx(pnl2["E5"].value, 854000),
                  str(pnl2["E5"].value))
            check("LibreOffice: P&L net E17 = 206006.75", approx(pnl2["E17"].value, 206006.75),
                  str(pnl2["E17"].value))
            check("LibreOffice: prime % E11 ≈ 64.33%",
                  pnl2["E11"].value is not None and approx(pnl2["E11"].value * 100, 64.33, 0.05),
                  str(pnl2["E11"].value))
            errors = []
            for ws in wb2.worksheets:
                for row in ws.iter_rows():
                    for c in row:
                        if isinstance(c.value, str) and c.value.startswith("#"):
                            errors.append(f"{ws.title}!{c.coordinate}={c.value}")
            check("LibreOffice: no formula errors anywhere", not errors, str(errors[:5]))
            rep_ws = wb2["تقرير شهري"]
            check("LibreOffice: report revenue B5 = branch A 380950",
                  approx(rep_ws["B5"].value, 380950), str(rep_ws["B5"].value))
            check("LibreOffice: report open differences = 2",
                  approx(rep_ws["B20"].value, 2), str(rep_ws["B20"].value))
            check("LibreOffice: v3 pending credit = 1410", approx(wb2["مبالغ منتظرة من الموردين"]["P26"].value,1410), str(wb2["مبالغ منتظرة من الموردين"]["P26"].value))
            check("LibreOffice: v3 ingredient alert impact = 8100", approx(wb2["أسعار مكونات"]["H26"].value,8100), str(wb2["أسعار مكونات"]["H26"].value))
            check("LibreOffice: v3 incomplete checklists = 1", approx(wb2["إغلاق يوم"]["L26"].value,1), str(wb2["إغلاق يوم"]["L26"].value))
            check("LibreOffice: v4 settlement expected total = 87472",
                  approx(wb2["تسويات منصات التوصيل"]["N26"].value,87472), str(wb2["تسويات منصات التوصيل"]["N26"].value))
            check("LibreOffice: v4 open settlement variance = 250",
                  approx(wb2["تسويات منصات التوصيل"]["P27"].value,250), str(wb2["تسويات منصات التوصيل"]["P27"].value))
            check("LibreOffice: v4 budget target total = 2174000",
                  approx(wb2["موازنة وتوقع"]["Q26"].value,2174000), str(wb2["موازنة وتوقع"]["Q26"].value))
            check("LibreOffice: v4 budget actual A month-aware = 200950",
                  approx(wb2["موازنة وتوقع"]["X5"].value,200950), str(wb2["موازنة وتوقع"]["X5"].value))
            check("LibreOffice: v4 scorecard avg check A = 388.72 (two weeks)",
                  approx(wb2["بطاقة مقارنة الفروع"]["F5"].value,388.72), str(wb2["بطاقة مقارنة الفروع"]["F5"].value))
            wk = wb2["بطاقة أسبوعية"]
            check("LibreOffice: v5 weekly sales total D17 = 854000",
                  approx(wk["D17"].value, 854000), str(wk["D17"].value))
            check("LibreOffice: v5 weekly prime total K17 = 549400",
                  approx(wk["K17"].value, 549400), str(wk["K17"].value))
            check("LibreOffice: v5 weekly prime C prior week L7 = 72%",
                  wk["L7"].value is not None and approx(wk["L7"].value * 100, 72, 0.05),
                  str(wk["L7"].value))
            check("LibreOffice: v5 weekly avg change B latest F9 ≈ -12.29%",
                  wk["F9"].value is not None and approx(wk["F9"].value * 100, -12.29, 0.05),
                  str(wk["F9"].value))
            check("LibreOffice: v5 weekly alert text C prior week",
                  "تنبيه: تكلفة الطعام والأجور" in str(wk["R7"].value) and "تحصيل" in str(wk["R7"].value),
                  str(wk["R7"].value))
            check("LibreOffice: v5 weekly ranking A first C third",
                  approx(wk["E21"].value, 1) and approx(wk["E23"].value, 3),
                  f'{wk["E21"].value}/{wk["E23"].value}')
            check("LibreOffice: report open amount = 180",
                  approx(rep_ws["B21"].value, 180), str(rep_ws["B21"].value))
else:
    check("LibreOffice available for recalc test", False, "soffice not found")


# ---------- dates + Excel/CSV round-trip (export -> re-import, totals) ----------
check("no Arabic diacritics (shadda/tanween) in app text",
      not re.search(r"[\u064b-\u0652\u0670]", html))
check("plain tab labels, no version tags in tabs",
      all(x in html for x in ["أرباح وخسائر الفروع", "الرقابة اليومية",
                              "بطاقة الفروع الأسبوعية", "فحص الفروق"])
      and "رقابة يومية v3" not in html and "بطاقة اسبوعية v5" not in html)
if node and core_js:
    rt_js = core_js + """
const out={};
out.fmt=fmtDMY("2026-12-05"); out.fmtMonth=fmtMonth("2026-12");
out.parseDMY=parseAnyDate("05/12/2026"); out.parseISO=parseAnyDate("2026-12-05");
out.parseSerial=parseAnyDate(46361); out.parseDateTime=parseAnyDate("2026-12-05T00:00:00.000");
out.parseBad=parseAnyDate("31/02/2026");
const daily=SEED.daily, exp=SEED.expenses;
const sum=(rows,k)=>Math.round(rows.reduce((a,r)=>a+Number(r[k]||0),0)*100)/100;
out.before={rows:daily.length,sales:sum(daily,"sales"),cash:sum(daily,"cash"),
  card:sum(daily,"card"),gateway:sum(daily,"gateway"),delivery:sum(daily,"delivery")};
const csv=toCSV(daily);
out.csvHead=csv.split("\\n")[0]; out.csvFirstDate=csv.split("\\n")[1].split(",")[0];
const back=parseDailyCSV(csv,[]);
out.after={rows:back.rows.length,errors:back.errors.length,sales:sum(back.rows,"sales"),
  cash:sum(back.rows,"cash"),card:sum(back.rows,"card"),
  gateway:sum(back.rows,"gateway"),delivery:sum(back.rows,"delivery")};
const expCsv=toExpensesCSV(exp); const expBack=parseExpensesCSV(expCsv);
out.expBefore={rows:exp.length,amount:sum(exp,"amount")};
out.expAfter={rows:expBack.rows.length,errors:expBack.errors.length,amount:sum(expBack.rows,"amount")};
// English headers + ISO + Excel serial date still accepted
const en=parseDailyCSV("date,branch,sales,cash,card,gateway,delivery,follow_status,note\\n"+
  "2026-12-05,فرع أ,1000,400,300,100,200,مطابقة — لا يوجد فرق,SAMPLE\\n"+
  "46361,فرع ب,2000,800,600,200,400,مطابقة — لا يوجد فرق,SAMPLE",[]);
out.english={rows:en.rows.length,errors:en.errors,dates:en.rows.map(r=>r.date),sales:sum(en.rows,"sales")};
// Excel (.xls SpreadsheetML) export -> re-import
const sheet={name:"التسوية اليومية",
  headers:["التاريخ","الفرع","المبيعات","نقدي","بطاقات","بوابة الدفع","التوصيل","حالة المتابعة","ملاحظة"],
  rows:daily.map(r=>[r.date,r.branch,r.sales,r.cash,r.card,r.gateway,r.delivery,r.followStatus,r.note])};
const xml=buildSpreadsheetML([sheet],"التقرير الشهري 12/2026");
out.xmlDateTime=(xml.match(/ss:Type="DateTime"/g)||[]).length;
out.xmlDateFmt=xml.includes('ss:Format="dd/mm/yyyy"');
out.xmlNumbers=(xml.match(/ss:Type="Number"/g)||[]).length;
const sheets=spreadsheetMLToSheets(xml);
const xlBack=parseDailyCSV(rowsToCSVText(sheets[0].rows.slice(1)),[]);
out.excelAfter={rows:xlBack.rows.length,errors:xlBack.errors.length,sales:sum(xlBack.rows,"sales"),
  cash:sum(xlBack.rows,"cash"),firstDate:xlBack.rows[0]&&xlBack.rows[0].date};
// V4 settlements CSV round-trip (Arabic headers, DMY)
const st=[{branch:"فرع أ",platform:"منصة SAMPLE",periodFrom:"2026-12-01",periodTo:"2026-12-05",
  payoutDate:"2026-12-08",gross:10000,restaurantDiscount:500,commissionPct:15,ads:200,refunds:100,
  otherDeductions:50,credits:0,statementPayout:7600,bankDeposit:7600,status:"بانتظار الكشف",
  owner:"محاسب",dueDate:"2026-12-10",note:"SAMPLE"}];
const stBack=parseV4CSV("settlements",toV4CSV("settlements",st),[]);
out.settle={rows:stBack.rows.length,errors:stBack.errors,gross:sum(stBack.rows,"gross"),
  from:stBack.rows[0]&&stBack.rows[0].periodFrom,to:stBack.rows[0]&&stBack.rows[0].periodTo};
console.log(JSON.stringify(out));
"""
    with tempfile.TemporaryDirectory() as td:
        f = Path(td) / "rt.js"; f.write_text(rt_js, encoding="utf-8")
        r = subprocess.run([node, str(f)], capture_output=True, text=True)
    check("round-trip script runs", r.returncode == 0, r.stderr[:300])
    if r.returncode == 0:
        o = json.loads(r.stdout.strip().splitlines()[-1])
        print("ROUND-TRIP restaurant:", json.dumps(o, ensure_ascii=False))
        check("date display DD/MM/YYYY + month MM/YYYY",
              o["fmt"] == "05/12/2026" and o["fmtMonth"] == "12/2026")
        check("import accepts DMY + ISO + Excel serial + DateTime, rejects 31/02",
              o["parseDMY"] == o["parseISO"] == o["parseSerial"] == o["parseDateTime"] == "2026-12-05"
              and o["parseBad"] == "", str(o))
        check("CSV export Arabic headers + DMY dates",
              o["csvHead"].startswith("التاريخ,الفرع,المبيعات")
              and re.fullmatch(r"\d{2}/\d{2}/\d{4}", o["csvFirstDate"]) is not None, o["csvHead"])
        check("CSV round-trip daily totals match",
              o["after"]["rows"] == o["before"]["rows"] and o["after"]["errors"] == 0
              and all(approx(o["after"][k], o["before"][k]) for k in
                      ["sales", "cash", "card", "gateway", "delivery"]),
              f'{o["before"]} -> {o["after"]}')
        check("CSV round-trip expenses totals match",
              o["expAfter"]["rows"] == o["expBefore"]["rows"] and o["expAfter"]["errors"] == 0
              and approx(o["expAfter"]["amount"], o["expBefore"]["amount"]))
        check("English headers + ISO + serial dates import",
              o["english"]["rows"] == 2 and o["english"]["dates"] == ["2026-12-05", "2026-12-05"]
              and approx(o["english"]["sales"], 3000), str(o["english"]))
        check("Excel export real date cells dd/mm/yyyy + number cells",
              o["xmlDateTime"] == o["before"]["rows"] and o["xmlDateFmt"]
              and o["xmlNumbers"] >= o["before"]["rows"] * 5, str(o))
        check("Excel export -> re-import totals match",
              o["excelAfter"]["rows"] == o["before"]["rows"] and o["excelAfter"]["errors"] == 0
              and approx(o["excelAfter"]["sales"], o["before"]["sales"])
              and approx(o["excelAfter"]["cash"], o["before"]["cash"]), str(o["excelAfter"]))
        check("settlements CSV round-trip DMY",
              o["settle"]["rows"] == 1 and approx(o["settle"]["gross"], 10000)
              and o["settle"]["from"] == "2026-12-01" and o["settle"]["to"] == "2026-12-05",
              str(o["settle"]))
# workbook date cells are real dates formatted dd/mm/yyyy, no text dates
_date_cells = [c for s in wb.sheetnames for row in wb[s].iter_rows() for c in row
               if c.data_type == "d"]
_text_dates = [c for s in wb.sheetnames for row in wb[s].iter_rows() for c in row
               if isinstance(c.value, str)
               and re.fullmatch(r"\d{4}-\d{2}-\d{2}", c.value.strip())]
check("workbook real date cells dd/mm/yyyy, no ISO text dates",
      len(_date_cells) >= 100 and not _text_dates
      and all(c.number_format == "dd/mm/yyyy" for c in _date_cells),
      f"dates={len(_date_cells)} text={len(_text_dates)}")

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

