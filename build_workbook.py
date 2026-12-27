#!/usr/bin/env python3
"""Restaurant Multi-Branch Finance ERP — v3 real-use workbook builder (2026-12-27).

Original portfolio/learning sample designed by Ahmed Ezzat Ahmed (accountant).
Seed data is fictional SAMPLE and clearly labelled; clear the yellow cells to start
with real data. No macros, no external links.
Usage: python3 build_workbook.py [output.xlsx]
"""
import json
import sys
from copy import copy
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

SEED = json.loads(r'''{
 "daily": [
  {
   "id": "D01",
   "date": "2026-12-01",
   "branch": "فرع أ",
   "sales": 31500,
   "cash": 10710,
   "card": 9760,
   "gateway": 4720,
   "delivery": 6310,
   "followStatus": "مطابقة — لا يوجد فرق",
   "note": "بيانات تجريبية SAMPLE"
  },
  {
   "id": "D02",
   "date": "2026-12-01",
   "branch": "فرع ب",
   "sales": 21400,
   "cash": 8130,
   "card": 5990,
   "gateway": 3000,
   "delivery": 4280,
   "followStatus": "مطابقة — لا يوجد فرق",
   "note": "بيانات تجريبية SAMPLE"
  },
  {
   "id": "D03",
   "date": "2026-12-01",
   "branch": "فرع ج",
   "sales": 14200,
   "cash": 5820,
   "card": 3690,
   "gateway": 1850,
   "delivery": 2765,
   "followStatus": "تمت التسوية في اليوم التالي",
   "note": "فرق نقدي تجريبي SAMPLE للمتابعة"
  },
  {
   "id": "D04",
   "date": "2026-12-02",
   "branch": "فرع أ",
   "sales": 32800,
   "cash": 11480,
   "card": 9840,
   "gateway": 4920,
   "delivery": 6380,
   "followStatus": "تمت التسوية في اليوم التالي",
   "note": "فرق نقدي تجريبي SAMPLE للمتابعة"
  },
  {
   "id": "D05",
   "date": "2026-12-02",
   "branch": "فرع ب",
   "sales": 20850,
   "cash": 8130,
   "card": 5630,
   "gateway": 2920,
   "delivery": 4170,
   "followStatus": "مطابقة — لا يوجد فرق",
   "note": "بيانات تجريبية SAMPLE"
  },
  {
   "id": "D06",
   "date": "2026-12-02",
   "branch": "فرع ج",
   "sales": 13850,
   "cash": 5820,
   "card": 3460,
   "gateway": 1800,
   "delivery": 2770,
   "followStatus": "مطابقة — لا يوجد فرق",
   "note": "بيانات تجريبية SAMPLE"
  },
  {
   "id": "D07",
   "date": "2026-12-03",
   "branch": "فرع أ",
   "sales": 30150,
   "cash": 9950,
   "card": 9650,
   "gateway": 4520,
   "delivery": 6030,
   "followStatus": "مطابقة — لا يوجد فرق",
   "note": "بيانات تجريبية SAMPLE"
  },
  {
   "id": "D08",
   "date": "2026-12-03",
   "branch": "فرع ب",
   "sales": 22600,
   "cash": 8360,
   "card": 6550,
   "gateway": 3160,
   "delivery": 4435,
   "followStatus": "تمت التسوية في اليوم التالي",
   "note": "فرق نقدي تجريبي SAMPLE للمتابعة"
  },
  {
   "id": "D09",
   "date": "2026-12-03",
   "branch": "فرع ج",
   "sales": 15100,
   "cash": 6040,
   "card": 4080,
   "gateway": 1960,
   "delivery": 3020,
   "followStatus": "مطابقة — لا يوجد فرق",
   "note": "بيانات تجريبية SAMPLE"
  },
  {
   "id": "D10",
   "date": "2026-12-04",
   "branch": "فرع أ",
   "sales": 34200,
   "cash": 11800,
   "card": 10430,
   "gateway": 5130,
   "delivery": 6840,
   "followStatus": "مطابقة — لا يوجد فرق",
   "note": "بيانات تجريبية SAMPLE"
  },
  {
   "id": "D11",
   "date": "2026-12-04",
   "branch": "فرع ب",
   "sales": 21900,
   "cash": 8430,
   "card": 6020,
   "gateway": 3070,
   "delivery": 4380,
   "followStatus": "مطابقة — لا يوجد فرق",
   "note": "بيانات تجريبية SAMPLE"
  },
  {
   "id": "D12",
   "date": "2026-12-04",
   "branch": "فرع ج",
   "sales": 14650,
   "cash": 6080,
   "card": 3740,
   "gateway": 1900,
   "delivery": 2990,
   "followStatus": "قيد المتابعة — اليوم التالي",
   "note": "فرق نقدي تجريبي SAMPLE للمتابعة"
  },
  {
   "id": "D13",
   "date": "2026-12-05",
   "branch": "فرع أ",
   "sales": 36900,
   "cash": 12360,
   "card": 11620,
   "gateway": 5540,
   "delivery": 7500,
   "followStatus": "تمت التسوية في اليوم التالي",
   "note": "فرق نقدي تجريبي SAMPLE للمتابعة"
  },
  {
   "id": "D14",
   "date": "2026-12-05",
   "branch": "فرع ب",
   "sales": 24150,
   "cash": 9060,
   "card": 6880,
   "gateway": 3380,
   "delivery": 4830,
   "followStatus": "مطابقة — لا يوجد فرق",
   "note": "بيانات تجريبية SAMPLE"
  },
  {
   "id": "D15",
   "date": "2026-12-05",
   "branch": "فرع ج",
   "sales": 16300,
   "cash": 6600,
   "card": 4320,
   "gateway": 2120,
   "delivery": 3260,
   "followStatus": "مطابقة — لا يوجد فرق",
   "note": "بيانات تجريبية SAMPLE"
  },
  {
   "id": "D16",
   "date": "2026-12-06",
   "branch": "فرع أ",
   "sales": 35400,
   "cash": 12390,
   "card": 10620,
   "gateway": 5310,
   "delivery": 7080,
   "followStatus": "مطابقة — لا يوجد فرق",
   "note": "بيانات تجريبية SAMPLE"
  },
  {
   "id": "D17",
   "date": "2026-12-06",
   "branch": "فرع ب",
   "sales": 23300,
   "cash": 9090,
   "card": 6290,
   "gateway": 3260,
   "delivery": 4420,
   "followStatus": "قيد المتابعة — اليوم التالي",
   "note": "فرق نقدي تجريبي SAMPLE للمتابعة"
  },
  {
   "id": "D18",
   "date": "2026-12-06",
   "branch": "فرع ج",
   "sales": 15750,
   "cash": 6620,
   "card": 3940,
   "gateway": 2050,
   "delivery": 3140,
   "followStatus": "مطابقة — لا يوجد فرق",
   "note": "بيانات تجريبية SAMPLE"
  }
 ],
 "expenses": [
  {
   "id": "E01",
   "date": "2026-12-06",
   "branch": "فرع أ",
   "category": "تكلفة طعام ومشروبات",
   "amount": 71900,
   "note": "تكلفة فترة تجريبية SAMPLE"
  },
  {
   "id": "E02",
   "date": "2026-12-06",
   "branch": "فرع ب",
   "category": "تكلفة طعام ومشروبات",
   "amount": 48300,
   "note": "تكلفة فترة تجريبية SAMPLE"
  },
  {
   "id": "E03",
   "date": "2026-12-06",
   "branch": "فرع ج",
   "category": "تكلفة طعام ومشروبات",
   "amount": 32400,
   "note": "تكلفة فترة تجريبية SAMPLE"
  },
  {
   "id": "E04",
   "date": "2026-12-06",
   "branch": "فرع أ",
   "category": "أجور ورواتب",
   "amount": 55900,
   "note": "أجور فترة تجريبية SAMPLE"
  },
  {
   "id": "E05",
   "date": "2026-12-06",
   "branch": "فرع ب",
   "category": "أجور ورواتب",
   "amount": 37600,
   "note": "أجور فترة تجريبية SAMPLE"
  },
  {
   "id": "E06",
   "date": "2026-12-06",
   "branch": "فرع ج",
   "category": "أجور ورواتب",
   "amount": 25200,
   "note": "أجور فترة تجريبية SAMPLE"
  },
  {
   "id": "E07",
   "date": "2026-12-01",
   "branch": "فرع أ",
   "category": "إيجار (حصة الفترة)",
   "amount": 12000,
   "note": "حصة فترة تجريبية SAMPLE"
  },
  {
   "id": "E08",
   "date": "2026-12-01",
   "branch": "فرع ب",
   "category": "إيجار (حصة الفترة)",
   "amount": 9000,
   "note": "حصة فترة تجريبية SAMPLE"
  },
  {
   "id": "E09",
   "date": "2026-12-01",
   "branch": "فرع ج",
   "category": "إيجار (حصة الفترة)",
   "amount": 6500,
   "note": "حصة فترة تجريبية SAMPLE"
  },
  {
   "id": "E10",
   "date": "2026-12-05",
   "branch": "فرع أ",
   "category": "مرافق",
   "amount": 3800,
   "note": "مرافق تجريبية SAMPLE"
  },
  {
   "id": "E11",
   "date": "2026-12-04",
   "branch": "فرع ب",
   "category": "صيانة",
   "amount": 2100,
   "note": "صيانة تجريبية SAMPLE"
  },
  {
   "id": "E12",
   "date": "2026-12-03",
   "branch": "فرع ج",
   "category": "تسويق",
   "amount": 1600,
   "note": "تسويق تجريبي SAMPLE"
  }
 ],
 "settings": {
  "gatewayPct": 2.5,
  "deliveryPct": 15
 }
}''')
BRANCHES = ["فرع أ", "فرع ب", "فرع ج"]
CATEGORIES = ["تكلفة طعام ومشروبات", "أجور ورواتب", "إيجار (حصة الفترة)",
              "مرافق", "صيانة", "تسويق", "مصروفات أخرى"]
STATUSES = ["مطابقة — لا يوجد فرق", "مفتوح — بانتظار التسوية",
            "قيد المتابعة — اليوم التالي", "تمت التسوية",
            "تمت التسوية في اليوم التالي"]
VERSION = "v3 real-use 2026-12-27"

CHARCOAL = "221B15"; COPPER = "C47B3A"; CREAM = "F6EAD9"
YELLOW = PatternFill("solid", fgColor="FFF3B0")   # input
BLUE = PatternFill("solid", fgColor="D6EAF8")     # formula
HEAD_FILL = PatternFill("solid", fgColor=CHARCOAL)
HEAD_FONT = Font(name="Calibri", size=12, bold=True, color=CREAM)
TITLE_FONT = Font(name="Calibri", size=18, bold=True, color=CHARCOAL)
SUB_FONT = Font(name="Calibri", size=12, color="5A4632")
BOLD = Font(name="Calibri", size=12, bold=True)
NORMAL = Font(name="Calibri", size=12)
THIN = Side(style="thin", color="C9B79C")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
MONEY = '#,##0.00'
PCT = '0.00%'
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
RIGHT = Alignment(horizontal="right", vertical="center", wrap_text=True)

DAILY_FIRST, DAILY_LAST = 5, 64      # 18 seed rows + spare capacity
EXP_FIRST, EXP_LAST = 5, 44          # 12 seed rows + spare capacity


def style_header(ws, row, cols):
    for c in range(1, cols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HEAD_FILL; cell.font = HEAD_FONT
        cell.alignment = CENTER; cell.border = BORDER
    ws.row_dimensions[row].height = 34


def title_block(ws, title, subtitle, width_cols):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=width_cols)
    c = ws.cell(row=1, column=1, value=title); c.font = TITLE_FONT; c.alignment = RIGHT
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=width_cols)
    c = ws.cell(row=2, column=1, value=subtitle); c.font = SUB_FONT; c.alignment = RIGHT
    ws.row_dimensions[1].height = 30


def setup_sheet(ws, title, landscape=True):
    ws.sheet_view.rightToLeft = True
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = "1:4"
    ws.oddHeader.center.text = f"{title} — SAMPLE"
    ws.oddFooter.center.text = "Ahmed Ezzat Ahmed — Portfolio SAMPLE — Page &P of &N"
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def widths(ws, spec):
    for col, w in spec.items():
        ws.column_dimensions[col].width = w


def build(output: Path) -> Path:
    wb = Workbook()

    # ---------------- شرح ----------------
    ws = wb.active; ws.title = "شرح"
    setup_sheet(ws, "شرح", landscape=False)
    widths(ws, {"A": 28, "B": 95})
    title_block(ws, "نظام مالية المطاعم متعددة الفروع — v3 للاستخدام الفعلي",
                "من تصميم محاسب (Ahmed Ezzat Ahmed) — v3 real-use 2026-12-27. البيانات المزروعة خيالية SAMPLE ومُعلَّمة؛ امسح الخلايا الصفراء للبدء ببياناتك الفعلية.", 2)
    rows = [
        ("الهدف", "تسوية المبيعات والتحصيل اليومية (نقدي/بطاقات/بوابة دفع/توصيل)، عمولات بافتراضات قابلة للتعديل، سجل فروق نقدية بمتابعة اليوم التالي، مصروفات، وP&L لكل فرع ومجمّع مع Prime Cost."),
        ("الأصفر = إدخال", "اكتب فقط في الخلايا الصفراء. الأزرق = معادلات حية، لا تكتب فوقه."),
        ("إعدادات", "نسب عمولة بوابة الدفع والتوصيل افتراضات SAMPLE قابلة للتعديل — ليست أسعارًا مؤكدة لأي جهة."),
        ("تسوية يومية", "صف لكل فرع/يوم. الفرق = المبيعات − إجمالي التحصيل (موجب = نقص، سالب = زيادة)."),
        ("مصروفات", "تكلفة الطعام والأجور تدخل Prime Cost، والباقي مصروفات تشغيل أخرى."),
        ("P&L فروع", "إيراد وتكاليف وعمولات وصافي تقديري لكل فرع والإجمالي، بمعادلات SUMIFS حية."),
        ("فحوصات", "كل فحص يجب أن يساوي 0.00 قبل اعتماد أي رقم."),
        ("حدود النموذج", "ليس نظام تشغيل مطاعم، ولا يغني عن نظام محاسبي كامل أو مكتب ضرائب. لا ماكرو ولا روابط خارجية."),
        ("بداية شهر جديد", "انسخ الملف، امسح الصفوف الصفراء فقط، وابدأ من جديد — المعادلات جاهزة في الصفوف الاحتياطية."),
        ("البدء فارغًا (v2)", "امسح صفوف SAMPLE الصفراء في التسوية اليومية والمصروفات، سمِّ الفروع في إعدادات، وعدّل نسب العمولات حسب اتفاقك — تبقى كل المعادلات والفحوصات حية."),
        ("حالات الفرق (v2)", "مفتوح — بانتظار التسوية / قيد المتابعة — اليوم التالي = فرق مفتوح؛ تمت التسوية = أُغلق بعد التعويض أو التفسير."),
        ("دليل الاستخدام", "شيت «دليل الاستخدام» يشرح سير العمل اليومي والشهري خطوة بخطوة، وشيت «تقرير شهري» جاهز للطباعة مع ترتيب الفروع."),
        ("رقابة v3", "شيتات ائتمان مورد منتظر واسعار مكونات واغلاق فرع ويوم بمعادلات حية: مطالبة مرتبطة بفاتورة وتسليم، تنبيه سعر بحد قابل للتعديل واثر شهري، واغلاق لا يكتمل الا بكل البنود وتوقيع كاشير ومدير."),
        ("النسخ الاحتياطي", "احتفظ بنسخة من الملف قبل مسح أي شهر. نسخة الويب توفر أيضًا نسخة JSON احتياطية واستعادة متحققًا منها."),
    ]
    r = 4
    for k, v in rows:
        a = ws.cell(row=r, column=1, value=k); a.font = BOLD; a.alignment = RIGHT; a.border = BORDER
        b = ws.cell(row=r, column=2, value=v); b.font = NORMAL; b.alignment = RIGHT; b.border = BORDER
        ws.row_dimensions[r].height = 42; r += 1

    # ---------------- إعدادات ----------------
    ws = wb.create_sheet("إعدادات")
    setup_sheet(ws, "إعدادات", landscape=False)
    widths(ws, {"A": 42, "B": 22, "C": 60})
    title_block(ws, "الإعدادات والافتراضات — SAMPLE",
                "عدّل الخلايا الصفراء فقط. النسب افتراضات عرض قابلة للتعديل.", 3)
    headers = ["البند", "القيمة", "ملاحظة"]
    for i, h in enumerate(headers, 1):
        ws.cell(row=4, column=i, value=h)
    style_header(ws, 4, 3)
    settings_rows = [
        ("عمولة بوابة الدفع %", SEED["settings"]["gatewayPct"] / 100, PCT,
         "افتراض SAMPLE — عدّله حسب اتفاقك الفعلي"),
        ("عمولة التوصيل %", SEED["settings"]["deliveryPct"] / 100, PCT,
         "افتراض SAMPLE — عدّله حسب اتفاقك الفعلي"),
        ("حد تنبيه تغير سعر المكون %", 0.10, PCT,
         "تنبيه عند تغير سعر مكون بهذه النسبة او اكثر"),
        ("الشهر (نص للعرض)", "2026-12", "@", "شهر بيانات SAMPLE"),
        ("العملة", "ج.م (EGP)", "@", "كل المبالغ بالجنيه المصري"),
    ]
    for i, (label, val, fmt, note) in enumerate(settings_rows):
        r = 5 + i
        a = ws.cell(row=r, column=1, value=label); a.font = BOLD; a.alignment = RIGHT; a.border = BORDER
        b = ws.cell(row=r, column=2, value=val); b.fill = YELLOW; b.number_format = fmt
        b.font = NORMAL; b.alignment = CENTER; b.border = BORDER
        c = ws.cell(row=r, column=3, value=note); c.font = NORMAL; c.alignment = RIGHT; c.border = BORDER
    # named references used below: gateway% = إعدادات!$B$5, delivery% = إعدادات!$B$6
    r = 11
    ws.cell(row=r, column=1, value="الفروع (أسماء عامة SAMPLE)").font = BOLD
    for i, bname in enumerate(BRANCHES):
        c = ws.cell(row=r + 1 + i, column=1, value=bname)
        c.fill = YELLOW; c.font = NORMAL; c.alignment = RIGHT; c.border = BORDER

    # ---------------- تسوية يومية ----------------
    ws = wb.create_sheet("تسوية يومية")
    setup_sheet(ws, "تسوية يومية")
    widths(ws, {"A": 14, "B": 12, "C": 15, "D": 14, "E": 14, "F": 14, "G": 14,
                "H": 16, "I": 14, "J": 30, "K": 34})
    title_block(ws, "التسوية اليومية: المبيعات مقابل التحصيل — SAMPLE",
                "أصفر = إدخال، أزرق = معادلة. الفرق = المبيعات − التحصيل (موجب نقص / سالب زيادة).", 11)
    headers = ["التاريخ", "الفرع", "المبيعات", "نقدي", "بطاقات", "بوابة دفع", "توصيل",
               "إجمالي التحصيل", "الفرق", "حالة متابعة الفرق", "ملاحظة"]
    for i, h in enumerate(headers, 1):
        ws.cell(row=4, column=i, value=h)
    style_header(ws, 4, len(headers))
    for r in range(DAILY_FIRST, DAILY_LAST + 1):
        seed = SEED["daily"][r - DAILY_FIRST] if r - DAILY_FIRST < len(SEED["daily"]) else None
        vals = {}
        if seed:
            y, m, d = map(int, seed["date"].split("-"))
            vals = {1: date(y, m, d), 2: seed["branch"], 3: seed["sales"], 4: seed["cash"],
                    5: seed["card"], 6: seed["gateway"], 7: seed["delivery"],
                    10: seed["followStatus"], 11: seed["note"]}
        for col in range(1, 12):
            cell = ws.cell(row=r, column=col)
            cell.font = NORMAL; cell.border = BORDER; cell.alignment = CENTER
            if col in (8, 9):
                cell.fill = BLUE; cell.number_format = MONEY
                cell.value = (f'=IF($C{r}="","",SUM($D{r}:$G{r}))' if col == 8
                              else f'=IF($C{r}="","",$C{r}-$H{r})')
            else:
                cell.fill = YELLOW
                if col in vals:
                    cell.value = vals[col]
                if col == 1:
                    cell.number_format = "yyyy-mm-dd"
                if 3 <= col <= 7:
                    cell.number_format = MONEY
                if col in (10, 11):
                    cell.alignment = RIGHT
    tot = DAILY_LAST + 1
    ws.cell(row=tot, column=1, value="الإجمالي").font = BOLD
    ws.merge_cells(start_row=tot, start_column=1, end_row=tot, end_column=2)
    for col in range(3, 10):
        letter = get_column_letter(col)
        c = ws.cell(row=tot, column=col,
                    value=f"=SUM({letter}{DAILY_FIRST}:{letter}{DAILY_LAST})")
        c.fill = BLUE; c.font = BOLD; c.number_format = MONEY; c.border = BORDER; c.alignment = CENTER
    dv_branch = DataValidation(type="list", formula1='"' + ",".join(BRANCHES) + '"',
                               allow_blank=True, showDropDown=False)
    dv_status = DataValidation(type="list", formula1='"' + ",".join(STATUSES) + '"',
                               allow_blank=True, showDropDown=False)
    ws.add_data_validation(dv_branch); ws.add_data_validation(dv_status)
    dv_branch.add(f"B{DAILY_FIRST}:B{DAILY_LAST}")
    dv_status.add(f"J{DAILY_FIRST}:J{DAILY_LAST}")
    ws.conditional_formatting.add(f"I{DAILY_FIRST}:I{DAILY_LAST}",
        CellIsRule(operator="notEqual", formula=["0"],
                   font=Font(color="9C2B12", bold=True),
                   fill=PatternFill("solid", fgColor="FDE8E0")))
    ws.freeze_panes = "C5"
    ws.auto_filter.ref = f"A4:K{DAILY_LAST}"
    ws.print_area = f"A1:K{tot}"

    # ---------------- مصروفات ----------------
    ws = wb.create_sheet("مصروفات")
    setup_sheet(ws, "مصروفات")
    widths(ws, {"A": 14, "B": 12, "C": 30, "D": 16, "E": 44})
    title_block(ws, "المصروفات حسب الفرع والتصنيف — SAMPLE",
                "أصفر = إدخال. الطعام والأجور = Prime Cost، والباقي مصروفات تشغيل أخرى.", 5)
    headers = ["التاريخ", "الفرع", "التصنيف", "المبلغ ج.م", "ملاحظة"]
    for i, h in enumerate(headers, 1):
        ws.cell(row=4, column=i, value=h)
    style_header(ws, 4, len(headers))
    for r in range(EXP_FIRST, EXP_LAST + 1):
        seed = SEED["expenses"][r - EXP_FIRST] if r - EXP_FIRST < len(SEED["expenses"]) else None
        vals = {}
        if seed:
            y, m, d = map(int, seed["date"].split("-"))
            vals = {1: date(y, m, d), 2: seed["branch"], 3: seed["category"],
                    4: seed["amount"], 5: seed["note"]}
        for col in range(1, 6):
            cell = ws.cell(row=r, column=col)
            cell.fill = YELLOW; cell.font = NORMAL; cell.border = BORDER; cell.alignment = CENTER
            if col in vals:
                cell.value = vals[col]
            if col == 1:
                cell.number_format = "yyyy-mm-dd"
            if col == 4:
                cell.number_format = MONEY
            if col in (3, 5):
                cell.alignment = RIGHT
    tot = EXP_LAST + 1
    ws.merge_cells(start_row=tot, start_column=1, end_row=tot, end_column=3)
    ws.cell(row=tot, column=1, value="إجمالي المصروفات").font = BOLD
    c = ws.cell(row=tot, column=4, value=f"=SUM(D{EXP_FIRST}:D{EXP_LAST})")
    c.fill = BLUE; c.font = BOLD; c.number_format = MONEY; c.border = BORDER; c.alignment = CENTER
    dv_b2 = DataValidation(type="list", formula1='"' + ",".join(BRANCHES) + '"',
                           allow_blank=True, showDropDown=False)
    dv_cat = DataValidation(type="list", formula1='"' + ",".join(CATEGORIES) + '"',
                            allow_blank=True, showDropDown=False)
    ws.add_data_validation(dv_b2); ws.add_data_validation(dv_cat)
    dv_b2.add(f"B{EXP_FIRST}:B{EXP_LAST}")
    dv_cat.add(f"C{EXP_FIRST}:C{EXP_LAST}")
    ws.freeze_panes = "A5"
    ws.auto_filter.ref = f"A4:E{EXP_LAST}"
    ws.print_area = f"A1:E{tot}"

    # ---------------- P&L فروع ----------------
    ws = wb.create_sheet("P&L فروع")
    setup_sheet(ws, "P&L فروع")
    widths(ws, {"A": 38, "B": 20, "C": 20, "D": 20, "E": 22})
    title_block(ws, "P&L الشهري لكل فرع + المجمّع — SAMPLE",
                "كل الخلايا الرقمية معادلات حية (SUMIFS) من التسوية اليومية والمصروفات والإعدادات.", 5)
    headers = ["البند (ج.م)"] + BRANCHES + ["الإجمالي المجمّع"]
    for i, h in enumerate(headers, 1):
        ws.cell(row=4, column=i, value=h)
    style_header(ws, 4, 5)
    D = f"'تسوية يومية'"; E = f"'مصروفات'"
    # row -> (label, formula template with {col} header ref, format, bold)
    pnl_rows = [
        ("الإيراد (المبيعات)",
         f"=SUMIFS({D}!$C${DAILY_FIRST}:$C${DAILY_LAST},{D}!$B${DAILY_FIRST}:$B${DAILY_LAST},{{col}}$4)", MONEY, False),
        ("إجمالي التحصيل",
         f"=SUMIFS({D}!$H${DAILY_FIRST}:$H${DAILY_LAST},{D}!$B${DAILY_FIRST}:$B${DAILY_LAST},{{col}}$4)", MONEY, False),
        ("فرق التحصيل (إيراد − تحصيل)", "={col}5-{col}6", MONEY, False),
        ("تكلفة الطعام والمشروبات",
         f"=SUMIFS({E}!$D${EXP_FIRST}:$D${EXP_LAST},{E}!$B${EXP_FIRST}:$B${EXP_LAST},{{col}}$4,{E}!$C${EXP_FIRST}:$C${EXP_LAST},\"تكلفة طعام ومشروبات\")", MONEY, False),
        ("الأجور والرواتب",
         f"=SUMIFS({E}!$D${EXP_FIRST}:$D${EXP_LAST},{E}!$B${EXP_FIRST}:$B${EXP_LAST},{{col}}$4,{E}!$C${EXP_FIRST}:$C${EXP_LAST},\"أجور ورواتب\")", MONEY, False),
        ("Prime Cost (طعام + أجور)", "={col}8+{col}9", MONEY, True),
        ("Prime Cost % من الإيراد", '=IF({col}5=0,0,{col}10/{col}5)', PCT, False),
        ("عمولة بوابة الدفع",
         f"=SUMIFS({D}!$F${DAILY_FIRST}:$F${DAILY_LAST},{D}!$B${DAILY_FIRST}:$B${DAILY_LAST},{{col}}$4)*'إعدادات'!$B$5", MONEY, False),
        ("عمولة التوصيل",
         f"=SUMIFS({D}!$G${DAILY_FIRST}:$G${DAILY_LAST},{D}!$B${DAILY_FIRST}:$B${DAILY_LAST},{{col}}$4)*'إعدادات'!$B$6", MONEY, False),
        ("إجمالي العمولات", "={col}12+{col}13", MONEY, False),
        ("إجمالي المصروفات",
         f"=SUMIFS({E}!$D${EXP_FIRST}:$D${EXP_LAST},{E}!$B${EXP_FIRST}:$B${EXP_LAST},{{col}}$4)", MONEY, False),
        ("مصروفات تشغيل أخرى", "={col}15-{col}8-{col}9", MONEY, False),
        ("صافي الربح التقديري", "={col}5-{col}8-{col}9-{col}14-{col}16", MONEY, True),
        ("هامش صافي الربح %", '=IF({col}5=0,0,{col}17/{col}5)', PCT, False),
    ]
    for i, (label, template, fmt, bold) in enumerate(pnl_rows):
        r = 5 + i
        a = ws.cell(row=r, column=1, value=label)
        a.font = BOLD if bold else NORMAL; a.alignment = RIGHT; a.border = BORDER
        for col_idx in range(2, 6):
            letter = get_column_letter(col_idx)
            cell = ws.cell(row=r, column=col_idx)
            cell.fill = BLUE; cell.number_format = fmt; cell.border = BORDER
            cell.alignment = CENTER; cell.font = BOLD if bold else NORMAL
            if col_idx < 5:
                cell.value = template.format(col=letter)
            else:  # combined = sum of branches (percentages recomputed)
                if fmt == PCT:
                    src = 10 if r == 11 else 17
                    cell.value = f"=IF(E5=0,0,E{src}/E5)"
                else:
                    cell.value = f"=SUM(B{r}:D{r})"
    ws.freeze_panes = "B5"
    ws.print_area = "A1:E18"

    # ---------------- لوحة المؤشرات ----------------
    ws = wb.create_sheet("لوحة المؤشرات")
    setup_sheet(ws, "لوحة المؤشرات")
    widths(ws, {"A": 38, "B": 22, "C": 22, "D": 22, "E": 24})
    title_block(ws, "لوحة المؤشرات — SAMPLE",
                "مؤشرات حية من شيت P&L فروع. عدّل الإدخال في التسوية/المصروفات/الإعدادات وتتحدث اللوحة.", 5)
    kpis = [
        ("إجمالي المبيعات ج.م", "='P&L فروع'!E5", MONEY),
        ("إجمالي التحصيل ج.م", "='P&L فروع'!E6", MONEY),
        ("فرق التحصيل ج.م", "='P&L فروع'!E7", MONEY),
        ("إجمالي العمولات ج.م", "='P&L فروع'!E14", MONEY),
        ("Prime Cost %", "='P&L فروع'!E11", PCT),
        ("صافي الربح التقديري ج.م", "='P&L فروع'!E17", MONEY),
        ("هامش صافي الربح %", "='P&L فروع'!E18", PCT),
        ("عدد صفوف التسوية", f"=COUNTA('تسوية يومية'!C{DAILY_FIRST}:C{DAILY_LAST})", '0'),
        ("عدد الفروق المفتوحة (قيد المتابعة)",
         f"=COUNTIF('تسوية يومية'!J{DAILY_FIRST}:J{DAILY_LAST},\"قيد المتابعة*\")", '0'),
    ]
    for i, h in enumerate(["المؤشر", "القيمة"], 1):
        ws.cell(row=4, column=i, value=h)
    style_header(ws, 4, 2)
    for i, (label, formula, fmt) in enumerate(kpis):
        r = 5 + i
        a = ws.cell(row=r, column=1, value=label); a.font = BOLD; a.alignment = RIGHT; a.border = BORDER
        b = ws.cell(row=r, column=2, value=formula); b.fill = BLUE; b.number_format = fmt
        b.font = Font(name="Calibri", size=14, bold=True); b.alignment = CENTER; b.border = BORDER
    # branch revenue table + chart
    cr = 5 + len(kpis) + 1
    ws.cell(row=cr, column=1, value="إيراد كل فرع ج.م").font = BOLD
    for i, bname in enumerate(BRANCHES):
        r = cr + 1 + i
        ws.cell(row=r, column=1, value=bname).font = NORMAL
        letter = get_column_letter(2 + i)
        c = ws.cell(row=r, column=2, value=f"='P&L فروع'!{letter}5")
        c.fill = BLUE; c.number_format = MONEY; c.alignment = CENTER; c.border = BORDER
    chart = BarChart(); chart.type = "col"; chart.style = 10
    chart.title = "إيراد الفروع — SAMPLE (ج.م)"
    chart.y_axis.title = "ج.م"; chart.x_axis.title = "الفرع"
    chart.legend = None; chart.height = 7.5; chart.width = 13
    data = Reference(ws, min_col=2, min_row=cr, max_row=cr + 3)
    cats = Reference(ws, min_col=1, min_row=cr + 1, max_row=cr + 3)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    ws.add_chart(chart, f"D{cr}")
    ws.print_area = f"A1:E{cr + 20}"

    # ---------------- فحوصات ----------------
    ws = wb.create_sheet("فحوصات")
    setup_sheet(ws, "فحوصات", landscape=False)
    widths(ws, {"A": 58, "B": 20, "C": 22})
    title_block(ws, "الفحوصات الصفرية — SAMPLE",
                "كل قيمة يجب أن تساوي 0.00. أي قيمة غير صفرية تعني مراجعة قبل اعتماد الأرقام.", 3)
    for i, h in enumerate(["الفحص", "القيمة", "الحالة"], 1):
        ws.cell(row=4, column=i, value=h)
    style_header(ws, 4, 3)
    checks = [
        ("المبيعات − التحصيل − الفرق (مجموع الصفوف)",
         f"=SUM('تسوية يومية'!C{DAILY_FIRST}:C{DAILY_LAST})"
         f"-SUM('تسوية يومية'!H{DAILY_FIRST}:H{DAILY_LAST})"
         f"-SUM('تسوية يومية'!I{DAILY_FIRST}:I{DAILY_LAST})"),
        ("مجموع إيرادات الفروع − الإيراد الإجمالي",
         "=SUM('P&L فروع'!B5:D5)-'P&L فروع'!E5"),
        ("صافي P&L − إعادة حسابه من مكوناته",
         "='P&L فروع'!E17-('P&L فروع'!E5-'P&L فروع'!E8-'P&L فروع'!E9"
         "-'P&L فروع'!E14-'P&L فروع'!E16)"),
        ("مجموع وسائل التحصيل − إجمالي التحصيل",
         f"=SUM('تسوية يومية'!D{DAILY_FIRST}:G{DAILY_LAST})"
         f"-SUM('تسوية يومية'!H{DAILY_FIRST}:H{DAILY_LAST})"),
        ("(طعام + أجور + أخرى) − إجمالي المصروفات",
         "='P&L فروع'!E8+'P&L فروع'!E9+'P&L فروع'!E16-'P&L فروع'!E15"),
        ("إجمالي مصروفات الشيت − إجمالي P&L",
         f"=SUM('مصروفات'!D{EXP_FIRST}:D{EXP_LAST})-'P&L فروع'!E15"),
    ]
    for i, (label, formula) in enumerate(checks):
        r = 5 + i
        a = ws.cell(row=r, column=1, value=label); a.font = NORMAL; a.alignment = RIGHT; a.border = BORDER
        b = ws.cell(row=r, column=2, value=formula); b.fill = BLUE; b.number_format = MONEY
        b.font = BOLD; b.alignment = CENTER; b.border = BORDER
        c = ws.cell(row=r, column=3, value=f'=IF(ABS(B{r})<0.01,"✓ صفر — سليم","⚠ راجع")')
        c.fill = BLUE; c.font = BOLD; c.alignment = CENTER; c.border = BORDER
    ws.conditional_formatting.add(f"B5:B{4 + len(checks)}",
        CellIsRule(operator="notBetween", formula=["-0.01", "0.01"],
                   font=Font(color="9C2B12", bold=True),
                   fill=PatternFill("solid", fgColor="FDE8E0")))
    ws.freeze_panes = "A5"
    ws.print_area = f"A1:C{4 + len(checks)}"

    # ---------------- دليل الاستخدام (v2) ----------------
    ws = wb.create_sheet("دليل الاستخدام")
    setup_sheet(ws, "دليل الاستخدام", landscape=False)
    widths(ws, {"A": 30, "B": 95})
    title_block(ws, "دليل الاستخدام — سير العمل الحقيقي (v3)",
                "خطوات عملية يومية وشهرية. الأصفر = إدخال، الأزرق = معادلة لا تكتب فوقه.", 2)
    guide_rows = [
        ("١) الإعداد مرة واحدة", "امسح صفوف SAMPLE الصفراء، سمِّ الفروع في شيت إعدادات، وعدّل نسب عمولات بوابة الدفع والتوصيل حسب اتفاقك الفعلي."),
        ("٢) كل يوم لكل فرع", "صف واحد في التسوية اليومية: المبيعات ثم التحصيل بكل وسيلة (نقدي/بطاقات/بوابة دفع/توصيل). الفرق = المبيعات − التحصيل."),
        ("٣) فرق مفتوح", "إن وُجد فرق اترك حالته «مفتوح — بانتظار التسوية» مع ملاحظة واضحة عن المسؤول والسبب المحتمل."),
        ("٤) اليوم التالي", "راجع الفروق المفتوحة الأقدم أولًا؛ عند التعويض/التحصيل/التفسير غيّر الحالة إلى «تمت التسوية»."),
        ("٥) المصروفات", "سجّل بالفرع والتصنيف؛ الطعام والأجور في Prime Cost، والإيجار بحصة الفترة فقط."),
        ("٦) نهاية الشهر", "راجع P&L الفروع والتقرير الشهري وترتيب الفروع، وتأكد أن الفحوصات الصفرية كلها 0.00، ثم اطبع التقرير واحفظ نسخة احتياطية."),
        ("٧) رقابة v3", "سجل مطالبة المورد يوم الاستلام واربطها بفاتورة وتسليم، حدث اسعار اعلى المكونات اسبوعيا وراجع التنبيه والاثر الشهري، واقفل كل فرع ويوم بكل البنود وتوقيع كاشير ومدير ومرجع ايداع."),
        ("حدود صريحة", "أداة تسوية وتقارير تقديرية؛ ليست نظام تشغيل مطاعم ولا بديلًا عن نظام محاسبي كامل أو مكتب ضرائب."),
    ]
    r = 4
    for k, v in guide_rows:
        a = ws.cell(row=r, column=1, value=k); a.font = BOLD; a.alignment = RIGHT; a.border = BORDER
        b = ws.cell(row=r, column=2, value=v); b.font = NORMAL; b.alignment = RIGHT; b.border = BORDER
        ws.row_dimensions[r].height = 46; r += 1
    ws.print_area = f"A1:B{r - 1}"

    # ---------------- تقرير شهري (v2) ----------------
    ws = wb.create_sheet("تقرير شهري")
    setup_sheet(ws, "تقرير شهري")
    widths(ws, {"A": 34, "B": 20, "C": 20, "D": 20, "E": 22})
    title_block(ws, "التقرير الشهري — جاهز للطباعة (v3)",
                "كل القيم معادلات حية من P&L فروع والتسوية اليومية. الصافي تقديري.", 5)
    for i, h in enumerate(["المؤشر"] + BRANCHES + ["الإجمالي المجمّع"], 1):
        ws.cell(row=4, column=i, value=h)
    style_header(ws, 4, 5)
    report_rows = [
        ("الإيراد (المبيعات) ج.م", 5, MONEY), ("إجمالي التحصيل ج.م", 6, MONEY),
        ("فرق التحصيل ج.م", 7, MONEY), ("Prime Cost ج.م", 10, MONEY),
        ("Prime Cost %", 11, PCT), ("إجمالي العمولات ج.م", 14, MONEY),
        ("مصروفات تشغيل أخرى ج.م", 16, MONEY),
        ("صافي الربح التقديري ج.م", 17, MONEY), ("هامش صافي الربح %", 18, PCT),
    ]
    for i, (label, src, fmt) in enumerate(report_rows):
        r = 5 + i
        a = ws.cell(row=r, column=1, value=label)
        a.font = BOLD if "صافي" in label else NORMAL; a.alignment = RIGHT; a.border = BORDER
        for col_idx in range(2, 6):
            letter = get_column_letter(col_idx)
            c = ws.cell(row=r, column=col_idx, value=f"='P&L فروع'!{letter}{src}")
            c.fill = BLUE; c.number_format = fmt; c.alignment = CENTER; c.border = BORDER
    r = 5 + len(report_rows) + 1
    ws.cell(row=r, column=1, value="ترتيب الفروع بهامش صافي الربح (1 = الأعلى)").font = BOLD
    for i, bname in enumerate(BRANCHES):
        letter = get_column_letter(2 + i)
        a = ws.cell(row=r + 1 + i, column=1, value=bname); a.font = NORMAL; a.alignment = RIGHT; a.border = BORDER
        c = ws.cell(row=r + 1 + i, column=2,
                    value=f"=IF({letter}5=0,\"—\",RANK('P&L فروع'!{letter}18,'P&L فروع'!$B$18:$D$18))")
        c.fill = BLUE; c.alignment = CENTER; c.border = BORDER
        d = ws.cell(row=r + 1 + i, column=3, value=f"='P&L فروع'!{letter}18")
        d.fill = BLUE; d.number_format = PCT; d.alignment = CENTER; d.border = BORDER
    r2 = r + 1 + len(BRANCHES) + 1
    ws.cell(row=r2, column=1, value="الفروق المفتوحة (مفتوح + قيد المتابعة)").font = BOLD
    c = ws.cell(row=r2, column=2,
                value=f"=COUNTIF('تسوية يومية'!J{DAILY_FIRST}:J{DAILY_LAST},\"مفتوح*\")"
                      f"+COUNTIF('تسوية يومية'!J{DAILY_FIRST}:J{DAILY_LAST},\"قيد المتابعة*\")")
    c.fill = BLUE; c.alignment = CENTER; c.border = BORDER; c.font = BOLD
    ws.cell(row=r2 + 1, column=1, value="مبلغ الفروق المفتوحة ج.م").font = BOLD
    c = ws.cell(row=r2 + 1, column=2,
                value=f"=SUMIF('تسوية يومية'!J{DAILY_FIRST}:J{DAILY_LAST},\"مفتوح*\",'تسوية يومية'!I{DAILY_FIRST}:I{DAILY_LAST})"
                      f"+SUMIF('تسوية يومية'!J{DAILY_FIRST}:J{DAILY_LAST},\"قيد المتابعة*\",'تسوية يومية'!I{DAILY_FIRST}:I{DAILY_LAST})")
    c.fill = BLUE; c.number_format = MONEY; c.alignment = CENTER; c.border = BORDER; c.font = BOLD
    ws.freeze_panes = "B5"
    ws.print_area = f"A1:E{r2 + 1}"


    # ---------------- رقابة v3 ----------------
    credits = [
        ("2026-12-04","فرع أ","مورد خضار SAMPLE","INV-SAMPLE-101","تسليم 2026-12-04","طماطم","نقص تسليم",3,420,0,"","بانتظار رد المورد","مدير الفرع","2026-12-08"),
        ("2026-12-02","فرع ب","مورد لحوم SAMPLE","INV-SAMPLE-88","تسليم 2026-12-02","لحم بقري","سعر اعلى من المتفق",10,35,200,"INV-SAMPLE-95","تم خصمه جزئيا","المحاسب","2026-12-09"),
        ("2026-11-28","فرع ج","مورد البان SAMPLE","INV-SAMPLE-70","تسليم 2026-11-28","جبن","تالف او منتهي",2,650,1300,"INV-SAMPLE-77","تم خصمه بالكامل","مدير الفرع",""),
    ]
    ws = wb.create_sheet("ائتمان مورد")
    setup_sheet(ws, "ائتمان مورد منتظر")
    widths(ws, {c:16 for c in "ABCDEFGHIJKLMNOP"})
    widths(ws, {"C":22,"E":20,"F":18,"M":20})
    title_block(ws, "ائتمان مورد منتظر — v3",
                "القيمة = الكمية × السعر المتفق عليه، والمنتظر = القيمة ناقص المخصوم. بيانات SAMPLE خيالية.", 16)
    heads = ["تاريخ المطالبة","الفرع","المورد","مرجع فاتورة","مرجع تسليم","الصنف","السبب","الكمية","السعر المتفق","القيمة","المخصوم","خصم من فاتورة","الحالة","المسؤول","تاريخ متابعة","المنتظر"]
    for i,h in enumerate(heads,1): ws.cell(row=4,column=i,value=h)
    style_header(ws,4,16)
    for r in range(5,25):
        raw = credits[r-5] if r-5 < len(credits) else [None]*14
        vals = list(raw[:9])+[None]+list(raw[9:])+[None]
        for i,v in enumerate(vals,1):
            c=ws.cell(row=r,column=i,value=v);c.fill=YELLOW;c.font=NORMAL;c.alignment=CENTER;c.border=BORDER
        c=ws.cell(row=r,column=10,value=f'=IF(OR(H{r}="",I{r}=""),"",H{r}*I{r})')
        c.fill=BLUE;c.number_format=MONEY;c.alignment=CENTER;c.border=BORDER
        c=ws.cell(row=r,column=16,value=f'=IF(J{r}="","",MAX(0,J{r}-IF(K{r}="",0,K{r})))')
        c.fill=BLUE;c.number_format=MONEY;c.font=BOLD;c.alignment=CENTER;c.border=BORDER
    ws.cell(row=26,column=1,value="اجمالي المنتظر").font=BOLD
    c=ws.cell(row=26,column=16,value="=SUM(P5:P24)");c.fill=BLUE;c.number_format=MONEY;c.font=BOLD;c.border=BORDER
    ws.freeze_panes="C5";ws.auto_filter.ref="A4:P24";ws.print_area="A1:P26"

    ingredients = [
        ("لحم بقري","كجم","مورد لحوم SAMPLE",320,365,"2026-12-05",180,"الشيف","طلب عروض بديلة ومراجعة سعر الطبق","مفتوح"),
        ("زيت قلي","لتر","مورد جاف SAMPLE",68,72,"2026-12-05",240,"المشتريات","متابعة اسبوعية","مفتوح"),
        ("جبن موتزاريلا","كجم","مورد البان SAMPLE",210,198,"2026-12-04",90,"الشيف","تثبيت طلبية عند السعر الحالي","تمت المراجعة"),
    ]
    ws = wb.create_sheet("اسعار مكونات")
    setup_sheet(ws, "تنبيهات اسعار المكونات")
    widths(ws, {c:17 for c in "ABCDEFGHIJKLM"}); widths(ws, {"A":22,"C":22,"I":34})
    title_block(ws, "تنبيهات اسعار المكونات — v3",
                "حد التنبيه من شيت إعدادات. الاثر الشهري = فرق السعر × الاستهلاك الشهري. بيانات SAMPLE خيالية.", 13)
    heads = ["المكون","الوحدة","المورد","السعر السابق","السعر الحالي","التغير %","استهلاك شهري","اثر شهري","اجراء","حالة","تاريخ تحديث","مسؤول","تنبيه"]
    for i,h in enumerate(heads,1): ws.cell(row=4,column=i,value=h)
    style_header(ws,4,13)
    for r in range(5,25):
        if r-5 < len(ingredients):
            name,unit,sup,prev,curr,dt,qty,owner,action,status = ingredients[r-5]
            vals=[name,unit,sup,prev,curr,None,qty,None,action,status,dt,owner,None]
        else:
            vals=[None]*13
        for i,v in enumerate(vals,1):
            if i in (6,8,13): continue
            c=ws.cell(row=r,column=i,value=v);c.fill=YELLOW;c.font=NORMAL;c.alignment=CENTER;c.border=BORDER
        c=ws.cell(row=r,column=6,value=f'=IF(OR(D{r}="",D{r}=0,E{r}=""),"",(E{r}-D{r})/D{r})')
        c.fill=BLUE;c.number_format=PCT;c.alignment=CENTER;c.border=BORDER
        c=ws.cell(row=r,column=8,value=f'=IF(OR(D{r}="",E{r}="",G{r}=""),"",(E{r}-D{r})*G{r})')
        c.fill=BLUE;c.number_format=MONEY;c.alignment=CENTER;c.border=BORDER
        c=ws.cell(row=r,column=13,value=f'=IF(F{r}="","",IF(AND(ABS(F{r})>=إعدادات!$B$7,J{r}<>"تمت المراجعة"),"تنبيه سعر",""))')
        c.fill=BLUE;c.font=BOLD;c.alignment=CENTER;c.border=BORDER
    ws.cell(row=26,column=1,value="اثر التنبيهات الشهري").font=BOLD
    c=ws.cell(row=26,column=8,value='=SUMIF(M5:M24,"تنبيه سعر",H5:H24)')
    c.fill=BLUE;c.number_format=MONEY;c.font=BOLD;c.border=BORDER
    ws.freeze_panes="C5";ws.auto_filter.ref="A4:M24";ws.print_area="A1:M26"

    check_items = ["تقرير مبيعات","عد نقدية","تسوية بطاقات","بوابة وتوصيل","مصروفات ومرتجعات","فروق ومسؤول","ايداع وتسليم","ملحوظة تسليم"]
    checks_seed = [
        ("2026-12-05","فرع أ",[1,1,1,1,1,1,1,1],"كاشير SAMPLE","مدير SAMPLE","حقيبة SAMPLE-01","لا فرق"),
        ("2026-12-05","فرع ب",[1,1,1,0,1,1,0,0],"كاشير SAMPLE","","","بانتظار كشف التوصيل"),
    ]
    ws = wb.create_sheet("اغلاق يوم")
    setup_sheet(ws, "قائمة اغلاق فرع ويوم")
    widths(ws, {c:15 for c in "ABCDEFGHIJKLMNO"}); widths(ws, {"A":14,"B":12,"O":30})
    title_block(ws, "قائمة اغلاق فرع ويوم — v3",
                "اكتب 1 عند اكتمال البند و0 عند عدم اكتماله. لا يقفل اليوم الا بكل البنود وتوقيع كاشير ومدير. بيانات SAMPLE خيالية.", 15)
    heads = ["التاريخ","الفرع"]+check_items+["اكتمال %","مقفل وموقع","كاشير","مدير","مرجع ايداع وتفسير فرق"]
    for i,h in enumerate(heads,1): ws.cell(row=4,column=i,value=h)
    style_header(ws,4,15)
    for r in range(5,25):
        if r-5 < len(checks_seed):
            dt,br,items,cashier,manager,dep,var = checks_seed[r-5]
            vals=[dt,br]+items+[None,None,cashier,manager,(dep+" — "+var).strip(" —")]
        else:
            vals=[None]*15
        for i,v in enumerate(vals,1):
            if i in (11,12): continue
            c=ws.cell(row=r,column=i,value=v);c.fill=YELLOW;c.font=NORMAL;c.alignment=CENTER;c.border=BORDER
        c=ws.cell(row=r,column=11,value=f'=IF(A{r}="","",SUM(C{r}:J{r})/8)')
        c.fill=BLUE;c.number_format=PCT;c.alignment=CENTER;c.border=BORDER
        c=ws.cell(row=r,column=12,value=f'=IF(A{r}="","",IF(AND(SUM(C{r}:J{r})=8,M{r}<>"",N{r}<>""),"مقفل وموقع","غير مكتمل"))')
        c.fill=BLUE;c.font=BOLD;c.alignment=CENTER;c.border=BORDER
    ws.cell(row=26,column=1,value="اغلاقات غير مكتملة").font=BOLD
    c=ws.cell(row=26,column=12,value='=COUNTIF(L5:L24,"غير مكتمل")')
    c.fill=BLUE;c.font=BOLD;c.border=BORDER;c.alignment=CENTER
    ws.freeze_panes="C5";ws.auto_filter.ref="A4:O24";ws.print_area="A1:O26"

    wb.properties.creator = "Ahmed Ezzat Ahmed"
    wb.properties.title = "Restaurant Multi-Branch Finance ERP — v3 real-use"
    wb.properties.description = ("v3 real-use 2026-12-27: pending supplier credit, ingredient price alerts, branch day checklist, daily sales & collections "
                                 "reconciliation, commissions, cash differences, branch P&L, "
                                 "monthly report and usage guide. Seed data is fictional SAMPLE.")
    wb.active = wb["لوحة المؤشرات"]
    output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output)
    return output


if __name__ == "__main__":
    default = Path(__file__).resolve().parent / "restaurant-multi-branch-finance-erp.xlsx"
    out = Path(sys.argv[1]).expanduser() if len(sys.argv) > 1 else default
    print(f"Written: {build(out)}")
