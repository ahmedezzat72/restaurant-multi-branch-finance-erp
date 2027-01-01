#!/usr/bin/env python3
"""Restaurant Multi-Branch Finance ERP — v6 workbook builder (2027-01-01).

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
   "date": "2026-11-24",
   "branch": "فرع أ",
   "sales": 29500,
   "cash": 10030,
   "card": 8850,
   "gateway": 4420,
   "delivery": 6200,
   "followStatus": "مطابقة — لا يوجد فرق",
   "note": "بيانات تجريبية SAMPLE"
  },
  {
   "id": "D02",
   "date": "2026-11-24",
   "branch": "فرع ب",
   "sales": 25200,
   "cash": 9580,
   "card": 6800,
   "gateway": 3530,
   "delivery": 5290,
   "followStatus": "مطابقة — لا يوجد فرق",
   "note": "بيانات تجريبية SAMPLE"
  },
  {
   "id": "D03",
   "date": "2026-11-24",
   "branch": "فرع ج",
   "sales": 15800,
   "cash": 6360,
   "card": 3880,
   "gateway": 2020,
   "delivery": 3240,
   "followStatus": "تمت التسوية في اليوم التالي",
   "note": "فرق نقدي تجريبي SAMPLE للمتابعة"
  },
  {
   "id": "D04",
   "date": "2026-11-25",
   "branch": "فرع أ",
   "sales": 30200,
   "cash": 10270,
   "card": 9060,
   "gateway": 4530,
   "delivery": 6340,
   "followStatus": "مطابقة — لا يوجد فرق",
   "note": "بيانات تجريبية SAMPLE"
  },
  {
   "id": "D05",
   "date": "2026-11-25",
   "branch": "فرع ب",
   "sales": 24800,
   "cash": 9420,
   "card": 6700,
   "gateway": 3470,
   "delivery": 5210,
   "followStatus": "مطابقة — لا يوجد فرق",
   "note": "بيانات تجريبية SAMPLE"
  },
  {
   "id": "D06",
   "date": "2026-11-25",
   "branch": "فرع ج",
   "sales": 15400,
   "cash": 6310,
   "card": 3850,
   "gateway": 2000,
   "delivery": 3240,
   "followStatus": "مطابقة — لا يوجد فرق",
   "note": "بيانات تجريبية SAMPLE"
  },
  {
   "id": "D07",
   "date": "2026-11-26",
   "branch": "فرع أ",
   "sales": 28900,
   "cash": 9830,
   "card": 8670,
   "gateway": 4340,
   "delivery": 6060,
   "followStatus": "مطابقة — لا يوجد فرق",
   "note": "بيانات تجريبية SAMPLE"
  },
  {
   "id": "D08",
   "date": "2026-11-26",
   "branch": "فرع ب",
   "sales": 26100,
   "cash": 9860,
   "card": 7010,
   "gateway": 3630,
   "delivery": 5450,
   "followStatus": "تمت التسوية في اليوم التالي",
   "note": "فرق نقدي تجريبي SAMPLE للمتابعة"
  },
  {
   "id": "D09",
   "date": "2026-11-26",
   "branch": "فرع ج",
   "sales": 16200,
   "cash": 6540,
   "card": 3990,
   "gateway": 2070,
   "delivery": 3350,
   "followStatus": "تمت التسوية في اليوم التالي",
   "note": "فرق نقدي تجريبي SAMPLE للمتابعة"
  },
  {
   "id": "D10",
   "date": "2026-11-27",
   "branch": "فرع أ",
   "sales": 30800,
   "cash": 10470,
   "card": 9240,
   "gateway": 4620,
   "delivery": 6470,
   "followStatus": "مطابقة — لا يوجد فرق",
   "note": "بيانات تجريبية SAMPLE"
  },
  {
   "id": "D11",
   "date": "2026-11-27",
   "branch": "فرع ب",
   "sales": 25400,
   "cash": 9650,
   "card": 6860,
   "gateway": 3560,
   "delivery": 5330,
   "followStatus": "مطابقة — لا يوجد فرق",
   "note": "بيانات تجريبية SAMPLE"
  },
  {
   "id": "D12",
   "date": "2026-11-27",
   "branch": "فرع ج",
   "sales": 15700,
   "cash": 6440,
   "card": 3920,
   "gateway": 2040,
   "delivery": 3300,
   "followStatus": "مطابقة — لا يوجد فرق",
   "note": "بيانات تجريبية SAMPLE"
  },
  {
   "id": "D13",
   "date": "2026-11-28",
   "branch": "فرع أ",
   "sales": 31200,
   "cash": 10610,
   "card": 9360,
   "gateway": 4680,
   "delivery": 6550,
   "followStatus": "مطابقة — لا يوجد فرق",
   "note": "بيانات تجريبية SAMPLE"
  },
  {
   "id": "D14",
   "date": "2026-11-28",
   "branch": "فرع ب",
   "sales": 26300,
   "cash": 9990,
   "card": 7100,
   "gateway": 3680,
   "delivery": 5530,
   "followStatus": "مطابقة — لا يوجد فرق",
   "note": "بيانات تجريبية SAMPLE"
  },
  {
   "id": "D15",
   "date": "2026-11-28",
   "branch": "فرع ج",
   "sales": 16500,
   "cash": 6620,
   "card": 4040,
   "gateway": 2100,
   "delivery": 3390,
   "followStatus": "تمت التسوية في اليوم التالي",
   "note": "فرق نقدي تجريبي SAMPLE للمتابعة"
  },
  {
   "id": "D16",
   "date": "2026-11-29",
   "branch": "فرع أ",
   "sales": 29400,
   "cash": 10000,
   "card": 8820,
   "gateway": 4410,
   "delivery": 6170,
   "followStatus": "مطابقة — لا يوجد فرق",
   "note": "بيانات تجريبية SAMPLE"
  },
  {
   "id": "D17",
   "date": "2026-11-29",
   "branch": "فرع ب",
   "sales": 25200,
   "cash": 9580,
   "card": 6800,
   "gateway": 3530,
   "delivery": 5290,
   "followStatus": "مطابقة — لا يوجد فرق",
   "note": "بيانات تجريبية SAMPLE"
  },
  {
   "id": "D18",
   "date": "2026-11-29",
   "branch": "فرع ج",
   "sales": 16400,
   "cash": 6600,
   "card": 4020,
   "gateway": 2090,
   "delivery": 3390,
   "followStatus": "تمت التسوية في اليوم التالي",
   "note": "فرق نقدي تجريبي SAMPLE للمتابعة"
  },
  {
   "id": "D19",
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
   "id": "D20",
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
   "id": "D21",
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
   "id": "D22",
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
   "id": "D23",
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
   "id": "D24",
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
   "id": "D25",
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
   "id": "D26",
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
   "id": "D27",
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
   "id": "D28",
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
   "id": "D29",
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
   "id": "D30",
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
   "id": "D31",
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
   "id": "D32",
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
   "id": "D33",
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
   "id": "D34",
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
   "id": "D35",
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
   "id": "D36",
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
   "date": "2026-11-29",
   "branch": "فرع أ",
   "category": "تكلفة طعام ومشروبات",
   "amount": 64800,
   "note": "تكلفة فترة تجريبية SAMPLE"
  },
  {
   "id": "E02",
   "date": "2026-11-29",
   "branch": "فرع ب",
   "category": "تكلفة طعام ومشروبات",
   "amount": 56610,
   "note": "تكلفة فترة تجريبية SAMPLE"
  },
  {
   "id": "E03",
   "date": "2026-11-29",
   "branch": "فرع ج",
   "category": "تكلفة طعام ومشروبات",
   "amount": 40320,
   "note": "تكلفة فترة تجريبية SAMPLE"
  },
  {
   "id": "E04",
   "date": "2026-11-29",
   "branch": "فرع أ",
   "category": "أجور ورواتب",
   "amount": 43200,
   "note": "أجور فترة تجريبية SAMPLE"
  },
  {
   "id": "E05",
   "date": "2026-11-29",
   "branch": "فرع ب",
   "category": "أجور ورواتب",
   "amount": 44370,
   "note": "أجور فترة تجريبية SAMPLE"
  },
  {
   "id": "E06",
   "date": "2026-11-29",
   "branch": "فرع ج",
   "category": "أجور ورواتب",
   "amount": 28800,
   "note": "أجور فترة تجريبية SAMPLE"
  },
  {
   "id": "E07",
   "date": "2026-11-24",
   "branch": "فرع أ",
   "category": "إيجار (حصة الفترة)",
   "amount": 12000,
   "note": "حصة فترة تجريبية SAMPLE"
  },
  {
   "id": "E08",
   "date": "2026-11-24",
   "branch": "فرع ب",
   "category": "إيجار (حصة الفترة)",
   "amount": 9000,
   "note": "حصة فترة تجريبية SAMPLE"
  },
  {
   "id": "E09",
   "date": "2026-11-24",
   "branch": "فرع ج",
   "category": "إيجار (حصة الفترة)",
   "amount": 6500,
   "note": "حصة فترة تجريبية SAMPLE"
  },
  {
   "id": "E10",
   "date": "2026-11-27",
   "branch": "فرع أ",
   "category": "مرافق",
   "amount": 3600,
   "note": "مرافق تجريبية SAMPLE"
  },
  {
   "id": "E11",
   "date": "2026-11-26",
   "branch": "فرع ب",
   "category": "صيانة",
   "amount": 1900,
   "note": "صيانة تجريبية SAMPLE"
  },
  {
   "id": "E12",
   "date": "2026-11-25",
   "branch": "فرع ج",
   "category": "تسويق",
   "amount": 1400,
   "note": "تسويق تجريبي SAMPLE"
  },
  {
   "id": "E13",
   "date": "2026-12-06",
   "branch": "فرع أ",
   "category": "تكلفة طعام ومشروبات",
   "amount": 71900,
   "note": "تكلفة فترة تجريبية SAMPLE"
  },
  {
   "id": "E14",
   "date": "2026-12-06",
   "branch": "فرع ب",
   "category": "تكلفة طعام ومشروبات",
   "amount": 48300,
   "note": "تكلفة فترة تجريبية SAMPLE"
  },
  {
   "id": "E15",
   "date": "2026-12-06",
   "branch": "فرع ج",
   "category": "تكلفة طعام ومشروبات",
   "amount": 32400,
   "note": "تكلفة فترة تجريبية SAMPLE"
  },
  {
   "id": "E16",
   "date": "2026-12-06",
   "branch": "فرع أ",
   "category": "أجور ورواتب",
   "amount": 55900,
   "note": "أجور فترة تجريبية SAMPLE"
  },
  {
   "id": "E17",
   "date": "2026-12-06",
   "branch": "فرع ب",
   "category": "أجور ورواتب",
   "amount": 37600,
   "note": "أجور فترة تجريبية SAMPLE"
  },
  {
   "id": "E18",
   "date": "2026-12-06",
   "branch": "فرع ج",
   "category": "أجور ورواتب",
   "amount": 25200,
   "note": "أجور فترة تجريبية SAMPLE"
  },
  {
   "id": "E19",
   "date": "2026-12-01",
   "branch": "فرع أ",
   "category": "إيجار (حصة الفترة)",
   "amount": 12000,
   "note": "حصة فترة تجريبية SAMPLE"
  },
  {
   "id": "E20",
   "date": "2026-12-01",
   "branch": "فرع ب",
   "category": "إيجار (حصة الفترة)",
   "amount": 9000,
   "note": "حصة فترة تجريبية SAMPLE"
  },
  {
   "id": "E21",
   "date": "2026-12-01",
   "branch": "فرع ج",
   "category": "إيجار (حصة الفترة)",
   "amount": 6500,
   "note": "حصة فترة تجريبية SAMPLE"
  },
  {
   "id": "E22",
   "date": "2026-12-05",
   "branch": "فرع أ",
   "category": "مرافق",
   "amount": 3800,
   "note": "مرافق تجريبية SAMPLE"
  },
  {
   "id": "E23",
   "date": "2026-12-04",
   "branch": "فرع ب",
   "category": "صيانة",
   "amount": 2100,
   "note": "صيانة تجريبية SAMPLE"
  },
  {
   "id": "E24",
   "date": "2026-12-03",
   "branch": "فرع ج",
   "category": "تسويق",
   "amount": 1600,
   "note": "تسويق تجريبي SAMPLE"
  }
 ],
 "settings": {
  "gatewayPct": 2.5,
  "deliveryPct": 15,
  "priceAlertPct": 10,
  "settlementTolerance": 1,
  "weeklyPrimeMaxPct": 65,
  "weeklySalesDropPct": 10,
  "weeklyCollectionsMinPct": 99
 }
}''')
BRANCHES = ["فرع أ", "فرع ب", "فرع ج"]
CATEGORIES = ["تكلفة طعام ومشروبات", "أجور ورواتب", "إيجار (حصة الفترة)",
              "مرافق", "صيانة", "تسويق", "مصروفات أخرى"]
STATUSES = ["مطابقة — لا يوجد فرق", "مفتوح — بانتظار التسوية",
            "قيد المتابعة — اليوم التالي", "تمت التسوية",
            "تمت التسوية في اليوم التالي"]
VERSION = "v5 2026-12-29"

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


# التواريخ: خلايا تاريخ حقيقية بتنسيق يوم/شهر/سنة في كل الشيتات
DATE_FMT = "dd/mm/yyyy"
def fix_date_cells(wb):
    import re as _re
    from datetime import date as _date
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and _re.fullmatch(r"\d{4}-\d{2}-\d{2}", v.strip()):
                    y, m, d = map(int, v.strip().split("-"))
                    try:
                        c.value = _date(y, m, d)
                    except ValueError:
                        continue
                    c.number_format = DATE_FMT
                elif c.number_format == "dd/mm/yyyy":
                    c.number_format = DATE_FMT
    return wb


def build(output: Path) -> Path:
    wb = Workbook()

    # ---------------- شرح ----------------
    ws = wb.active; ws.title = "الرئيسية"
    setup_sheet(ws, "الرئيسية", landscape=False)
    widths(ws, {"A": 28, "B": 95})
    title_block(ws, "نظام مالية المطاعم متعددة الفروع — v6",
                "أعدها المحاسب Ahmed Ezzat Ahmed — الإصدار v6 بتاريخ 01/01/2027. البيانات الموجودة خيالية SAMPLE وموضحة بوضوح؛ امسح الخلايا الصفراء للبدء ببياناتك الفعلية. ملف محلي عندك، لا يرسل بيانات إلى أي خادم.", 2)
    rows = [
        ("الهدف", "تسوية المبيعات والتحصيل اليومية (نقدي/بطاقات/بوابة دفع/توصيل)، عمولات بافتراضات قابلة للتعديل، سجل فروق نقدية بمتابعة اليوم التالي، مصروفات، وأرباح وخسائر لكل فرع ومجمع مع تكلفة الطعام والأجور."),
        ("الأصفر = إدخال", "اكتب فقط في الخلايا الصفراء. الأزرق = معادلات حية، لا تكتب فوقه."),
        ("إعدادات", "نسب عمولة بوابة الدفع والتوصيل افتراضات SAMPLE قابلة للتعديل — ليست أسعارا مؤكدة لأي جهة."),
        ("تسوية يومية", "صف لكل فرع/يوم. الفرق = المبيعات − إجمالي التحصيل (موجب = نقص، سالب = زيادة)."),
        ("مصروفات", "تكلفة الطعام والأجور تدخل تكلفة الطعام والأجور، والباقي مصروفات تشغيل أخرى."),
        ("أرباح وخسائر الفروع", "إيراد وتكاليف وعمولات وصافي تقديري لكل فرع والإجمالي، بمعادلات SUMIFS حية."),
        ("فحص الفروق", "كل فحص يجب أن يساوي 0.00 قبل اعتماد أي رقم."),
        ("حدود النموذج", "ليس نظام تشغيل مطاعم، ولا يغني عن نظام محاسبي كامل أو مكتب ضرائب. لا ماكرو ولا روابط خارجية."),
        ("بداية شهر جديد", "انسخ الملف، امسح الصفوف الصفراء فقط، وابدأ من جديد — المعادلات جاهزة في الصفوف الاحتياطية."),
        ("البدء فارغا (v2)", "امسح صفوف SAMPLE الصفراء في التسوية اليومية والمصروفات، سم الفروع في إعدادات، وعدل نسب العمولات حسب اتفاقك — تبقى كل المعادلات وفحص الفروق حية."),
        ("حالات الفرق (v2)", "مفتوح — بانتظار التسوية / قيد المتابعة — اليوم التالي = فرق مفتوح؛ تمت التسوية = أغلق بعد التعويض أو التفسير."),
        ("دليل الاستخدام", "شيت «دليل الاستخدام» يشرح سير العمل اليومي والشهري خطوة بخطوة، وشيت «تقرير شهري» جاهز للطباعة مع ترتيب الفروع."),
        ("رقابة v3", "شيتات مبالغ منتظرة من الموردين منتظر وأسعار المكونات واغلاق فرع ويوم بمعادلات حية: مطالبة مرتبطة بفاتورة وتسليم، تنبيه سعر بحد قابل للتعديل واثر شهري، واغلاق لا يكتمل الا بكل البنود وتوقيع كاشير ومدير."),
        ("تسويات منصات التوصيل v4", "لكل منصة وفترة: الإجمالي قبل الخصومات ناقص خصم المطعم والعمولة والإعلانات والمرتجعات والخصومات الأخرى زائد الإضافات = المبلغ المتوقع، ثم قارنه بكشف المنصة وإيداع البنك."),
        ("موازنة وتوقع v4", "هدف مبيعات من عملاء × متوسط فاتورة، طعام نسبة، أجور ساعات × اجر ساعة، مع فعلي وتوقع ومطلوب يومي ونقطة تعادل."),
        ("بطاقة مقارنة الفروع v4", "تشغيل يومي بطلبات وعملاء وساعات عمل، وبطاقة تقارن متوسط الفاتورة ومبيعات ساعة العمل والمتبقي بعد تكلفة الطعام والأجور والعمولات."),
        ("بطاقة أسبوعية v5", "أسبوع من الاثنين إلى الأحد لكل فرع: المبيعات ومتوسط مبيعات الأيام المدخلة ونسبة التحصيل وتكلفة الطعام والأجور وهامش المساهمة وصافي الربح، مع مقارنة بالأسبوع السابق وتنبيهات بحدود من ورقة الإعدادات وترتيب أحدث أسبوع بهامش المساهمة. أدخل تكلفة الطعام والأجور أسبوعيا أو بحصة الفترة."),
        ("استهلاك وهالك وتحويلات v6", "فرق استهلاك نظري مقابل فعلي بالكمية والقيمة، سجل هالك بأسباب وإجراء تصحيحي، وتحويلات بين الفروع تبقى في الطريق حتى يؤكد المستلم الاستلام. اكتب في الأصفر فقط والمعادلات زرقاء."),
        ("النسخ الاحتياطي", "احتفظ بنسخة من الملف قبل مسح اي شهر. نسخة الويب توفر أيضا نسخة JSON احتياطية واستعادة متحققا منها، ورفع CSV أو JSON يقرأ داخل متصفحك فقط."),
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
                "عدل الخلايا الصفراء فقط. النسب افتراضات عرض قابلة للتعديل.", 3)
    headers = ["البند", "القيمة", "ملاحظة"]
    for i, h in enumerate(headers, 1):
        ws.cell(row=4, column=i, value=h)
    style_header(ws, 4, 3)
    settings_rows = [
        ("عمولة بوابة الدفع %", SEED["settings"]["gatewayPct"] / 100, PCT,
         "افتراض SAMPLE — عدله حسب اتفاقك الفعلي"),
        ("عمولة التوصيل %", SEED["settings"]["deliveryPct"] / 100, PCT,
         "افتراض SAMPLE — عدله حسب اتفاقك الفعلي"),
        ("حد تنبيه تغير سعر المكون %", 0.10, PCT,
         "تنبيه عند تغير سعر مكون بهذه النسبة أو أكثر"),
        ("الشهر (نص للعرض)", "2026-12", "@", "شهر بيانات SAMPLE"),
        ("العملة", "ج.م (EGP)", "@", "كل المبالغ بالجنيه المصري"),
        ("حد فرق تسوية منصة مقبول ج.م", 1, MONEY, "فرق كشف أكبر من هذا الحد يبقى مفتوحا للمتابعة"),
        ("حد تنبيه تكلفة الطعام والأجور أسبوعي %", SEED["settings"]["weeklyPrimeMaxPct"] / 100, PCT,
         "بطاقة أسبوعية v5: تنبيه إذا تجاوز تكلفة الطعام والأجور الأسبوعي هذا الحد"),
        ("حد انخفاض متوسط مبيعات اليوم %", SEED["settings"]["weeklySalesDropPct"] / 100, PCT,
         "بطاقة أسبوعية v5: تنبيه إذا انخفض متوسط اليوم عن الأسبوع السابق باكثر من هذا الحد"),
        ("حد نسبة التحصيل الأسبوعية %", SEED["settings"]["weeklyCollectionsMinPct"] / 100, PCT,
         "بطاقة أسبوعية v5: تنبيه إذا قلت نسبة التحصيل الأسبوعية عن هذا الحد"),
    ]
    for i, (label, val, fmt, note) in enumerate(settings_rows):
        r = 5 + i
        a = ws.cell(row=r, column=1, value=label); a.font = BOLD; a.alignment = RIGHT; a.border = BORDER
        b = ws.cell(row=r, column=2, value=val); b.fill = YELLOW; b.number_format = fmt
        b.font = NORMAL; b.alignment = CENTER; b.border = BORDER
        c = ws.cell(row=r, column=3, value=note); c.font = NORMAL; c.alignment = RIGHT; c.border = BORDER
    # named references used below: gateway% = إعدادات!$B$5, delivery% = إعدادات!$B$6,
    # weekly thresholds v5 = إعدادات!$B$11 (prime), $B$12 (sales drop), $B$13 (collections)
    r = 15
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
                    cell.number_format = "dd/mm/yyyy"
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
                "أصفر = إدخال. الطعام والأجور = تكلفة الطعام والأجور، والباقي مصروفات تشغيل أخرى.", 5)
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
                cell.number_format = "dd/mm/yyyy"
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

    # ---------------- أرباح وخسائر الفروع ----------------
    ws = wb.create_sheet("أرباح وخسائر الفروع")
    setup_sheet(ws, "أرباح وخسائر الفروع")
    widths(ws, {"A": 38, "B": 20, "C": 20, "D": 20, "E": 22})
    title_block(ws, "أرباح وخسائر الشهري لكل فرع + المجمع — SAMPLE",
                "كل الخلايا الرقمية معادلات حية (SUMIFS) من التسوية اليومية والمصروفات والإعدادات.", 5)
    headers = ["البند (ج.م)"] + BRANCHES + ["الإجمالي المجمع"]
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
        ("تكلفة الطعام والأجور (طعام + أجور)", "={col}8+{col}9", MONEY, True),
        ("تكلفة الطعام والأجور % من الإيراد", '=IF({col}5=0,0,{col}10/{col}5)', PCT, False),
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
                "مؤشرات حية من شيت أرباح وخسائر الفروع. عدل الإدخال في التسوية/المصروفات/الإعدادات وتتحدث اللوحة.", 5)
    kpis = [
        ("إجمالي المبيعات ج.م", "='أرباح وخسائر الفروع'!E5", MONEY),
        ("إجمالي التحصيل ج.م", "='أرباح وخسائر الفروع'!E6", MONEY),
        ("فرق التحصيل ج.م", "='أرباح وخسائر الفروع'!E7", MONEY),
        ("إجمالي العمولات ج.م", "='أرباح وخسائر الفروع'!E14", MONEY),
        ("تكلفة الطعام والأجور %", "='أرباح وخسائر الفروع'!E11", PCT),
        ("صافي الربح التقديري ج.م", "='أرباح وخسائر الفروع'!E17", MONEY),
        ("هامش صافي الربح %", "='أرباح وخسائر الفروع'!E18", PCT),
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
        c = ws.cell(row=r, column=2, value=f"='أرباح وخسائر الفروع'!{letter}5")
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

    # ---------------- فحص الفروق ----------------
    ws = wb.create_sheet("فحص الفروق")
    setup_sheet(ws, "فحص الفروق", landscape=False)
    widths(ws, {"A": 58, "B": 20, "C": 22})
    title_block(ws, "فحص الفروق — SAMPLE",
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
         "=SUM('أرباح وخسائر الفروع'!B5:D5)-'أرباح وخسائر الفروع'!E5"),
        ("صافي أرباح وخسائر − إعادة حسابه من مكوناته",
         "='أرباح وخسائر الفروع'!E17-('أرباح وخسائر الفروع'!E5-'أرباح وخسائر الفروع'!E8-'أرباح وخسائر الفروع'!E9"
         "-'أرباح وخسائر الفروع'!E14-'أرباح وخسائر الفروع'!E16)"),
        ("مجموع وسائل التحصيل − إجمالي التحصيل",
         f"=SUM('تسوية يومية'!D{DAILY_FIRST}:G{DAILY_LAST})"
         f"-SUM('تسوية يومية'!H{DAILY_FIRST}:H{DAILY_LAST})"),
        ("(طعام + أجور + أخرى) − إجمالي المصروفات",
         "='أرباح وخسائر الفروع'!E8+'أرباح وخسائر الفروع'!E9+'أرباح وخسائر الفروع'!E16-'أرباح وخسائر الفروع'!E15"),
        ("إجمالي مصروفات الشيت − إجمالي أرباح وخسائر",
         f"=SUM('مصروفات'!D{EXP_FIRST}:D{EXP_LAST})-'أرباح وخسائر الفروع'!E15"),
        ("جسر تسويات المنصات − المتوقع (v4)",
         "=SUM('تسويات منصات التوصيل'!F5:F24)-SUM('تسويات منصات التوصيل'!G5:G24)-SUM('تسويات منصات التوصيل'!I5:I24)"
         "-SUM('تسويات منصات التوصيل'!J5:J24)-SUM('تسويات منصات التوصيل'!K5:K24)-SUM('تسويات منصات التوصيل'!L5:L24)"
         "+SUM('تسويات منصات التوصيل'!M5:M24)-SUM('تسويات منصات التوصيل'!N5:N24)"),
        ("موازنة الفروع − ربح التشغيل المستهدف (v4)",
         "=SUM('موازنة وتوقع'!Q5:Q24)-SUM('موازنة وتوقع'!R5:R24)-SUM('موازنة وتوقع'!S5:S24)"
         "-SUM('موازنة وتوقع'!H5:H24)-SUM('موازنة وتوقع'!I5:I24)-SUM('موازنة وتوقع'!U5:U24)"),
        ("بطاقة الفروع: مبيعات − متبقي وعمولات وتكلفة الطعام والأجور (v4)",
         "=SUM('بطاقة مقارنة الفروع'!B5:B7)-SUM('بطاقة مقارنة الفروع'!N5:N7)-SUM('بطاقة مقارنة الفروع'!M5:M7)"
         "-SUMPRODUCT('بطاقة مقارنة الفروع'!B5:B7,'بطاقة مقارنة الفروع'!I5:I7)"),
        ("بطاقة أسبوعية: مبيعات الأسابيع − التسوية اليومية (v5)",
         "='بطاقة أسبوعية'!D17-SUM('تسوية يومية'!C5:C64)"),
        ("بطاقة أسبوعية: تكلفة الطعام والأجور في الأسابيع − تكلفة الطعام والأجور في المصروفات (v5)",
         "='بطاقة أسبوعية'!K17"
         "-SUMIF('مصروفات'!C5:C44,\"تكلفة طعام ومشروبات\",'مصروفات'!D5:D44)"
         "-SUMIF('مصروفات'!C5:C44,\"أجور ورواتب\",'مصروفات'!D5:D44)"),
        ("استهلاك v6: فعلي − نظري − فرق القيمة",
         "=SUM('فرق الاستهلاك'!K5:K24)-SUM('فرق الاستهلاك'!J5:J24)-SUM('فرق الاستهلاك'!L5:L24)"),
        ("هالك v6: قيمة الصفوف − كمية × تكلفة وحدة",
         "=SUM('سجل الهالك'!G5:G24)-SUMPRODUCT('سجل الهالك'!E5:E24,'سجل الهالك'!F5:F24)"),
        ("تحويلات v6: مرسل − مستلم − في الطريق ونقص",
         "=SUM('تحويلات الفروع'!K5:K24)-SUM('تحويلات الفروع'!L5:L24)-SUM('تحويلات الفروع'!M5:M24)-SUM('تحويلات الفروع'!N5:N24)"),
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
    title_block(ws, "دليل الاستخدام — سير العمل الحقيقي (v5)",
                "خطوات عملية يومية وشهرية. الأصفر = إدخال، الأزرق = معادلة لا تكتب فوقه.", 2)
    guide_rows = [
        ("١) الإعداد مرة واحدة", "امسح صفوف SAMPLE الصفراء، سم الفروع في شيت إعدادات، وعدل نسب عمولات بوابة الدفع والتوصيل حسب اتفاقك الفعلي."),
        ("٢) كل يوم لكل فرع", "صف واحد في التسوية اليومية: المبيعات ثم التحصيل بكل وسيلة (نقدي/بطاقات/بوابة دفع/توصيل). الفرق = المبيعات − التحصيل."),
        ("٣) فرق مفتوح", "إن وجد فرق اترك حالته «مفتوح — بانتظار التسوية» مع ملاحظة واضحة عن المسؤول والسبب المحتمل."),
        ("٤) اليوم التالي", "راجع الفروق المفتوحة الأقدم أولا؛ عند التعويض/التحصيل/التفسير غير الحالة إلى «تمت التسوية»."),
        ("٥) المصروفات", "سجل بالفرع والتصنيف؛ الطعام والأجور في تكلفة الطعام والأجور، والإيجار بحصة الفترة فقط."),
        ("٦) نهاية الشهر", "راجع أرباح وخسائر الفروع والتقرير الشهري وترتيب الفروع، وتأكد أن فحص الفروق كلها 0.00، ثم اطبع التقرير واحفظ نسخة احتياطية."),
        ("٧) رقابة v3", "سجل مطالبة المورد يوم الاستلام واربطها بفاتورة وتسليم، حدث أسعار أعلى المكونات أسبوعيا وراجع التنبيه والأثر الشهري، واقفل كل فرع ويوم بكل البنود وتوقيع كاشير ومدير ومرجع إيداع."),
        ("٨) تسوية منصة", "لكل فرع ومنصة وفترة سجل الإجمالي المؤهل وخصم المطعم ونسبة العمولة والإعلانات والمرتجعات والخصومات الأخرى والإضافات، ثم دفعة الكشف وايداع البنك. تابع فرق الكشف وفرق البنك منفصلين بمسؤول وتاريخ."),
        ("٩) موازنة وتوقع", "أدخل عدد العملاء المستهدف ومتوسط الفاتورة ونسبة تكلفة الطعام وساعات العمل وأجر الساعة والمصروفات القابلة للتحكم والثابتة. حدث أيام الإدخال الفعلية لترى التوقع والمطلوب يوميا ونقطة التعادل."),
        ("١٠) تشغيل وبطاقة مقارنة الفروع", "سجل طلبات وعملاء وساعات عمل فعلية وخصومات ومرتجعات ومقاعد وساعات فتح كل يوم. قارن الفروع بمتوسط الفاتورة ومبيعات ساعة العمل والمتبقي بعد تكلفة الطعام والأجور والعمولات، واختر إجراء واحدا لكل فرع."),
        ("١١) بطاقة أسبوعية v5", "في نهاية كل أسبوع أضف في ورقة البطاقة الأسبوعية صفا لكل فرع ببداية الأسبوع (الاثنين) واسم الفرع فقط، وراجع متوسط مبيعات اليوم ونسبة التحصيل وتكلفة الطعام والأجور وهامش المساهمة والتنبيهات وترتيب أحدث أسبوع. حدود التنبيه في ورقة الإعدادات. أدخل تكلفة الطعام والأجور أسبوعيا أو بحصة الفترة حتى لا يشوه مبلغ شهري مجمع أسبوعا واحدا."),
        ("حدود صريحة", "اداة تسوية وتقارير تقديرية؛ ليست نظام تشغيل مطاعم ولا بديلا عن نظام محاسبي كامل أو مكتب ضرائب. إدخال يدوي من كشوفك، بلا ربط خارجي."),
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
    title_block(ws, "التقرير الشهري — جاهز للطباعة (v5)",
                "كل القيم معادلات حية من أرباح وخسائر الفروع والتسوية اليومية. الصافي تقديري.", 5)
    for i, h in enumerate(["المؤشر"] + BRANCHES + ["الإجمالي المجمع"], 1):
        ws.cell(row=4, column=i, value=h)
    style_header(ws, 4, 5)
    report_rows = [
        ("الإيراد (المبيعات) ج.م", 5, MONEY), ("إجمالي التحصيل ج.م", 6, MONEY),
        ("فرق التحصيل ج.م", 7, MONEY), ("تكلفة الطعام والأجور ج.م", 10, MONEY),
        ("تكلفة الطعام والأجور %", 11, PCT), ("إجمالي العمولات ج.م", 14, MONEY),
        ("مصروفات تشغيل أخرى ج.م", 16, MONEY),
        ("صافي الربح التقديري ج.م", 17, MONEY), ("هامش صافي الربح %", 18, PCT),
    ]
    for i, (label, src, fmt) in enumerate(report_rows):
        r = 5 + i
        a = ws.cell(row=r, column=1, value=label)
        a.font = BOLD if "صافي" in label else NORMAL; a.alignment = RIGHT; a.border = BORDER
        for col_idx in range(2, 6):
            letter = get_column_letter(col_idx)
            c = ws.cell(row=r, column=col_idx, value=f"='أرباح وخسائر الفروع'!{letter}{src}")
            c.fill = BLUE; c.number_format = fmt; c.alignment = CENTER; c.border = BORDER
    r = 5 + len(report_rows) + 1
    ws.cell(row=r, column=1, value="ترتيب الفروع بهامش صافي الربح (1 = الأعلى)").font = BOLD
    for i, bname in enumerate(BRANCHES):
        letter = get_column_letter(2 + i)
        a = ws.cell(row=r + 1 + i, column=1, value=bname); a.font = NORMAL; a.alignment = RIGHT; a.border = BORDER
        c = ws.cell(row=r + 1 + i, column=2,
                    value=f"=IF({letter}5=0,\"—\",RANK('أرباح وخسائر الفروع'!{letter}18,'أرباح وخسائر الفروع'!$B$18:$D$18))")
        c.fill = BLUE; c.alignment = CENTER; c.border = BORDER
        d = ws.cell(row=r + 1 + i, column=3, value=f"='أرباح وخسائر الفروع'!{letter}18")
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
        ("2026-12-02","فرع ب","مورد لحوم SAMPLE","INV-SAMPLE-88","تسليم 2026-12-02","لحم بقري","سعر أعلى من المتفق",10,35,200,"INV-SAMPLE-95","تم خصمه جزئيا","المحاسب","2026-12-09"),
        ("2026-11-28","فرع ج","مورد البان SAMPLE","INV-SAMPLE-70","تسليم 2026-11-28","جبن","تالف أو منتهي",2,650,1300,"INV-SAMPLE-77","تم خصمه بالكامل","مدير الفرع",""),
    ]
    ws = wb.create_sheet("مبالغ منتظرة من الموردين")
    setup_sheet(ws, "مبالغ منتظرة من الموردين منتظر")
    widths(ws, {c:16 for c in "ABCDEFGHIJKLMNOP"})
    widths(ws, {"C":22,"E":20,"F":18,"M":20})
    title_block(ws, "مبالغ منتظرة من الموردين منتظر — v3",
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
    ws.cell(row=26,column=1,value="إجمالي المنتظر").font=BOLD
    c=ws.cell(row=26,column=16,value="=SUM(P5:P24)");c.fill=BLUE;c.number_format=MONEY;c.font=BOLD;c.border=BORDER
    ws.freeze_panes="C5";ws.auto_filter.ref="A4:P24";ws.print_area="A1:P26"

    ingredients = [
        ("لحم بقري","كجم","مورد لحوم SAMPLE",320,365,"2026-12-05",180,"الشيف","طلب عروض بديلة ومراجعة سعر الطبق","مفتوح"),
        ("زيت قلي","لتر","مورد جاف SAMPLE",68,72,"2026-12-05",240,"المشتريات","متابعة أسبوعية","مفتوح"),
        ("جبن موتزاريلا","كجم","مورد البان SAMPLE",210,198,"2026-12-04",90,"الشيف","تثبيت طلبية عند السعر الحالي","تمت المراجعة"),
    ]
    ws = wb.create_sheet("أسعار مكونات")
    setup_sheet(ws, "تنبيهات أسعار المكونات")
    widths(ws, {c:17 for c in "ABCDEFGHIJKLM"}); widths(ws, {"A":22,"C":22,"I":34})
    title_block(ws, "تنبيهات أسعار المكونات — v3",
                "حد التنبيه من شيت إعدادات. الأثر الشهري = فرق السعر × الاستهلاك الشهري. بيانات SAMPLE خيالية.", 13)
    heads = ["المكون","الوحدة","المورد","السعر السابق","السعر الحالي","التغير %","استهلاك شهري","أثر شهري","إجراء","حالة","تاريخ تحديث","مسؤول","تنبيه"]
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
    ws.cell(row=26,column=1,value="أثر التنبيهات الشهري").font=BOLD
    c=ws.cell(row=26,column=8,value='=SUMIF(M5:M24,"تنبيه سعر",H5:H24)')
    c.fill=BLUE;c.number_format=MONEY;c.font=BOLD;c.border=BORDER
    ws.freeze_panes="C5";ws.auto_filter.ref="A4:M24";ws.print_area="A1:M26"

    check_items = ["تقرير مبيعات","عد نقدية","تسوية بطاقات","بوابة وتوصيل","مصروفات ومرتجعات","فروق ومسؤول","إيداع وتسليم","ملحوظة تسليم"]
    checks_seed = [
        ("2026-12-05","فرع أ",[1,1,1,1,1,1,1,1],"كاشير SAMPLE","مدير SAMPLE","حقيبة SAMPLE-01","لا فرق"),
        ("2026-12-05","فرع ب",[1,1,1,0,1,1,0,0],"كاشير SAMPLE","","","بانتظار كشف التوصيل"),
    ]
    ws = wb.create_sheet("إغلاق يوم")
    setup_sheet(ws, "قائمة إغلاق فرع ويوم")
    widths(ws, {c:15 for c in "ABCDEFGHIJKLMNO"}); widths(ws, {"A":14,"B":12,"O":30})
    title_block(ws, "قائمة إغلاق فرع ويوم — v3",
                "اكتب 1 عند اكتمال البند و0 عند عدم اكتماله. لا يقفل اليوم الا بكل البنود وتوقيع كاشير ومدير. بيانات SAMPLE خيالية.", 15)
    heads = ["التاريخ","الفرع"]+check_items+["اكتمال %","مقفل وموقع","كاشير","مدير","مرجع إيداع وتفسير فرق"]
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
    ws.cell(row=26,column=1,value="إغلاقات غير مكتملة").font=BOLD
    c=ws.cell(row=26,column=12,value='=COUNTIF(L5:L24,"غير مكتمل")')
    c.fill=BLUE;c.font=BOLD;c.border=BORDER;c.alignment=CENTER
    ws.freeze_panes="C5";ws.auto_filter.ref="A4:O24";ws.print_area="A1:O26"


    # ---------------- v4: تسويات منصات التوصيل ----------------
    settlements = [
        ("فرع أ","منصة توصيل SAMPLE أ","2026-12-01","2026-12-05","2026-12-08",34800,700,0.15,450,320,120,0,27945,27945,"قيد المتابعة","المحاسب","2026-12-10"),
        ("فرع ب","منصة توصيل SAMPLE أ","2026-12-01","2026-12-05","2026-12-08",23800,300,0.15,250,180,60,0,19485,19485,"تمت التسوية","المحاسب",""),
        ("فرع ج","منصة توصيل SAMPLE ب","2026-12-01","2026-12-05","2026-12-09",15100,0,0.18,0,450,90,200,12142,0,"بانتظار إيداع البنك","مدير الفرع","2026-12-11"),
        ("فرع أ","بوابة دفع SAMPLE","2026-12-01","2026-12-05","2026-12-07",28600,0,0.025,0,0,0,35,27850,27850,"تمت التسوية","المحاسب",""),
    ]
    # fix gateway row shape: other=35, credits=0, statement=27850, bank=27850
    settlements[3] = ("فرع أ","بوابة دفع SAMPLE","2026-12-01","2026-12-05","2026-12-07",28600,0,0.025,0,0,35,0,27850,27850,"تمت التسوية","المحاسب","")
    ws = wb.create_sheet("تسويات منصات التوصيل")
    setup_sheet(ws, "تسوية دفعات المنصات v4")
    widths(ws, {c: 15 for c in "ABCDEFGHIJKLMNOPQRSTU"})
    widths(ws, {"A": 12, "B": 24, "C": 13, "D": 13, "E": 13})
    title_block(ws, "تسوية دفعات المنصات وبوابات الدفع — v4 SAMPLE",
                "المبلغ المتوقع = الإجمالي قبل الخصومات − خصم المطعم − العمولة − الإعلانات − المرتجعات − الخصومات الأخرى + الإضافات. قارنه بكشف المنصة ثم بإيداع البنك. الأصفر للإدخال، والأزرق للمعادلات.", 21)
    heads = ["الفرع","المنصة","من تاريخ","إلى تاريخ","تاريخ دفعة","الإجمالي قبل الخصومات","خصم المطعم","عمولة %","عمولة متوقعة","إعلانات","مرتجعات","خصومات أخرى","إضافات","متوقع","دفعة كشف","فرق كشف","إيداع بنك","فرق بنك","حالة","مسؤول","استحقاق"]
    for i, h in enumerate(heads, 1):
        ws.cell(row=4, column=i, value=h)
    style_header(ws, 4, 21)
    for r in range(5, 25):
        raw = settlements[r-5] if r-5 < len(settlements) else [None]*17
        vals = [raw[0],raw[1],raw[2],raw[3],raw[4],raw[5],raw[6],raw[7],None,raw[8],raw[9],raw[10],raw[11],None,raw[12],None,raw[13],None,raw[14],raw[15],raw[16]]
        for i, v in enumerate(vals, 1):
            c = ws.cell(row=r, column=i, value=v)
            c.fill = YELLOW; c.font = NORMAL; c.alignment = CENTER; c.border = BORDER
            if i in (6,7,10,11,12,13,15,17):
                c.number_format = MONEY
            if i == 8:
                c.number_format = PCT
        formulas = {
            9: f'=IF(F{r}="","",(F{r}-G{r})*H{r})',
            14: f'=IF(F{r}="","",F{r}-G{r}-I{r}-J{r}-K{r}-L{r}+M{r})',
            16: f'=IF(N{r}="",0,N{r}-O{r})',
            18: f'=IF(O{r}="",0,O{r}-Q{r})',
        }
        for i, f in formulas.items():
            c = ws.cell(row=r, column=i, value=f)
            c.fill = BLUE; c.number_format = MONEY; c.font = BOLD; c.alignment = CENTER; c.border = BORDER
    ws.cell(row=26, column=1, value="إجمالي متوقع").font = BOLD
    c = ws.cell(row=26, column=14, value="=SUM(N5:N24)"); c.fill = BLUE; c.number_format = MONEY; c.font = BOLD; c.border = BORDER
    ws.cell(row=27, column=1, value="فروق كشف مفتوحة").font = BOLD
    c = ws.cell(row=27, column=16, value='=SUMPRODUCT((S5:S24<>"تمت التسوية")*(S5:S24<>"")*ABS(P5:P24))')
    c.fill = BLUE; c.number_format = MONEY; c.font = BOLD; c.border = BORDER
    ws.freeze_panes = "C5"; ws.auto_filter.ref = "A4:U24"; ws.print_area = "A1:U27"

    # ---------------- v4: موازنة وتوقع ----------------
    budgets = [
        ("2026-12","فرع أ",2600,390,0.36,1600,175,90000,110000,0.06,31,6,"مبيعات أول الفترة أقل من الهدف اليومي","مراجعة ساعات الورديات الهادئة","مدير الفرع","2026-12-12"),
        ("2026-12","فرع ب",1900,360,0.36,1150,170,70000,80000,0.05,31,6,"","تثبيت جدول عمل نهاية الأسبوع","مدير الفرع","2026-12-12"),
        ("2026-12","فرع ج",1400,340,0.36,850,165,55000,65000,0.07,31,6,"اعتماد أعلى على التوصيل ومرتجعات أعلى","مراجعة تغليف الطلبات وسبب المرتجعات","المحاسب","2026-12-13"),
    ]
    ws = wb.create_sheet("موازنة وتوقع")
    setup_sheet(ws, "موازنة فرع وتوقع v4")
    widths(ws, {c: 15 for c in "ABCDEFGHIJKLMNOPQRSTUVWXYZ"})
    widths(ws, {"A": 11, "B": 12, "M": 28, "N": 28})
    title_block(ws, "موازنة فرع بالمحركات وتوقع نهاية الشهر — v4 SAMPLE",
                "هدف = عملاء × متوسط فاتورة. طعام نسبة، أجور ساعات × اجر ساعة. حدث أيام الإدخال الفعلية للتوقع والمطلوب يوميا. اصفر ادخال، ازرق معادلة.", 26)
    heads = ["شهر","فرع","عملاء هدف","متوسط فاتورة","طعام %","ساعات عمل","اجر ساعة","قابلة للتحكم","ثابتة","متغير آخر %","أيام فتح","أيام إدخال فعلي","سبب انحراف","إجراء تال","مسؤول","تاريخ إجراء","هدف مبيعات","طعام هدف","أجور هدف","تكلفة الطعام والأجور هدف %","ربح تشغيل هدف","مبيعات تعادل","عملاء تعادل يوميا","فعلي مبيعات","توقع شهر","مطلوب يوميا"]
    for i, h in enumerate(heads, 1):
        ws.cell(row=4, column=i, value=h)
    style_header(ws, 4, 26)
    for r in range(5, 25):
        raw = budgets[r-5] if r-5 < len(budgets) else [None]*16
        for i in range(1, 27):
            c = ws.cell(row=r, column=i, value=raw[i-1] if i <= 16 else None)
            c.fill = YELLOW; c.font = NORMAL; c.alignment = CENTER; c.border = BORDER
            if i in (4,7,8,9):
                c.number_format = MONEY
            if i in (5,10):
                c.number_format = PCT
        formulas = {
            17: f'=IF(OR(C{r}="",D{r}=""),"",C{r}*D{r})',
            18: f'=IF(Q{r}="","",Q{r}*E{r})',
            19: f'=IF(OR(F{r}="",G{r}=""),"",F{r}*G{r})',
            20: f'=IF(Q{r}="","",(R{r}+S{r})/Q{r})',
            21: f'=IF(Q{r}="","",Q{r}-R{r}-S{r}-H{r}-I{r})',
            22: f'=IF(OR(Q{r}="",(1-E{r}-J{r})<=0),"",(S{r}+H{r}+I{r})/(1-E{r}-J{r}))',
            23: f'=IF(OR(V{r}="",D{r}="",K{r}=""),"",ROUNDUP(V{r}/D{r},0)/K{r})',
            24: f'=IF(B{r}="","",SUMPRODUCT((\'تسوية يومية\'!$B$5:$B$64=B{r})*(TEXT(\'تسوية يومية\'!$A$5:$A$64,"yyyy-mm")=A{r})*\'تسوية يومية\'!$C$5:$C$64))',
            25: f'=IF(OR(X{r}="",L{r}="",L{r}=0),"",X{r}/L{r}*K{r})',
            26: f'=IF(OR(Q{r}="",X{r}="",K{r}<=L{r}),"",MAX(0,Q{r}-X{r})/(K{r}-L{r}))',
        }
        for i, f in formulas.items():
            c = ws.cell(row=r, column=i, value=f)
            c.fill = BLUE; c.font = BOLD; c.alignment = CENTER; c.border = BORDER
            c.number_format = PCT if i == 20 else MONEY
    ws.cell(row=26, column=1, value="إجمالي هدف مبيعات").font = BOLD
    c = ws.cell(row=26, column=17, value="=SUM(Q5:Q24)"); c.fill = BLUE; c.number_format = MONEY; c.font = BOLD; c.border = BORDER
    ws.freeze_panes = "C5"; ws.auto_filter.ref = "A4:Z24"; ws.print_area = "A1:Z26"

    # ---------------- v4: تشغيل يومي ----------------
    ops_seed = [
        ('2026-11-24', 'فرع أ', 76, 90, 51, 600, 170, 80, 12, 0),
        ('2026-11-24', 'فرع ب', 68, 80, 43, 430, 95, 55, 12, 0),
        ('2026-11-24', 'فرع ج', 46, 55, 35, 270, 220, 45, 12, 0),
        ('2026-11-25', 'فرع أ', 78, 92, 52, 610, 160, 80, 12, 0),
        ('2026-11-25', 'فرع ب', 67, 79, 42, 420, 90, 55, 12, 0),
        ('2026-11-25', 'فرع ج', 45, 54, 34, 260, 210, 45, 12, 0),
        ('2026-11-26', 'فرع أ', 74, 88, 50, 560, 150, 80, 12, 0),
        ('2026-11-26', 'فرع ب', 70, 82, 44, 450, 100, 55, 12, 0),
        ('2026-11-26', 'فرع ج', 47, 56, 35, 280, 230, 45, 12, 0),
        ('2026-11-27', 'فرع أ', 79, 94, 53, 640, 180, 80, 12, 0),
        ('2026-11-27', 'فرع ب', 68, 80, 43, 440, 95, 55, 12, 0),
        ('2026-11-27', 'فرع ج', 46, 55, 34, 265, 215, 45, 12, 0),
        ('2026-11-28', 'فرع أ', 80, 95, 53, 650, 175, 80, 12, 0),
        ('2026-11-28', 'فرع ب', 71, 84, 44, 460, 105, 55, 12, 0),
        ('2026-11-28', 'فرع ج', 48, 57, 36, 290, 235, 45, 12, 0),
        ('2026-11-29', 'فرع أ', 75, 89, 51, 580, 165, 80, 12, 0),
        ('2026-11-29', 'فرع ب', 68, 80, 43, 430, 95, 55, 12, 0),
        ('2026-11-29', 'فرع ج', 47, 56, 35, 275, 225, 45, 12, 0),
        ("2026-12-01","فرع أ",82,96,52,620,180,80,12,0),("2026-12-01","فرع ب",60,70,42,410,90,55,12,0),("2026-12-01","فرع ج",42,50,34,260,210,45,12,0),
        ("2026-12-02","فرع أ",85,99,53,590,150,80,12,0),("2026-12-02","فرع ب",58,68,41,380,80,55,12,0),("2026-12-02","فرع ج",41,49,34,240,190,45,12,0),
        ("2026-12-03","فرع أ",78,92,51,540,120,80,12,0),("2026-12-03","فرع ب",63,74,43,430,110,55,12,0),("2026-12-03","فرع ج",45,53,35,280,230,45,12,0),
        ("2026-12-04","فرع أ",88,103,54,660,170,80,12,0),("2026-12-04","فرع ب",61,72,42,400,95,55,12,0),("2026-12-04","فرع ج",44,52,34,255,205,45,12,0),
        ("2026-12-05","فرع أ",95,112,56,720,200,80,12,0),("2026-12-05","فرع ب",67,79,44,460,120,55,12,0),("2026-12-05","فرع ج",47,55,36,300,240,45,12,0),
        ("2026-12-06","فرع أ",90,106,55,680,160,80,12,0),("2026-12-06","فرع ب",65,76,43,440,100,55,12,0),("2026-12-06","فرع ج",46,54,35,290,220,45,12,0),
    ]
    ws = wb.create_sheet("تشغيل يومي")
    setup_sheet(ws, "تشغيل يومي v4")
    widths(ws, {c: 16 for c in "ABCDEFGHIJ"})
    title_block(ws, "تشغيل يومي لكل فرع — v4 SAMPLE",
                "طلبات مدفوعة وعملاء وساعات عمل فعلية بنفس التعريف في كل فرع. مغلق: 1 نعم، 0 لا. اصفر إدخال.", 10)
    heads = ["تاريخ","فرع","طلبات","عملاء","ساعات عمل فعلية","خصومات","مرتجعات","مقاعد","ساعات فتح","مغلق 1/0"]
    for i, h in enumerate(heads, 1):
        ws.cell(row=4, column=i, value=h)
    style_header(ws, 4, 10)
    for r in range(5, 45):
        raw = ops_seed[r-5] if r-5 < len(ops_seed) else [None]*10
        for i, v in enumerate(raw, 1):
            c = ws.cell(row=r, column=i, value=v)
            c.fill = YELLOW; c.font = NORMAL; c.alignment = CENTER; c.border = BORDER
            if i in (6,7):
                c.number_format = MONEY
    ws.freeze_panes = "C5"; ws.auto_filter.ref = "A4:J44"; ws.print_area = "A1:J44"

    # ---------------- v4: بطاقة مقارنة الفروع ----------------
    ws = wb.create_sheet("بطاقة مقارنة الفروع")
    setup_sheet(ws, "بطاقة مقارنة الفروع عادلة v4")
    widths(ws, {c: 16 for c in "ABCDEFGHIJKLMNOP"})
    widths(ws, {"A": 14})
    title_block(ws, "بطاقة مقارنة الفروع عادلة — v4 SAMPLE",
                "كل القيم معادلات من التسوية اليومية والمصروفات والتشغيل اليومي والإعدادات. تقارن جودة التشغيل لا حجم الفرع فقط.", 16)
    heads = ["فرع","مبيعات","طلبات","عملاء","ساعات عمل","متوسط فاتورة","مبيعات ساعة عمل","طلبات ساعة عمل","تكلفة الطعام والأجور %","حصة توصيل %","خصومات %","مرتجعات %","عمولات","متبقي بعد تكلفة الطعام والأجور وعمولات","متبقي %","مبيعات مقعد ساعة"]
    for i, h in enumerate(heads, 1):
        ws.cell(row=4, column=i, value=h)
    style_header(ws, 4, 16)
    for idx, bname in enumerate(BRANCHES):
        r = 5 + idx
        a = ws.cell(row=r, column=1, value=bname); a.font = BOLD; a.alignment = RIGHT; a.border = BORDER
        formulas = {
            2: f"=SUMIFS('تسوية يومية'!$C$5:$C$64,'تسوية يومية'!$B$5:$B$64,$A{r})",
            3: f"=SUMIFS('تشغيل يومي'!$C$5:$C$44,'تشغيل يومي'!$B$5:$B$44,$A{r})",
            4: f"=SUMIFS('تشغيل يومي'!$D$5:$D$44,'تشغيل يومي'!$B$5:$B$44,$A{r})",
            5: f"=SUMIFS('تشغيل يومي'!$E$5:$E$44,'تشغيل يومي'!$B$5:$B$44,$A{r})",
            6: f'=IF(C{r}=0,"",B{r}/C{r})',
            7: f'=IF(E{r}=0,"",B{r}/E{r})',
            8: f'=IF(E{r}=0,"",C{r}/E{r})',
            9: f'=IF(B{r}=0,"",(SUMIFS(\'مصروفات\'!$D$5:$D$44,\'مصروفات\'!$B$5:$B$44,$A{r},\'مصروفات\'!$C$5:$C$44,"تكلفة طعام ومشروبات")+SUMIFS(\'مصروفات\'!$D$5:$D$44,\'مصروفات\'!$B$5:$B$44,$A{r},\'مصروفات\'!$C$5:$C$44,"أجور ورواتب"))/B{r})',
            10: f'=IF(B{r}=0,"",SUMIFS(\'تسوية يومية\'!$G$5:$G$64,\'تسوية يومية\'!$B$5:$B$64,$A{r})/B{r})',
            11: f'=IF(B{r}=0,"",SUMIFS(\'تشغيل يومي\'!$F$5:$F$44,\'تشغيل يومي\'!$B$5:$B$44,$A{r})/B{r})',
            12: f'=IF(B{r}=0,"",SUMIFS(\'تشغيل يومي\'!$G$5:$G$44,\'تشغيل يومي\'!$B$5:$B$44,$A{r})/B{r})',
            13: f"=SUMIFS('تسوية يومية'!$F$5:$F$64,'تسوية يومية'!$B$5:$B$64,$A{r})*'إعدادات'!$B$5+SUMIFS('تسوية يومية'!$G$5:$G$64,'تسوية يومية'!$B$5:$B$64,$A{r})*'إعدادات'!$B$6",
            14: f"=B{r}-B{r}*I{r}-M{r}",
            15: f'=IF(B{r}=0,"",N{r}/B{r})',
            16: f'=IF(SUMPRODUCT((\'تشغيل يومي\'!$B$5:$B$44=$A{r})*\'تشغيل يومي\'!$H$5:$H$44*\'تشغيل يومي\'!$I$5:$I$44)=0,"",(B{r}-SUMIFS(\'تسوية يومية\'!$G$5:$G$64,\'تسوية يومية\'!$B$5:$B$64,$A{r}))/SUMPRODUCT((\'تشغيل يومي\'!$B$5:$B$44=$A{r})*\'تشغيل يومي\'!$H$5:$H$44*\'تشغيل يومي\'!$I$5:$I$44))',
        }
        for i, f in formulas.items():
            c = ws.cell(row=r, column=i, value=f)
            c.fill = BLUE; c.font = NORMAL; c.alignment = CENTER; c.border = BORDER
            c.number_format = PCT if i in (9,10,11,12,15) else MONEY
    ws.freeze_panes = "B5"; ws.print_area = "A1:P7"

    # ---------------- v5: بطاقة أسبوعية ----------------
    ws = wb.create_sheet("بطاقة أسبوعية")
    setup_sheet(ws, "بطاقة مقارنة الفروع أسبوعية v5")
    widths(ws, {c: 16 for c in "ABCDEFGHIJKLMNOPQR"})
    widths(ws, {"A": 15, "B": 12, "R": 42})
    title_block(ws, "بطاقة مقارنة الفروع أسبوعية — v5 SAMPLE",
                "الأسبوع من الاثنين إلى الأحد. اكتب بداية الأسبوع والفرع في الخلايا الصفراء فقط، وكل النسب معادلات حية من التسوية اليومية والمصروفات والإعدادات. أدخل تكلفة الطعام والأجور أسبوعيا أو بحصة الفترة. عند بدء أسبوع جديد أضف صفا لكل فرع في الصفوف الاحتياطية، وفحص الفروق الصفري ينبهك إن نسيت صفا.", 18)
    heads = ["بداية الأسبوع (الاثنين)", "الفرع", "أيام مدخلة", "المبيعات",
             "متوسط مبيعات اليوم المدخل", "تغير المتوسط عن الأسبوع السابق %",
             "التحصيل", "نسبة التحصيل %", "طعام", "أجور", "تكلفة الطعام والأجور",
             "تكلفة الطعام والأجور %", "تغير تكلفة الطعام والأجور (نقطة مئوية)", "عمولات",
             "هامش المساهمة %", "صافي تقديري", "هامش الصافي %", "تنبيهات"]
    for i, h in enumerate(heads, 1):
        ws.cell(row=4, column=i, value=h)
    style_header(ws, 4, 18)
    weekly_seed = [(date(2026, 11, 23), b) for b in BRANCHES] + \
                  [(date(2026, 11, 30), b) for b in BRANCHES]
    D_ = "'تسوية يومية'"; E_ = "'مصروفات'"
    for r in range(5, 17):
        wk, br = weekly_seed[r - 5] if r - 5 < len(weekly_seed) else (None, None)
        a = ws.cell(row=r, column=1, value=wk)
        a.fill = YELLOW; a.number_format = "dd/mm/yyyy"; a.font = NORMAL
        a.alignment = CENTER; a.border = BORDER
        b = ws.cell(row=r, column=2, value=br)
        b.fill = YELLOW; b.font = NORMAL; b.alignment = CENTER; b.border = BORDER
        rng = f"{D_}!$A$5:$A$64"
        erng = f"{E_}!$A$5:$A$44"
        def dsum(col, off=0):
            return (f"SUMIFS({D_}!${col}$5:${col}$64,{D_}!$B$5:$B$64,$B{r},"
                    f"{rng},\">=\"&$A{r}{off:+d},{rng},\"<\"&$A{r}{off + 7:+d})")
        def dcount(off=0):
            return (f"COUNTIFS({D_}!$B$5:$B$64,$B{r},"
                    f"{rng},\">=\"&$A{r}{off:+d},{rng},\"<\"&$A{r}{off + 7:+d})")
        def esum(cat=None, off=0):
            crit = f',{E_}!$C$5:$C$44,"{cat}"' if cat else ""
            return (f"SUMIFS({E_}!$D$5:$D$44,{E_}!$B$5:$B$44,$B{r}{crit},"
                    f"{erng},\">=\"&$A{r}{off:+d},{erng},\"<\"&$A{r}{off + 7:+d})")
        prev_avg = f"({dsum('C', -7)}/{dcount(-7)})"
        prev_prime = (f"(({esum('تكلفة طعام ومشروبات', -7)}+{esum('أجور ورواتب', -7)})"
                      f"/{dsum('C', -7)})")
        formulas = {
            3: f'=IF($A{r}="","",{dcount()})',
            4: f'=IF($A{r}="","",{dsum("C")})',
            5: f'=IF(OR($D{r}="",$C{r}=0),"",$D{r}/$C{r})',
            6: f'=IF(OR($E{r}="",{dcount(-7)}=0),"",($E{r}-{prev_avg})/{prev_avg})',
            7: f'=IF($A{r}="","",{dsum("H")})',
            8: f'=IF(OR($D{r}="",$D{r}=0),"",$G{r}/$D{r})',
            9: f'=IF($A{r}="","",{esum("تكلفة طعام ومشروبات")})',
            10: f'=IF($A{r}="","",{esum("أجور ورواتب")})',
            11: f'=IF($A{r}="","",$I{r}+$J{r})',
            12: f'=IF(OR($D{r}="",$D{r}=0),"",$K{r}/$D{r})',
            13: f'=IF(OR($L{r}="",{dsum("C", -7)}=0),"",$L{r}-{prev_prime})',
            14: f'=IF($A{r}="","",{dsum("F")}*\'إعدادات\'!$B$5+{dsum("G")}*\'إعدادات\'!$B$6)',
            15: f'=IF(OR($D{r}="",$D{r}=0),"",($D{r}-$K{r}-$N{r})/$D{r})',
            16: f'=IF($A{r}="","",$D{r}-{esum()}-$N{r})',
            17: f'=IF(OR($D{r}="",$D{r}=0),"",$P{r}/$D{r})',
            18: (f'=IF($A{r}="","",'
                 f'IF(AND(OR($L{r}="",$L{r}<=\'إعدادات\'!$B$11),'
                 f'OR($H{r}="",$H{r}>=\'إعدادات\'!$B$13),'
                 f'OR($F{r}="",$F{r}>=\'إعدادات\'!$B$12*-1)),"لا تنبيه",'
                 f'IF(AND($L{r}<>"",$L{r}>\'إعدادات\'!$B$11),\"تنبيه: تكلفة الطعام والأجور أعلى من الحد ","")&'
                 f'IF(AND($H{r}<>"",$H{r}<\'إعدادات\'!$B$13),\"تنبيه: نسبة التحصيل أقل من الحد ","")&'
                 f'IF(AND($F{r}<>"",$F{r}<-\'إعدادات\'!$B$12),"تنبيه انخفاض متوسط اليوم","")))'),
        }
        for i, f in formulas.items():
            c = ws.cell(row=r, column=i, value=f)
            c.fill = BLUE; c.font = NORMAL; c.alignment = CENTER; c.border = BORDER
            c.number_format = PCT if i in (6, 8, 12, 13, 15, 17) else MONEY
            if i == 3:
                c.number_format = "0"
            if i == 18:
                c.number_format = "@"; c.alignment = RIGHT
    ws.cell(row=17, column=1, value="إجمالي الأسابيع المدخلة").font = BOLD
    ws.merge_cells("A17:C17")
    for col in (4, 11):
        letter = get_column_letter(col)
        c = ws.cell(row=17, column=col, value=f"=SUM({letter}5:{letter}16)")
        c.fill = BLUE; c.font = BOLD; c.number_format = MONEY
        c.alignment = CENTER; c.border = BORDER
    ws.conditional_formatting.add("L5:L16",
        CellIsRule(operator="greaterThan", formula=["'إعدادات'!$B$11"],
                   font=Font(color="9C2B12", bold=True),
                   fill=PatternFill("solid", fgColor="FDE8E0")))
    ws.conditional_formatting.add("H5:H16",
        CellIsRule(operator="lessThan", formula=["'إعدادات'!$B$13"],
                   font=Font(color="9C2B12", bold=True),
                   fill=PatternFill("solid", fgColor="FDE8E0")))
    # latest-week ranking by contribution margin
    ws.cell(row=19, column=1, value="ترتيب احدث أسبوع بهامش المساهمة بعد تكلفة الطعام والأجور والعمولات").font = BOLD
    rank_heads = ["الفرع", "مبيعات احدث أسبوع", "تكلفة الطعام والأجور %", "هامش المساهمة %", "الترتيب"]
    for i, h in enumerate(rank_heads, 1):
        ws.cell(row=20, column=i, value=h)
    style_header(ws, 20, 5)
    for idx, bname in enumerate(BRANCHES):
        r = 21 + idx
        a = ws.cell(row=r, column=1, value=bname)
        a.font = BOLD; a.alignment = RIGHT; a.border = BORDER
        latest = "MAX($A$5:$A$16)"
        rank_formulas = {
            2: f"=SUMIFS($D$5:$D$16,$B$5:$B$16,$A{r},$A$5:$A$16,{latest})",
            3: f"=SUMIFS($L$5:$L$16,$B$5:$B$16,$A{r},$A$5:$A$16,{latest})",
            4: f"=SUMIFS($O$5:$O$16,$B$5:$B$16,$A{r},$A$5:$A$16,{latest})",
            5: f"=RANK($D{r},$D$21:$D$23)",
        }
        for i, f in rank_formulas.items():
            c = ws.cell(row=r, column=i, value=f)
            c.fill = BLUE; c.font = BOLD if i == 5 else NORMAL
            c.alignment = CENTER; c.border = BORDER
            c.number_format = PCT if i in (3, 4) else (MONEY if i == 2 else "0")
    chart = BarChart(); chart.type = "col"; chart.style = 10
    chart.title = "تكلفة الطعام والأجور % احدث أسبوع — SAMPLE"
    chart.y_axis.title = "تكلفة الطعام والأجور %"; chart.x_axis.title = "الفرع"
    chart.legend = None; chart.height = 7.5; chart.width = 13
    chart.add_data(Reference(ws, min_col=3, min_row=20, max_row=23), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=1, min_row=21, max_row=23))
    ws.add_chart(chart, "A25")
    ws.freeze_panes = "C5"; ws.auto_filter.ref = "A4:R16"; ws.print_area = "A1:R40"


    # ---------------- v6: فرق الاستهلاك / الهالك / التحويلات ----------------
    def v6_sheet(name, title, subtitle, heads, seed_rows, formulas, widths_spec, money_cols, pct_cols=()):
        ws = wb.create_sheet(name)
        setup_sheet(ws, title)
        widths(ws, widths_spec)
        title_block(ws, title + " — v6 SAMPLE", subtitle, len(heads))
        for i, h in enumerate(heads, 1):
            ws.cell(row=4, column=i, value=h)
        style_header(ws, 4, len(heads))
        for r in range(5, 25):
            row = seed_rows[r - 5] if r - 5 < len(seed_rows) else [None] * len(heads)
            for i in range(1, len(heads) + 1):
                if i in formulas:
                    c = ws.cell(row=r, column=i, value=formulas[i](r))
                    c.fill = BLUE
                else:
                    c = ws.cell(row=r, column=i, value=row[i - 1] if i - 1 < len(row) else None)
                    c.fill = YELLOW
                c.font = NORMAL; c.border = BORDER
                c.alignment = CENTER if i not in (3,) else RIGHT
                if i in money_cols:
                    c.number_format = MONEY
                elif i in pct_cols:
                    c.number_format = PCT
                elif isinstance(c.value, date):
                    c.number_format = "dd/mm/yyyy"
        ws.freeze_panes = "A5"
        ws.auto_filter.ref = f"A4:{get_column_letter(len(heads))}24"
        ws.print_area = f"A1:{get_column_letter(len(heads))}24"
        return ws

    v6_sheet("فرق الاستهلاك", "فرق الاستهلاك النظري مقابل الفعلي",
             "النظرية من مبيعات الأصناف × حصة الوصفة (يدوي، لا ربط بنقطة بيع) والفعلية من الجرد. الفرق الموجب فعلي أعلى من النظري.",
             ["الشهر", "الفرع", "الصنف", "الوحدة", "كمية نظرية", "كمية فعلية", "فرق كمية", "فرق %",
              "تكلفة الوحدة", "قيمة نظرية", "قيمة فعلية", "فرق قيمة", "المسؤول", "الإجراء", "الحالة"],
             [["12/2026", "فرع أ", "لحم بقري", "كجم", 150, 162, None, None, 365, None, None, None, "الشيف", "مراجعة حصص التحضير والجرد", "قيد المتابعة"],
              ["12/2026", "فرع ب", "زيت قلي", "لتر", 180, 186, None, None, 72, None, None, None, "مدير الفرع", "متابعة تغيير الزيت", "قيد المتابعة"],
              ["12/2026", "فرع ج", "جبن موتزاريلا", "كجم", 70, 66, None, None, 198, None, None, None, "الشيف", "تثبيت الحصة الحالية", "تمت المراجعة"]],
             {7: lambda r: f'=IF($C{r}="","",$F{r}-$E{r})',
              8: lambda r: f'=IF(OR($C{r}="",$E{r}=0),"",$G{r}/$E{r})',
              10: lambda r: f'=IF($C{r}="","",$E{r}*$I{r})',
              11: lambda r: f'=IF($C{r}="","",$F{r}*$I{r})',
              12: lambda r: f'=IF($C{r}="","",$K{r}-$J{r})'},
             {c: 15 for c in "ABCDEFGHIJKLMNO"}, money_cols=(9, 10, 11, 12), pct_cols=(8,))
    v6_sheet("سجل الهالك", "سجل الهالك بأسباب",
             "يسجل يوم حدوثه بسبب وإجراء تصحيحي ومسؤول، ويراجع مجموع كل سبب أسبوعيا.",
             ["التاريخ", "الفرع", "الصنف", "الوحدة", "الكمية", "تكلفة الوحدة", "القيمة", "سبب الهالك",
              "المسؤول", "الإجراء", "الحالة"],
             [[date(2026, 12, 4), "فرع أ", "خضار محضر", "كجم", 6, 55, None, "تحضير زائد", "الشيف", "خفض تحضير الفترة الهادئة", "قيد المتابعة"],
              [date(2026, 12, 5), "فرع ب", "ألبان", "لتر", 4, 70, None, "انتهاء صلاحية", "مدير الفرع", "ترتيب الأقدم أولا", "قيد المتابعة"],
              [date(2026, 12, 5), "فرع ج", "عجين", "كجم", 3, 40, None, "خطأ تحضير", "الشيف", "تدريب وردية المساء", "تمت المراجعة"]],
             {7: lambda r: f'=IF($C{r}="","",$E{r}*$F{r})'},
             {c: 16 for c in "ABCDEFGHIJK"}, money_cols=(6, 7))
    v6_sheet("تحويلات الفروع", "تحويلات بين الفروع",
             "التحويل يبقى في الطريق بقيمته حتى يؤكد المستلم الكمية وتاريخ الاستلام، والنقص يظهر منفصلا.",
             ["تاريخ الإرسال", "تاريخ الاستلام", "الصنف", "من فرع", "إلى فرع", "الوحدة", "كمية مرسلة",
              "كمية مستلمة", "نقص كمية", "تكلفة الوحدة", "قيمة مرسلة", "قيمة مستلمة", "في الطريق",
              "قيمة النقص", "الحالة", "مسؤول الاستلام"],
             [[date(2026, 12, 5), None, "جبن موتزاريلا", "فرع أ", "فرع ب", "كجم", 20, 0, None, 198, None, None, None, None, "في الطريق", "مدير فرع ب"],
              [date(2026, 12, 4), date(2026, 12, 4), "زيت قلي", "فرع أ", "فرع ج", "لتر", 30, 29, None, 72, None, None, None, None, "تم الاستلام بنقص", "مدير فرع ج"],
              [date(2026, 12, 3), date(2026, 12, 3), "خضار", "فرع ب", "فرع أ", "كجم", 15, 15, None, 55, None, None, None, None, "تم الاستلام كاملا", "مدير فرع أ"]],
             {9: lambda r: f'=IF($C{r}="","",MAX(0,$G{r}-$H{r}))',
              11: lambda r: f'=IF($C{r}="","",$G{r}*$J{r})',
              12: lambda r: f'=IF($C{r}="","",$H{r}*$J{r})',
              13: lambda r: f'=IF($C{r}="","",IF($O{r}="في الطريق",$K{r},0))',
              14: lambda r: f'=IF($C{r}="","",IF($O{r}="في الطريق",0,$I{r}*$J{r}))'},
             {c: 15 for c in "ABCDEFGHIJKLMNOP"}, money_cols=(10, 11, 12, 13, 14))


    # Home links + back-to-home + guide last
    home = wb["الرئيسية"]
    link_row = home.max_row + 2
    home.cell(row=link_row, column=1, value="روابط الشيتات").font = BOLD
    for name in wb.sheetnames:
        if name == "الرئيسية":
            continue
        link_row += 1
        c = home.cell(row=link_row, column=1, value=name)
        c.hyperlink = f"#{name}!A1"
        c.font = Font(name="Calibri", size=12, color="0563C1", underline="single")
        c.alignment = RIGHT
    for name in wb.sheetnames:
        if name == "الرئيسية":
            continue
        c = wb[name].cell(row=3, column=1, value="عودة إلى الرئيسية")
        c.hyperlink = "#الرئيسية!A1"
        c.font = Font(name="Calibri", size=11, color="0563C1", underline="single")
        c.alignment = RIGHT
    wb.move_sheet("دليل الاستخدام", offset=len(wb.sheetnames))

    wb.properties.creator = "Ahmed Ezzat Ahmed"
    wb.properties.title = "Restaurant Multi-Branch Finance ERP — v6"
    wb.properties.description = ("v6 2027-01-01: theoretical vs actual usage variance, reason-coded waste log, inter-branch transfers in transit, weekly branch scorecard with variance alerts and ranking, platform settlement reconciliation, driver-based branch budget and forecast, operating scorecard and break-even, pending supplier credit, ingredient price alerts, branch day checklist, daily sales & collections "
                                 "reconciliation, commissions, cash differences, branch أرباح وخسائر, "
                                 "monthly report and usage guide. Seed data is fictional SAMPLE.")
    wb.active = wb["الرئيسية"]
    output.parent.mkdir(parents=True, exist_ok=True)
    fix_date_cells(wb)
    wb.save(output)
    return output


if __name__ == "__main__":
    default = Path(__file__).resolve().parent / "restaurant-multi-branch-finance-erp.xlsx"
    out = Path(sys.argv[1]).expanduser() if len(sys.argv) > 1 else default
    print(f"Written: {build(out)}")
