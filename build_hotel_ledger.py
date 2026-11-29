# -*- coding: utf-8 -*-
"""
Mock (fictional) hotel ledger builder for a demo/audit exercise.

Hotel : Yunlan International Hotel (fictional, 120 keys, Shanghai)
Period: 2026-10-01 .. 2026-10-31
Method: every aggregate in the workbook is a LIVE FORMULA (SUM / SUMIF / SUMIFS).
        No totals are hardcoded, so the workbook can be recalculated by Excel.
        Python also recomputes the same figures independently and writes them to a
        CSV so a reviewer can compare values without opening Excel.

VAT model (PRC, general taxpayer, life services):
  output VAT 6% on revenue  -> net revenue = tax-inclusive / 1.06
  input VAT per expense line by its own rate (13% goods, 9% utilities, 6% services,
  0% for payroll and depreciation which carry no input VAT).
  VAT is a price-external tax: it is reported for reference and NOT deducted from GOP a
  second time (net revenue already excludes output VAT).
"""

import csv
import datetime as dt
import os
import random

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
XLSX = os.path.join(HERE, "\u4e91\u6f9c\u56fd\u9645\u9152\u5e97_\u8d26\u76ee\u8868_2026\u5e7410\u6708.xlsx")
CSV = os.path.join(HERE, "\u8d26\u76ee\u6821\u9a8c\u57fa\u51c6.csv")

HOTEL = "\u4e91\u6f9c\u56fd\u9645\u9152\u5e97"          # Yunlan International Hotel
PERIOD = "2026-10-01 \u81f3 2026-10-31"
KEYS = 120
ROOM_VAT = 0.06

# ---------------------------------------------------------------- mock source data
random.seed(20261001)

WEEKDAY_CN = ["\u4e00", "\u4e8c", "\u4e09", "\u56db", "\u4e94", "\u516d", "\u65e5"]  # Mon..Sun

HOLIDAY = set(range(1, 9))  # National Day holiday, Oct 1-8
BANQUET_DAYS = {10: 120000, 18: 98000, 25: 146000}

daily = []
for day in range(1, 32):
    d = dt.date(2026, 10, day)
    wd = d.weekday()  # 0=Mon
    if day in HOLIDAY:
        occ = random.uniform(0.93, 0.99)
        adr_uplift = 1.42
    elif wd == 5:                       # Saturday
        occ = random.uniform(0.88, 0.95)
        adr_uplift = 1.22
    elif wd == 4:                       # Friday
        occ = random.uniform(0.80, 0.88)
        adr_uplift = 1.22
    elif wd == 6:                       # Sunday
        occ = random.uniform(0.70, 0.80)
        adr_uplift = 1.02
    else:                               # Mon-Thu
        occ = random.uniform(0.62, 0.74)
        adr_uplift = 1.00

    sold = int(round(KEYS * occ))
    adr = int(round(620 * adr_uplift * random.uniform(0.97, 1.03) / 10.0) * 10)
    room_rev = sold * adr

    fb = 42000 * random.uniform(0.90, 1.10)
    if day in HOLIDAY:
        fb *= 1.50
    elif wd in (4, 5):
        fb *= 1.25
    fb += BANQUET_DAYS.get(day, 0)
    fb = int(round(fb / 100.0) * 100)

    other = 8500 * random.uniform(0.80, 1.20)
    if day in HOLIDAY:
        other *= 1.30
    other = int(round(other / 100.0) * 100)

    daily.append({
        "date": d, "weekday": WEEKDAY_CN[wd], "available": KEYS, "sold": sold,
        "room": room_rev, "adr": adr, "fb": fb, "other": other,
    })

# expense: (day, category, memo, vendor, amount net, input VAT rate)
EXPENSES = [
    (5,  "\u4eba\u529b\u6210\u672c", "\u5de5\u8d44\u53ca\u5956\u91d1\u8ba1\u63d0", "\u81ea\u884c\u53d1\u653e", 780000, 0.00),
    (5,  "\u4eba\u529b\u6210\u672c", "\u793e\u4fdd\u53ca\u516c\u79ef\u91d1", "\u793e\u4fdd\u4e2d\u5fc3", 148000, 0.00),
    (5,  "\u4eba\u529b\u6210\u672c", "\u5458\u5de5\u9910\u53ca\u5bbf\u820d", "\u540e\u52e4\u4f9b\u5e94\u5546", 52000, 0.00),
    (3,  "\u9910\u996e\u6210\u672c", "\u98df\u6750\u91c7\u8d2d-\u751f\u9c9c", "\u6c47\u4e30\u519c\u4ea7\u54c1", 168000, 0.13),
    (12, "\u9910\u996e\u6210\u672c", "\u98df\u6750\u91c7\u8d2d-\u5e72\u8d27\u7cae\u6cb9", "\u6c47\u4e30\u519c\u4ea7\u54c1", 96000, 0.13),
    (20, "\u9910\u996e\u6210\u672c", "\u98df\u6750\u91c7\u8d2d-\u9152\u6c34\u996e\u6599", "\u5b8f\u6e90\u98df\u54c1", 84000, 0.13),
    (28, "\u9910\u996e\u6210\u672c", "\u98df\u6750\u91c7\u8d2d-\u8865\u5145", "\u5b8f\u6e90\u98df\u54c1", 72000, 0.13),
    (6,  "\u5ba2\u623f\u8017\u54c1", "\u5ba2\u7528\u54c1\u53ca\u5e03\u8349\u8865\u5145", "\u6d01\u96c5\u65e5\u7528", 72000, 0.13),
    (16, "\u5ba2\u623f\u8017\u54c1", "\u6d17\u62a4\u7528\u54c1\u91c7\u8d2d", "\u6d01\u96c5\u65e5\u7528", 58000, 0.13),
    (26, "\u5ba2\u623f\u8017\u54c1", "\u8ff7\u4f60\u5427\u53ca\u6742\u9879", "\u535a\u5c1a\u8d38\u6613", 38000, 0.13),
    (8,  "\u80fd\u6e90\u8d39", "\u7535\u8d39", "\u56fd\u7f51\u4e0a\u6d77", 138000, 0.13),
    (8,  "\u80fd\u6e90\u8d39", "\u6c34\u8d39", "\u4e0a\u6d77\u57ce\u6295\u6c34\u52a1", 46000, 0.09),
    (8,  "\u80fd\u6e90\u8d39", "\u71c3\u6c14\u8d39", "\u4e0a\u6d77\u71c3\u6c14", 51000, 0.09),
    (4,  "\u6e20\u9053\u4f63\u91d1", "OTA \u5e73\u53f0\u4f63\u91d1", "\u5728\u7ebf\u6e20\u9053", 148000, 0.06),
    (18, "\u6e20\u9053\u4f63\u91d1", "\u65c5\u884c\u793e\u8fd4\u4f63", "\u5408\u4f5c\u65c5\u884c\u793e", 62000, 0.06),
    (26, "\u6e20\u9053\u4f63\u91d1", "\u4f1a\u5458\u53ca\u534f\u8bae\u5ba2\u8fd4\u5229", "\u4f1a\u5458\u4e2d\u5fc3", 52000, 0.06),
    (10, "\u6d17\u6da4\u8d39", "\u5e03\u8349\u6d17\u6da4", "\u6d01\u6d01\u6d17\u6da4", 56000, 0.06),
    (24, "\u6d17\u6da4\u8d39", "\u5e03\u8349\u6d17\u6da4", "\u6d01\u6d01\u6d17\u6da4", 40000, 0.06),
    (9,  "\u7ef4\u4fee\u4fdd\u517b", "\u7535\u68af\u53ca\u7a7a\u8c03\u7ef4\u4fdd", "\u65e5\u7acb\u7535\u68af\u670d\u52a1", 38000, 0.13),
    (21, "\u7ef4\u4fee\u4fdd\u517b", "\u5ba2\u623f\u8bbe\u65bd\u7ef4\u4fee", "\u5efa\u5de5\u7ef4\u4fee", 50000, 0.13),
    (31, "\u6298\u65e7\u644a\u9500", "\u623f\u5c4b\u53ca\u88c5\u4fee\u6298\u65e7", "\u8d26\u52a1\u8ba1\u63d0", 198000, 0.00),
    (31, "\u6298\u65e7\u644a\u9500", "\u8bbe\u5907\u6298\u65e7", "\u8d26\u52a1\u8ba1\u63d0", 112000, 0.00),
    (6,  "\u7ba1\u7406\u8d39\u7528", "\u529e\u516c\u53ca\u5dee\u65c5", "\u884c\u653f\u90e8", 42000, 0.06),
    (15, "\u7ba1\u7406\u8d39\u7528", "\u4fdd\u9669\u53ca\u5ba1\u8ba1", "\u4e2d\u6021\u4fdd\u9669", 56000, 0.06),
    (27, "\u7ba1\u7406\u8d39\u7528", "\u7cfb\u7edf\u53ca\u8f6f\u4ef6\u670d\u52a1\u8d39", "\u9152\u5e97\u7cfb\u7edf\u5546", 34000, 0.06),
    (11, "\u5e02\u573a\u63a8\u5e7f", "\u7ebf\u4e0a\u63a8\u5e7f\u6295\u653e", "\u5e7f\u544a\u4ee3\u7406\u5546", 46000, 0.06),
    (23, "\u5e02\u573a\u63a8\u5e7f", "\u7ebf\u4e0b\u6d3b\u52a8\u7269\u6599", "\u4f1a\u5c55\u670d\u52a1\u5546", 30000, 0.06),
    (13, "\u5176\u4ed6\u652f\u51fa", "\u7eff\u5316\u53ca\u4fdd\u6d01\u5916\u5305", "\u56ed\u6797\u7269\u4e1a", 26000, 0.06),
    (29, "\u5176\u4ed6\u652f\u51fa", "\u96f6\u661f\u652f\u51fa", "\u591a\u5bb6\u4f9b\u5e94\u5546", 19000, 0.06),
]

# accounts receivable: (customer, terms days, opening, added, collected)
AR = [
    ("\u4e91\u6f9c\u4f1a\u5c55\u670d\u52a1\u6709\u9650\u516c\u53f8", 30, 96000, 128000, 142000),
    ("\u661f\u8fb0\u65c5\u884c\u793e\uff08\u534e\u4e1c\uff09", 45, 88000, 156000, 138000),
    ("\u6d77\u9014\u5546\u65c5\u7ba1\u7406\u5e73\u53f0", 30, 72000, 96000, 104000),
    ("\u8fdc\u6d0b\u79d1\u6280\u96c6\u56e2\uff08\u534f\u8bae\uff09", 60, 118000, 142000, 156000),
    ("\u9526\u534e\u5efa\u8bbe\u6709\u9650\u516c\u53f8", 90, 46000, 38000, 52000),
    ("\u5e02\u7acb\u7b2c\u4e00\u4eba\u6c11\u533b\u9662\uff08\u4f1a\u8bae\uff09", 30, 34000, 42000, 40000),
    ("\u60a6\u884c\u822a\u7a7a\u670d\u52a1\u516c\u53f8", 45, 26000, 18000, 12000),
]

# ---------------------------------------------------------------- styles
TITLE_FONT = Font(name="\u5fae\u8f6f\u96c5\u9ed1", size=14, bold=True, color="1F3864")
HDR_FONT = Font(name="\u5fae\u8f6f\u96c5\u9ed1", size=10, bold=True, color="FFFFFF")
HDR_FILL = PatternFill("solid", fgColor="2F5597")
SEC_FONT = Font(name="\u5fae\u8f6f\u96c5\u9ed1", size=10, bold=True, color="1F3864")
SEC_FILL = PatternFill("solid", fgColor="D9E2F3")
TOT_FONT = Font(name="\u5fae\u8f6f\u96c5\u9ed1", size=10, bold=True)
TOT_FILL = PatternFill("solid", fgColor="FFF2CC")
NOTE_FONT = Font(name="\u5fae\u8f6f\u96c5\u9ed1", size=9, color="808080")
BASE_FONT = Font(name="\u5fae\u8f6f\u96c5\u9ed1", size=10)
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
MONEY = "#,##0.00"
PCT = "0.0%"
DATE_FMT = "yyyy-mm-dd"

wb = Workbook()


def header_row(ws, row, headers, widths):
    for i, (h, w) in enumerate(zip(headers, widths), start=1):
        c = ws.cell(row=row, column=i, value=h)
        c.font = HDR_FONT
        c.fill = HDR_FILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BOX
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[row].height = 28


def title(ws, text, span):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=span)
    c = ws.cell(row=1, column=1, value=text)
    c.font = TITLE_FONT
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 22


# ---------------------------------------------------------------- 0. cover sheet
ws = wb.active
ws.title = "\u8bf4\u660e"
title(ws, "%s \u2014 \u865a\u62df\u8d26\u76ee\u8868\uff08\u6f14\u793a\u7528\uff09" % HOTEL, 4)
ws.column_dimensions["A"].width = 16
ws.column_dimensions["B"].width = 96
ws.column_dimensions["C"].width = 18
ws.column_dimensions["D"].width = 18

cover = [
    ("\u9152\u5e97\u540d\u79f0", HOTEL + "\uff08\u865a\u6784\uff09", ""),
    ("\u8d26\u671f", PERIOD, ""),
    ("\u5ba2\u623f\u6570", "%d \u95f4" % KEYS, ""),
    ("\u5e01\u79cd", "\u4eba\u6c11\u5e01 CNY", ""),
    ("\u7f16\u5236\u65e5\u671f", "2026-10-09", ""),
    ("", "", ""),
    ("\u6570\u636e\u58f0\u660e", "\u672c\u5de5\u4f5c\u7c3f\u4e3a**\u865a\u62df\u6f14\u793a\u6570\u636e**\uff0c\u4e0d\u5bf9\u5e94\u4efb\u4f55\u771f\u5b9e\u4f01\u4e1a\u3001\u771f\u5b9e\u4ea4\u6613\u6216\u771f\u5b9e\u4f9b\u5e94\u5546\uff1b"
                 "\u4e0d\u53ef\u7528\u4e8e\u7533\u62a5\u3001\u5ba1\u8ba1\u6216\u7a0e\u52a1\u7528\u9014\u3002", ""),
    ("\u8ba1\u91cf\u53e3\u5f84", "\u6536\u5165\u4e3a**\u542b\u7a0e**\u53e3\u5f84\uff1b\u6d88\u8d39\u7a0e\u6309\u751f\u6d3b\u670d\u52a1 6% \u4ef7\u7a0e\u5206\u79bb\uff0c\u4e0d\u542b\u7a0e\u6536\u5165 = \u542b\u7a0e\u6536\u5165 / 1.06\u3002", ""),
    ("\u652f\u51fa\u53e3\u5f84", "\u652f\u51fa\u5747\u4e3a**\u4e0d\u542b\u7a0e**\u91d1\u989d\uff1b\u8fdb\u9879\u7a0e\u989d\u6309\u5404\u7c7b\u884c\u81ea\u8eab\u7a0e\u7387\u5355\u72ec\u5217\u793a"
                 "\uff08\u8d27\u7269 13%\u3001\u6c34\u6c14 9%\u3001\u670d\u52a1 6%\u3001\u4eba\u5de5\u4e0e\u6298\u65e7 0%\uff09\u3002", ""),
    ("\u7a0e\u52a1\u5907\u6ce8", "\u589e\u503c\u7a0e\u4e3a\u4ef7\u5916\u7a0e\uff1a\u5e94\u7eb3\u589e\u503c\u7a0e = \u9500\u9879 - \u8fdb\u9879\uff0c\u4ec5\u4f5c\u53c2\u8003\u5217\u793a\uff0c"
                 "\u4e0d\u5728\u7ecf\u8425\u6bdb\u5229\u4e2d\u91cd\u590d\u6263\u51cf\u3002", ""),
    ("", "", ""),
    ("\u5de5\u4f5c\u8868\u5bfc\u89c8", "", ""),
    ("1. \u6bcf\u65e5\u7ecf\u8425", "\u6309\u65e5\u7684\u51fa\u79df\u7387\u3001ADR\u3001RevPAR\u3001\u5ba2\u623f/\u9910\u996e/\u5176\u4ed6\u6536\u5165\uff0831 \u5929\uff09", ""),
    ("2. \u652f\u51fa\u660e\u7ec6", "\u6309\u7c7b\u522b\u7684\u652f\u51fa\u660e\u7ec6\uff0c\u542b\u8fdb\u9879\u7a0e\u989d\u4e0e\u4ef7\u7a0e\u5408\u8ba1", ""),
    ("3. \u635f\u76ca\u8868", "\u6536\u5165\u3001\u652f\u51fa\u3001\u7ecf\u8425\u6bdb\u5229\uff08GOP\uff09\u53ca\u6bdb\u5229\u7387\u3001GOPPAR", ""),
    ("4. \u5468\u6c47\u603b", "\u6309\u5468\u6c47\u603b\u51fa\u79df\u7387\u4e0e\u5404\u9879\u6536\u5165", ""),
    ("5. \u5e94\u6536\u8d26\u6b3e", "\u534f\u8bae\u5355\u4f4d\u6302\u8d26\u3001\u56de\u6b3e\u4e0e\u671f\u672b\u4f59\u989d", ""),
    ("6. \u6570\u636e\u770b\u677f", "\u6536\u5165\u8d8b\u52bf\u3001\u652f\u51fa\u7ed3\u6784\u3001\u5468\u6536\u5165\u6784\u6210\u56fe\u8868", ""),
]
r = 3
for label, value, _ in cover:
    if label == "":
        r += 1
        continue
    a = ws.cell(row=r, column=1, value=label)
    a.font = SEC_FONT if label in ("\u5de5\u4f5c\u8868\u5bfc\u89c8",) else BASE_FONT
    a.alignment = Alignment(vertical="top")
    b = ws.cell(row=r, column=2, value=value)
    b.font = BASE_FONT
    b.alignment = Alignment(vertical="top", wrap_text=True)
    r += 1

# ---------------------------------------------------------------- 1. daily operations
ws = wb.create_sheet("\u6bcf\u65e5\u7ecf\u8425")
title(ws, "%s \u2014 \u6bcf\u65e5\u7ecf\u8425\u660e\u7ec6\uff08%s\uff09" % (HOTEL, PERIOD), 11)
header_row(ws, 2, [
    "\u65e5\u671f", "\u661f\u671f", "\u53ef\u4f9b\u95f4\u591c", "\u552e\u51fa\u95f4\u591c", "\u51fa\u79df\u7387",
    "ADR", "RevPAR", "\u5ba2\u623f\u6536\u5165", "\u9910\u996e\u6536\u5165", "\u5176\u4ed6\u6536\u5165",
    "\u5f53\u65e5\u6536\u5165\u5408\u8ba1",
], [11, 6, 11, 11, 9, 10, 10, 13, 13, 13, 15])

DAY_FIRST = 3
DAY_LAST = DAY_FIRST + len(daily) - 1
for i, d in enumerate(daily):
    row = DAY_FIRST + i
    ws.cell(row=row, column=1, value=d["date"]).number_format = DATE_FMT
    ws.cell(row=row, column=2, value="\u5468%s" % d["weekday"])
    ws.cell(row=row, column=3, value=d["available"])
    ws.cell(row=row, column=4, value=d["sold"])
    ws.cell(row=row, column=5, value="=IF(C%d=0,0,D%d/C%d)" % (row, row, row)).number_format = PCT
    ws.cell(row=row, column=6, value="=IF(D%d=0,0,H%d/D%d)" % (row, row, row)).number_format = MONEY
    ws.cell(row=row, column=7, value="=IF(C%d=0,0,H%d/C%d)" % (row, row, row)).number_format = MONEY
    ws.cell(row=row, column=8, value=d["room"]).number_format = MONEY
    ws.cell(row=row, column=9, value=d["fb"]).number_format = MONEY
    ws.cell(row=row, column=10, value=d["other"]).number_format = MONEY
    ws.cell(row=row, column=11, value="=SUM(H%d:J%d)" % (row, row)).number_format = MONEY
    for col in range(1, 12):
        ws.cell(row=row, column=col).font = BASE_FONT
        ws.cell(row=row, column=col).border = BOX
    ws.cell(row=row, column=2).alignment = Alignment(horizontal="center")

TOT_DAY = DAY_LAST + 1
ws.cell(row=TOT_DAY, column=1, value="\u5408\u8ba1").font = TOT_FONT
ws.merge_cells(start_row=TOT_DAY, start_column=1, end_row=TOT_DAY, end_column=2)
ws.cell(row=TOT_DAY, column=3, value="=SUM(C%d:C%d)" % (DAY_FIRST, DAY_LAST))
ws.cell(row=TOT_DAY, column=4, value="=SUM(D%d:D%d)" % (DAY_FIRST, DAY_LAST))
ws.cell(row=TOT_DAY, column=5, value="=IF(C%d=0,0,D%d/C%d)" % (TOT_DAY, TOT_DAY, TOT_DAY)).number_format = PCT
ws.cell(row=TOT_DAY, column=6, value="=IF(D%d=0,0,H%d/D%d)" % (TOT_DAY, TOT_DAY, TOT_DAY)).number_format = MONEY
ws.cell(row=TOT_DAY, column=7, value="=IF(C%d=0,0,H%d/C%d)" % (TOT_DAY, TOT_DAY, TOT_DAY)).number_format = MONEY
for col, letter in ((8, "H"), (9, "I"), (10, "J"), (11, "K")):
    ws.cell(row=TOT_DAY, column=col, value="=SUM(%s%d:%s%d)" % (letter, DAY_FIRST, letter, DAY_LAST)).number_format = MONEY
for col in range(1, 12):
    c = ws.cell(row=TOT_DAY, column=col)
    c.font = TOT_FONT
    c.fill = TOT_FILL
    c.border = BOX
ws.freeze_panes = "A3"
ws.auto_filter.ref = "A2:K%d" % DAY_LAST
ws.conditional_formatting.add("E%d:E%d" % (DAY_FIRST, DAY_LAST), ColorScaleRule(
    start_type="num", start_value=0.60, start_color="F8696B",
    mid_type="num", mid_value=0.80, mid_color="FFEB84",
    end_type="num", end_value=0.95, end_color="63BE7B"))

# ---------------------------------------------------------------- 2. expense detail
ws = wb.create_sheet("\u652f\u51fa\u660e\u7ec6")
title(ws, "%s \u2014 \u7ecf\u8425\u652f\u51fa\u660e\u7ec6\uff08\u4e0d\u542b\u7a0e\uff09" % HOTEL, 8)
header_row(ws, 2, [
    "\u65e5\u671f", "\u7c7b\u522b", "\u6458\u8981", "\u4f9b\u5e94\u5546", "\u91d1\u989d\uff08\u4e0d\u542b\u7a0e\uff09",
    "\u8fdb\u9879\u7a0e\u7387", "\u8fdb\u9879\u7a0e\u989d", "\u4ef7\u7a0e\u5408\u8ba1",
], [11, 12, 24, 20, 16, 10, 14, 15])

EXP_FIRST = 3
for i, (day, cat, memo, vendor, amount, rate) in enumerate(EXPENSES):
    row = EXP_FIRST + i
    ws.cell(row=row, column=1, value=dt.date(2026, 10, day)).number_format = DATE_FMT
    ws.cell(row=row, column=2, value=cat)
    ws.cell(row=row, column=3, value=memo)
    ws.cell(row=row, column=4, value=vendor)
    ws.cell(row=row, column=5, value=amount).number_format = MONEY
    ws.cell(row=row, column=6, value=rate).number_format = "0%"
    ws.cell(row=row, column=7, value="=ROUND(E%d*F%d,2)" % (row, row)).number_format = MONEY
    ws.cell(row=row, column=8, value="=E%d+G%d" % (row, row)).number_format = MONEY
    for col in range(1, 9):
        ws.cell(row=row, column=col).font = BASE_FONT
        ws.cell(row=row, column=col).border = BOX
EXP_LAST = EXP_FIRST + len(EXPENSES) - 1

TOT_EXP = EXP_LAST + 1
ws.cell(row=TOT_EXP, column=1, value="\u5408\u8ba1")
ws.merge_cells(start_row=TOT_EXP, start_column=1, end_row=TOT_EXP, end_column=4)
for col, letter in ((5, "E"), (7, "G"), (8, "H")):
    ws.cell(row=TOT_EXP, column=col, value="=SUM(%s%d:%s%d)" % (letter, EXP_FIRST, letter, EXP_LAST)).number_format = MONEY
for col in range(1, 9):
    c = ws.cell(row=TOT_EXP, column=col)
    c.font = TOT_FONT
    c.fill = TOT_FILL
    c.border = BOX
ws.freeze_panes = "A3"
ws.auto_filter.ref = "A2:H%d" % EXP_LAST

# ---------------------------------------------------------------- 3. P&L
ws = wb.create_sheet("\u635f\u76ca\u8868")
title(ws, "%s \u2014 \u7ecf\u8425\u635f\u76ca\u8868\uff08%s\uff09" % (HOTEL, PERIOD), 3)
header_row(ws, 2, ["\u9879\u76ee", "\u91d1\u989d\uff08\u5143\uff09", "\u53e3\u5f84\u4e0e\u516c\u5f0f\u6765\u6e90"], [34, 18, 46])

EXP_CATS = []
for e in EXPENSES:
    if e[1] not in EXP_CATS:
        EXP_CATS.append(e[1])

R = {}
row = 3


def section(text):
    global row
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
    c = ws.cell(row=row, column=1, value=text)
    c.font = SEC_FONT
    c.fill = SEC_FILL
    c.border = BOX
    row += 1


def line(key, label, formula, note, fmt=MONEY):
    global row
    ws.cell(row=row, column=1, value=label).font = BASE_FONT
    c = ws.cell(row=row, column=2, value=formula)
    c.number_format = fmt
    c.font = BASE_FONT
    n = ws.cell(row=row, column=3, value=note)
    n.font = NOTE_FONT
    n.alignment = Alignment(wrap_text=True, vertical="center")
    for col in range(1, 4):
        ws.cell(row=row, column=col).border = BOX
    R[key] = row
    row += 1


section("\u4e00\u3001\u8425\u4e1a\u6536\u5165\uff08\u542b\u7a0e\uff09")
line("room", "\u5ba2\u623f\u6536\u5165", "=SUM('\u6bcf\u65e5\u7ecf\u8425'!H%d:H%d)" % (DAY_FIRST, DAY_LAST), "\u6bcf\u65e5\u7ecf\u8425 H \u5217\u5408\u8ba1")
line("fb", "\u9910\u996e\u6536\u5165", "=SUM('\u6bcf\u65e5\u7ecf\u8425'!I%d:I%d)" % (DAY_FIRST, DAY_LAST), "\u6bcf\u65e5\u7ecf\u8425 I \u5217\u5408\u8ba1")
line("oth", "\u5176\u4ed6\u6536\u5165", "=SUM('\u6bcf\u65e5\u7ecf\u8425'!J%d:J%d)" % (DAY_FIRST, DAY_LAST), "\u6bcf\u65e5\u7ecf\u8425 J \u5217\u5408\u8ba1")
line("rev_gross", "\u8425\u4e1a\u6536\u5165\u5408\u8ba1\uff08\u542b\u7a0e\uff09", "=SUM(B%d:B%d)" % (R["room"], R["oth"]), "\u4e0a\u4e09\u884c\u4e4b\u548c")
line("rev_net", "\u4e0d\u542b\u7a0e\u8425\u4e1a\u6536\u5165", "=ROUND(B%d/1.06,2)" % R["rev_gross"], "\u751f\u6d3b\u670d\u52a1 6% \u4ef7\u7a0e\u5206\u79bb")
line("vat_out", "\u9500\u9879\u7a0e\u989d", "=B%d-B%d" % (R["rev_gross"], R["rev_net"]), "\u542b\u7a0e\u6536\u5165 - \u4e0d\u542b\u7a0e\u6536\u5165")

section("\u4e8c\u3001\u7ecf\u8425\u652f\u51fa\uff08\u4e0d\u542b\u7a0e\uff0c\u6309\u7c7b\u522b\uff09")
first_cat_row = row
for cat in EXP_CATS:
    line("cat:" + cat, cat,
         "=SUMIF('\u652f\u51fa\u660e\u7ec6'!$B$%d:$B$%d,A%d,'\u652f\u51fa\u660e\u7ec6'!$E$%d:$E$%d)"
         % (EXP_FIRST, EXP_LAST, row, EXP_FIRST, EXP_LAST),
         "\u652f\u51fa\u660e\u7ec6 \u6309\u7c7b\u522b SUMIF")
last_cat_row = row - 1
line("exp_total", "\u7ecf\u8425\u652f\u51fa\u5408\u8ba1", "=SUM(B%d:B%d)" % (first_cat_row, last_cat_row), "\u5404\u7c7b\u522b\u4e4b\u548c")

section("\u4e09\u3001\u7ecf\u8425\u6210\u679c")
line("gop", "\u7ecf\u8425\u6bdb\u5229\u6da6\uff08GOP\uff09", "=B%d-B%d" % (R["rev_net"], R["exp_total"]), "\u4e0d\u542b\u7a0e\u6536\u5165 - \u7ecf\u8425\u652f\u51fa")
line("margin", "\u7ecf\u8425\u6bdb\u5229\u7387", "=IF(B%d=0,0,B%d/B%d)" % (R["rev_net"], R["gop"], R["rev_net"]), "GOP / \u4e0d\u542b\u7a0e\u6536\u5165", PCT)
line("gopar", "\u5355\u623f\u7ecf\u8425\u6bdb\u5229\uff08GOPPAR\uff09", "=B%d/SUM('\u6bcf\u65e5\u7ecf\u8425'!C%d:C%d)" % (R["gop"], DAY_FIRST, DAY_LAST), "GOP / \u53ef\u4f9b\u95f4\u591c\u5408\u8ba1")
line("vat_in", "\u8fdb\u9879\u7a0e\u989d\u5408\u8ba1", "=SUM('\u652f\u51fa\u660e\u7ec6'!G%d:G%d)" % (EXP_FIRST, EXP_LAST), "\u652f\u51fa\u660e\u7ec6 G \u5217\u5408\u8ba1")
line("vat_pay", "\u5e94\u7eb3\u589e\u503c\u7a0e\uff08\u9500\u9879-\u8fdb\u9879\uff09", "=B%d-B%d" % (R["vat_out"], R["vat_in"]), "\u4ef7\u5916\u7a0e\uff0c\u4e0d\u91cd\u590d\u8ba1\u5165\u635f\u76ca")

for key in ("rev_gross", "rev_net", "exp_total", "gop"):
    for col in range(1, 4):
        cc = ws.cell(row=R[key], column=col)
        cc.font = TOT_FONT
        cc.fill = TOT_FILL
ws.column_dimensions["A"].width = 34

# ---------------------------------------------------------------- 4. weekly summary
ws = wb.create_sheet("\u5468\u6c47\u603b")
title(ws, "%s \u2014 \u5468\u5ea6\u7ecf\u8425\u6c47\u603b" % HOTEL, 9)
header_row(ws, 2, [
    "\u5468\u6b21", "\u8d77\u6b62\u65e5\u671f", "\u53ef\u4f9b\u95f4\u591c", "\u552e\u51fa\u95f4\u591c", "\u51fa\u79df\u7387",
    "\u5ba2\u623f\u6536\u5165", "\u9910\u996e\u6536\u5165", "\u5176\u4ed6\u6536\u5165", "\u6536\u5165\u5408\u8ba1",
], [10, 24, 11, 11, 9, 13, 13, 13, 14])

WEEKS = [(1, 7), (8, 14), (15, 21), (22, 28), (29, 31)]
WF = 3
for i, (a, b) in enumerate(WEEKS):
    row = WF + i
    ws.cell(row=row, column=1, value="\u7b2c%d\u5468" % (i + 1))
    ws.cell(row=row, column=2, value="10/%02d - 10/%02d" % (a, b))
    ws.cell(row=row, column=3, value="=SUMIFS('\u6bcf\u65e5\u7ecf\u8425'!$C$%d:$C$%d,'\u6bcf\u65e5\u7ecf\u8425'!$A$%d:$A$%d,\">=\"&DATE(2026,10,%d),'\u6bcf\u65e5\u7ecf\u8425'!$A$%d:$A$%d,\"<=\"&DATE(2026,10,%d))"
            % (DAY_FIRST, DAY_LAST, DAY_FIRST, DAY_LAST, a, DAY_FIRST, DAY_LAST, b))
    ws.cell(row=row, column=4, value="=SUMIFS('\u6bcf\u65e5\u7ecf\u8425'!$D$%d:$D$%d,'\u6bcf\u65e5\u7ecf\u8425'!$A$%d:$A$%d,\">=\"&DATE(2026,10,%d),'\u6bcf\u65e5\u7ecf\u8425'!$A$%d:$A$%d,\"<=\"&DATE(2026,10,%d))"
            % (DAY_FIRST, DAY_LAST, DAY_FIRST, DAY_LAST, a, DAY_FIRST, DAY_LAST, b))
    ws.cell(row=row, column=5, value="=IF(C%d=0,0,D%d/C%d)" % (row, row, row)).number_format = PCT
    for col, letter in ((6, "H"), (7, "I"), (8, "J"), (9, "K")):
        ws.cell(row=row, column=col,
                value="=SUMIFS('\u6bcf\u65e5\u7ecf\u8425'!$%s$%d:$%s$%d,'\u6bcf\u65e5\u7ecf\u8425'!$A$%d:$A$%d,\">=\"&DATE(2026,10,%d),'\u6bcf\u65e5\u7ecf\u8425'!$A$%d:$A$%d,\"<=\"&DATE(2026,10,%d))"
                % (letter, DAY_FIRST, letter, DAY_LAST, DAY_FIRST, DAY_LAST, a, DAY_FIRST, DAY_LAST, b)).number_format = MONEY
    for col in range(1, 10):
        ws.cell(row=row, column=col).font = BASE_FONT
        ws.cell(row=row, column=col).border = BOX
WL = WF + len(WEEKS) - 1
ws.cell(row=WL + 1, column=1, value="\u5408\u8ba1")
ws.merge_cells(start_row=WL + 1, start_column=1, end_row=WL + 1, end_column=2)
for col, letter in ((3, "C"), (4, "D"), (6, "F"), (7, "G"), (8, "H"), (9, "I")):
    ws.cell(row=WL + 1, column=col, value="=SUM(%s%d:%s%d)" % (letter, WF, letter, WL)).number_format = MONEY
ws.cell(row=WL + 1, column=5, value="=IF(C%d=0,0,D%d/C%d)" % (WL + 1, WL + 1, WL + 1)).number_format = PCT
for col in range(1, 10):
    c = ws.cell(row=WL + 1, column=col)
    c.font = TOT_FONT
    c.fill = TOT_FILL
    c.border = BOX

# ---------------------------------------------------------------- 5. AR
ws = wb.create_sheet("\u5e94\u6536\u8d26\u6b3e")
title(ws, "%s \u2014 \u534f\u8bae\u5355\u4f4d\u5e94\u6536\u8d26\u6b3e\uff08\u622a\u81f3 2026-10-31\uff09" % HOTEL, 9)
header_row(ws, 2, [
    "\u5ba2\u6237\u540d\u79f0", "\u8d26\u671f\uff08\u5929\uff09", "\u6708\u521d\u4f59\u989d", "\u672c\u6708\u65b0\u589e",
    "\u672c\u6708\u56de\u6b3e", "\u671f\u672b\u4f59\u989d", "\u8d26\u9f84\uff08\u5929\uff09", "\u56de\u6b3e\u7387", "\u98ce\u9669\u7b49\u7ea7",
], [30, 10, 14, 14, 14, 14, 10, 10, 12])

ARF = 3
for i, (name, terms, opening, added, collected) in enumerate(AR):
    row = ARF + i
    ws.cell(row=row, column=1, value=name)
    ws.cell(row=row, column=2, value=terms)
    ws.cell(row=row, column=3, value=opening).number_format = MONEY
    ws.cell(row=row, column=4, value=added).number_format = MONEY
    ws.cell(row=row, column=5, value=collected).number_format = MONEY
    ws.cell(row=row, column=6, value="=C%d+D%d-E%d" % (row, row, row)).number_format = MONEY
    age = int(round(terms * (0.6 + 0.5 * (i % 3) / 2.0)))
    ws.cell(row=row, column=7, value=age)
    ws.cell(row=row, column=8, value="=IF((C%d+D%d)=0,0,E%d/(C%d+D%d))" % (row, row, row, row, row)).number_format = PCT
    ws.cell(row=row, column=9, value='=IF(G%d>90,"\u9ad8",IF(G%d>60,"\u4e2d","\u4f4e"))' % (row, row))
    for col in range(1, 10):
        ws.cell(row=row, column=col).font = BASE_FONT
        ws.cell(row=row, column=col).border = BOX
ARL = ARF + len(AR) - 1
ws.cell(row=ARL + 1, column=1, value="\u5408\u8ba1")
for col, letter in ((3, "C"), (4, "D"), (5, "E"), (6, "F")):
    ws.cell(row=ARL + 1, column=col, value="=SUM(%s%d:%s%d)" % (letter, ARF, letter, ARL)).number_format = MONEY
ws.cell(row=ARL + 1, column=8, value="=IF((C%d+D%d)=0,0,E%d/(C%d+D%d))" % (ARL + 1, ARL + 1, ARL + 1, ARL + 1, ARL + 1)).number_format = PCT
for col in range(1, 10):
    c = ws.cell(row=ARL + 1, column=col)
    c.font = TOT_FONT
    c.fill = TOT_FILL
    c.border = BOX

# ---------------------------------------------------------------- 6. dashboard
ws = wb.create_sheet("\u6570\u636e\u770b\u677f")
title(ws, "%s \u2014 \u6570\u636e\u770b\u677f" % HOTEL, 12)

daily_sheet = wb["\u6bcf\u65e5\u7ecf\u8425"]
pl = wb["\u635f\u76ca\u8868"]
wk = wb["\u5468\u6c47\u603b"]

lc = LineChart()
lc.title = "\u6bcf\u65e5\u6536\u5165\u8d8b\u52bf\uff08\u542b\u7a0e\uff09"
lc.style = 12
lc.y_axis.title = "\u91d1\u989d\uff08\u5143\uff09"
lc.x_axis.title = "\u65e5\u671f"
lc.height = 9
lc.width = 20
data = Reference(daily_sheet, min_col=8, max_col=11, min_row=2, max_row=DAY_LAST)
lc.add_data(data, titles_from_data=True)
lc.set_categories(Reference(daily_sheet, min_col=1, min_row=DAY_FIRST, max_row=DAY_LAST))
ws.add_chart(lc, "B3")

pie = PieChart()
pie.title = "\u7ecf\u8425\u652f\u51fa\u7ed3\u6784\uff08\u4e0d\u542b\u7a0e\uff09"
pie.height = 9
pie.width = 14
pie.add_data(Reference(pl, min_col=2, min_row=first_cat_row, max_row=last_cat_row), titles_from_data=False)
pie.set_categories(Reference(pl, min_col=1, min_row=first_cat_row, max_row=last_cat_row))
pie.dataLabels = DataLabelList()
pie.dataLabels.showPercent = True
ws.add_chart(pie, "N3")

bc = BarChart()
bc.type = "col"
bc.title = "\u5468\u6536\u5165\u6784\u6210"
bc.y_axis.title = "\u91d1\u989d\uff08\u5143\uff09"
bc.height = 9
bc.width = 20
bc.add_data(Reference(wk, min_col=6, max_col=8, min_row=2, max_row=WL), titles_from_data=True)
bc.set_categories(Reference(wk, min_col=1, min_row=WF, max_row=WL))
bc.grouping = "stacked"
bc.overlap = 100
ws.add_chart(bc, "B26")

for col, w in zip("ABCDEFGHIJKLM", [14, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12]):
    ws.column_dimensions[col].width = w

# ---------------------------------------------------------------- independent recompute
tot_room = sum(d["room"] for d in daily)
tot_fb = sum(d["fb"] for d in daily)
tot_other = sum(d["other"] for d in daily)
tot_avail = sum(d["available"] for d in daily)
tot_sold = sum(d["sold"] for d in daily)
rev_gross = tot_room + tot_fb + tot_other
rev_net = round(rev_gross / 1.06, 2)
vat_out = round(rev_gross - rev_net, 2)

exp_total = sum(e[4] for e in EXPENSES)
vat_in = round(sum(round(e[4] * e[5], 2) for e in EXPENSES), 2)
gop = round(rev_net - exp_total, 2)
margin = gop / rev_net
gopar = gop / tot_avail

cat_totals = {}
for e in EXPENSES:
    cat_totals[e[1]] = cat_totals.get(e[1], 0) + e[4]

rows = [
    ("\u6307\u6807", "\u6570\u503c", "\u53e3\u5f84"),
    ("\u53ef\u4f9b\u95f4\u591c", tot_avail, "\u95f4\u591c"),
    ("\u552e\u51fa\u95f4\u591c", tot_sold, "\u95f4\u591c"),
    ("\u5e73\u5747\u51fa\u79df\u7387", round(tot_sold / tot_avail, 6), "\u552e\u51fa/\u53ef\u4f9b"),
    ("ADR", round(tot_room / tot_sold, 2), "\u5ba2\u623f\u6536\u5165/\u552e\u51fa\u95f4\u591c"),
    ("RevPAR", round(tot_room / tot_avail, 2), "\u5ba2\u623f\u6536\u5165/\u53ef\u4f9b\u95f4\u591c"),
    ("\u5ba2\u623f\u6536\u5165", tot_room, "\u542b\u7a0e"),
    ("\u9910\u996e\u6536\u5165", tot_fb, "\u542b\u7a0e"),
    ("\u5176\u4ed6\u6536\u5165", tot_other, "\u542b\u7a0e"),
    ("\u8425\u4e1a\u6536\u5165\u5408\u8ba1\uff08\u542b\u7a0e\uff09", rev_gross, "\u542b\u7a0e"),
    ("\u4e0d\u542b\u7a0e\u8425\u4e1a\u6536\u5165", rev_net, "/1.06"),
    ("\u9500\u9879\u7a0e\u989d", vat_out, "6%"),
    ("\u7ecf\u8425\u652f\u51fa\u5408\u8ba1\uff08\u4e0d\u542b\u7a0e\uff09", exp_total, "\u4e0d\u542b\u7a0e"),
    ("\u8fdb\u9879\u7a0e\u989d\u5408\u8ba1", vat_in, "\u6309\u884c\u7a0e\u7387"),
    ("\u5e94\u7eb3\u589e\u503c\u7a0e\uff08\u9500\u9879-\u8fdb\u9879\uff09", round(vat_out - vat_in, 2), "\u53c2\u8003"),
    ("\u7ecf\u8425\u6bdb\u5229\u6da6\uff08GOP\uff09", gop, "\u4e0d\u542b\u7a0e\u6536\u5165-\u652f\u51fa"),
    ("\u7ecf\u8425\u6bdb\u5229\u7387", round(margin, 6), "GOP/\u4e0d\u542b\u7a0e\u6536\u5165"),
    ("\u5355\u623f\u7ecf\u8425\u6bdb\u5229\uff08GOPPAR\uff09", round(gopar, 2), "GOP/\u53ef\u4f9b\u95f4\u591c"),
]
for cat, val in cat_totals.items():
    rows.append(("\u652f\u51fa-\uff1a" + cat, val, "\u4e0d\u542b\u7a0e"))

with open(CSV, "w", encoding="utf-8-sig", newline="") as f:
    csv.writer(f).writerows(rows)

# meta file used by make_summary.py (keeps CJK literals out of that script)
with open(os.path.join(HERE, "hotel-meta.txt"), "w", encoding="utf-8") as f:
    f.write("hotel=%s\n" % HOTEL)
    f.write("period=%s\n" % PERIOD)
    f.write("keys=%d\n" % KEYS)

# Force Excel to recalculate every formula when the file is opened.
# openpyxl stores formulas WITHOUT cached results, so a viewer that does not
# auto-recalculate would otherwise display blank totals.
wb.calculation.fullCalcOnLoad = True

wb.save(XLSX)

print("OK xlsx  =", os.path.basename(XLSX))
print("OK csv   =", os.path.basename(CSV))
print("sheets   =", ", ".join(wb.sheetnames))
print("daily rows=%d expense rows=%d" % (len(daily), len(EXPENSES)))
print("revenue_gross=%.2f revenue_net=%.2f vat_out=%.2f" % (rev_gross, rev_net, vat_out))
print("expense_net=%.2f vat_in=%.2f" % (exp_total, vat_in))
print("gop=%.2f margin=%.4f gopar=%.2f" % (gop, margin, gopar))
print("occ=%.4f adr=%.2f revpar=%.2f" % (tot_sold / tot_avail, tot_room / tot_sold, tot_room / tot_avail))
print("check gross==room+fb+other:", rev_gross == tot_room + tot_fb + tot_other)
print("check gop==net-exp:", abs(gop - (rev_net - exp_total)) < 0.01)
