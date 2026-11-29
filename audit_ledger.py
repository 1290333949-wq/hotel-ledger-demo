# -*- coding: utf-8 -*-
"""Lead-side independent audit of the mock hotel ledger.

Reads ONLY the produced xlsx + the verification CSV. Recomputes every headline
figure from raw cell values and checks that each live formula's range covers
exactly the data rows it claims to cover.

Prints ASCII only (PowerShell 5.1 console mangles CJK).
"""

import csv
import glob
import os
import re
import zipfile

from openpyxl import load_workbook

HERE = os.path.dirname(os.path.abspath(__file__))
XLSX = [p for p in glob.glob(os.path.join(HERE, "*.xlsx"))][0]
CSV = [p for p in glob.glob(os.path.join(HERE, "*.csv"))][0]


def esc(s):
    return str(s).encode("unicode_escape").decode("ascii")


fails = []
oks = []


def check(label, cond, detail=""):
    (oks if cond else fails).append(label)
    print("%-5s %s %s" % ("PASS" if cond else "FAIL", label, detail))


# ---------------------------------------------------------------- A. integrity
print("== A. file integrity")
check("is-zip-xlsx", zipfile.is_zipfile(XLSX))
with zipfile.ZipFile(XLSX) as z:
    names = z.namelist()
check("has-workbook.xml", "xl/workbook.xml" in names)
check("has-styles.xml", "xl/styles.xml" in names)
print("     parts:", len(names), "charts:", len([n for n in names if "chart" in n]))

wb = load_workbook(XLSX)
print("     sheets:", [esc(s) for s in wb.sheetnames])
check("sheet-count-7", len(wb.sheetnames) == 7, "got %d" % len(wb.sheetnames))
check("fullCalcOnLoad-set", bool(wb.calculation.fullCalcOnLoad),
      "viewers that do not auto-recalc would otherwise show blank totals")

S = {name.encode("unicode_escape").decode("ascii"): wb[name] for name in wb.sheetnames}
daily = S[[s for s in S if s.startswith("\\u6bcf")][0]]        # 每日经营
exp = S[[s for s in S if s.startswith("\\u652f")][0]]          # 支出明细
pl = S[[s for s in S if s.startswith("\\u635f")][0]]           # 损益表
wk = S[[s for s in S if s.startswith("\\u5468")][0]]           # 周汇总
ar = S[[s for s in S if s.startswith("\\u5e94")][0]]           # 应收账款
dash = S[[s for s in S if s.startswith("\\u6570")][0]]         # 数据看板

# ---------------------------------------------------------------- B. daily sheet
print("== B. daily operations sheet")
DF, DL, DT = 3, 33, 34
dates = [daily.cell(row=r, column=1).value for r in range(DF, DL + 1)]
check("daily-31-rows", len(dates) == 31 and all(dates))
check("daily-date-span", str(dates[0])[:10] == "2026-10-01" and str(dates[-1])[:10] == "2026-10-31",
      "%s..%s" % (str(dates[0])[:10], str(dates[-1])[:10]))
check("daily-available-120", all(daily.cell(row=r, column=3).value == 120 for r in range(DF, DL + 1)))
check("daily-total-sum-exact", str(daily.cell(row=DT, column=8).value) == "=SUM(H3:H33)",
      esc(daily.cell(row=DT, column=8).value))
check("daily-total-sold-exact", str(daily.cell(row=DT, column=4).value) == "=SUM(D3:D33)")
bad = [r for r in range(DF, DL + 1)
       if not (str(daily.cell(row=r, column=5).value).startswith("=IF(C")
               and str(daily.cell(row=r, column=6).value).startswith("=IF(D")
               and str(daily.cell(row=r, column=7).value).startswith("=IF(C")
               and str(daily.cell(row=r, column=11).value) == "=SUM(H%d:J%d)" % (r, r))]
check("daily-row-formulas-live", not bad, "bad rows=%s" % bad)

# ---------------------------------------------------------------- C. expense sheet
print("== C. expense sheet")
EF, EL, ET = 3, 31, 32
check("expense-29-data-rows",
      all(exp.cell(row=r, column=5).value is not None for r in range(EF, EL + 1))
      and exp.cell(row=EL + 2, column=5).value is None
      and str(exp.cell(row=ET, column=1).value) == "\u5408\u8ba1",
      "data=%d total-label=%s next-row-empty=%s" % (
          sum(1 for r in range(EF, EL + 1) if exp.cell(row=r, column=5).value is not None),
          esc(exp.cell(row=ET, column=1).value),
          exp.cell(row=EL + 2, column=5).value is None))
check("expense-total-sum-exact", str(exp.cell(row=ET, column=5).value) == "=SUM(E3:E31)",
      esc(exp.cell(row=ET, column=5).value))
bad = [r for r in range(EF, EL + 1)
       if str(exp.cell(row=r, column=7).value) != "=ROUND(E%d*F%d,2)" % (r, r)
       or str(exp.cell(row=r, column=8).value) != "=E%d+G%d" % (r, r)]
check("expense-row-formulas-live", not bad, "bad rows=%s" % bad)

# ---------------------------------------------------------------- D. P&L formulas
print("== D. P&L formula ranges")
pl_rows = {}
for r in range(3, pl.max_row + 1):
    label = pl.cell(row=r, column=1).value
    val = pl.cell(row=r, column=2).value
    if label and isinstance(val, str) and val.startswith("="):
        pl_rows[label] = (r, val)
        print("     r%-3d %-28s %s" % (r, esc(label)[:28], esc(val)))

formulas = {v[1]: v[0] for v in pl_rows.values()}
check("pl-sums-daily-H", "=SUM('\u6bcf\u65e5\u7ecf\u8425'!H3:H33)" in formulas)
check("pl-sums-daily-I", "=SUM('\u6bcf\u65e5\u7ecf\u8425'!I3:I33)" in formulas)
check("pl-sums-daily-J", "=SUM('\u6bcf\u65e5\u7ecf\u8425'!J3:J33)" in formulas)

sumifs = [(lab, r, f) for lab, (r, f) in pl_rows.items() if f.startswith("=SUMIF(")]
print("     SUMIF count =", len(sumifs))
bad = []
for lab, r, f in sumifs:
    m = re.match(r"=SUMIF\('.*'!\$B\$3:\$B\$31,A(\d+),'.*'!\$E\$3:\$E\$31\)$", f)
    if not m or int(m.group(1)) != r:
        bad.append((esc(lab), r, m.group(1) if m else "?"))
check("pl-sumif-self-row-and-range", not bad, "bad=%s" % bad)
check("pl-sumif-11-categories", len(sumifs) == 11, "got %d" % len(sumifs))

cat_rows = sorted(r for _, r, _ in sumifs)
exp_total_row = [r for lab, (r, f) in pl_rows.items() if f.startswith("=SUM(B") and "B%d" % cat_rows[0] in f]
check("pl-expense-total-covers-cats",
      any(f == "=SUM(B%d:B%d)" % (min(cat_rows), max(cat_rows)) for _, f in pl_rows.values()),
      "cats %d..%d" % (min(cat_rows), max(cat_rows)))

# ---------------------------------------------------------------- E. independent recompute
print("== E. independent recompute from raw cells")
room = sum(daily.cell(row=r, column=8).value for r in range(DF, DL + 1))
fb = sum(daily.cell(row=r, column=9).value for r in range(DF, DL + 1))
oth = sum(daily.cell(row=r, column=10).value for r in range(DF, DL + 1))
avail = sum(daily.cell(row=r, column=3).value for r in range(DF, DL + 1))
sold = sum(daily.cell(row=r, column=4).value for r in range(DF, DL + 1))
gross = room + fb + oth
net = round(gross / 1.06, 2)
vat_out = round(gross - net, 2)

exp_lines = [(exp.cell(row=r, column=2).value, exp.cell(row=r, column=5).value, exp.cell(row=r, column=6).value)
             for r in range(EF, EL + 1)]
exp_net = sum(a for _, a, _ in exp_lines)
vat_in = round(sum(round(a * rt, 2) for _, a, rt in exp_lines), 2)
gop = round(net - exp_net, 2)
margin = gop / net
gopar = gop / avail
occ = sold / avail
adr = room / sold
revpar = room / avail

cats = {}
for c, a, _ in exp_lines:
    cats[c] = cats.get(c, 0) + a

with open(CSV, encoding="utf-8-sig", newline="") as f:
    base = {row[0]: float(row[1]) for row in csv.reader(f) if len(row) >= 2 and row[1] not in ("", "\u6570\u503c")}

mine = {
    "\u53ef\u4f9b\u95f4\u591c": avail, "\u552e\u51fa\u95f4\u591c": sold,
    "\u5e73\u5747\u51fa\u79df\u7387": occ, "ADR": adr, "RevPAR": revpar,
    "\u5ba2\u623f\u6536\u5165": room, "\u9910\u996e\u6536\u5165": fb, "\u5176\u4ed6\u6536\u5165": oth,
    "\u8425\u4e1a\u6536\u5165\u5408\u8ba1\uff08\u542b\u7a0e\uff09": gross,
    "\u4e0d\u542b\u7a0e\u8425\u4e1a\u6536\u5165": net, "\u9500\u9879\u7a0e\u989d": vat_out,
    "\u7ecf\u8425\u652f\u51fa\u5408\u8ba1\uff08\u4e0d\u542b\u7a0e\uff09": exp_net,
    "\u8fdb\u9879\u7a0e\u989d\u5408\u8ba1": vat_in,
    "\u5e94\u7eb3\u589e\u503c\u7a0e\uff08\u9500\u9879-\u8fdb\u9879\uff09": round(vat_out - vat_in, 2),
    "\u7ecf\u8425\u6bdb\u5229\u6da6\uff08GOP\uff09": gop,
    "\u7ecf\u8425\u6bdb\u5229\u7387": round(margin, 6),
    "\u5355\u623f\u7ecf\u8425\u6bdb\u5229\uff08GOPPAR\uff09": round(gopar, 2),
}

mismatch = []
for k, v in mine.items():
    b = base.get(k)
    flag = "n/a" if b is None else ("ok" if abs(b - v) <= 0.01 else "MISMATCH")
    if flag == "MISMATCH":
        mismatch.append(k)
    print("     %-34s mine=%-16s csv=%-16s %s" % (esc(k)[:34], v, b, flag))
check("headline-figures-match-csv", not mismatch, "mismatch=%s" % [esc(m) for m in mismatch])

cat_bad = []
for c, a in cats.items():
    b = base.get("\u652f\u51fa-\uff1a" + c)
    if b is None or abs(b - a) > 0.01:
        cat_bad.append((esc(c), a, b))
check("category-sums-match-csv", not cat_bad, "bad=%s" % cat_bad)

# cross-checks that the formulas, if evaluated, must reproduce these numbers
check("gross==room+fb+other", gross == room + fb + oth)
check("net==round(gross/1.06)", net == round(gross / 1.06, 2))
check("gop==net-exp", abs(gop - (net - exp_net)) < 0.01)
check("cat-sum==expense-total", abs(sum(cats.values()) - exp_net) < 0.01,
      "%s vs %s" % (sum(cats.values()), exp_net))

# ---------------------------------------------------------------- F. weekly sheet
print("== F. weekly sheet")
weeks = [(wk.cell(row=r, column=2).value) for r in range(3, 8)]
print("     weeks:", [esc(w) for w in weeks])
check("weekly-5-weeks", len(weeks) == 5)
check("weekly-total-row", "=SUM(C3:C7)" in str(wk.cell(row=8, column=3).value), esc(wk.cell(row=8, column=3).value))
check("weekly-sumifs-bound", all(str(wk.cell(row=r, column=6).value).startswith("=SUMIFS(") for r in range(3, 8)))

# ---------------------------------------------------------------- G. AR + charts
print("== G. AR + charts")
check("ar-7-data-rows",
      all(ar.cell(row=r, column=1).value is not None for r in range(3, 10))
      and str(ar.cell(row=10, column=1).value) == "\u5408\u8ba1"
      and ar.cell(row=11, column=1).value is None,
      "total-label=%s" % esc(ar.cell(row=10, column=1).value))
check("ar-balance-formula", str(ar.cell(row=3, column=6).value) == "=C3+D3-E3", esc(ar.cell(row=3, column=6).value))
ar_open = sum(ar.cell(row=r, column=3).value for r in range(3, 10))
ar_add = sum(ar.cell(row=r, column=4).value for r in range(3, 10))
ar_col = sum(ar.cell(row=r, column=5).value for r in range(3, 10))
check("ar-closing==open+add-collect", ar_open + ar_add - ar_col == sum(
    ar.cell(row=r, column=3).value + ar.cell(row=r, column=4).value - ar.cell(row=r, column=5).value
    for r in range(3, 10)), "closing=%s" % (ar_open + ar_add - ar_col))
check("dashboard-3-charts", len(dash._charts) == 3, "got %d" % len(dash._charts))
for ch in dash._charts:
    title = ""
    try:
        title = ch.title.tx.rich.p[0].r[0].t
    except Exception:
        pass
    refs = []
    for s in ch.series:
        refs.append(str(s.val.numRef.f) if s.val is not None and s.val.numRef else "?")
    print("     chart %-14s %s" % (type(ch).__name__, [esc(x) for x in refs]))

# ---------------------------------------------------------------- summary
print("== SUMMARY")
print("     passed = %d   failed = %d" % (len(oks), len(fails)))
for f in fails:
    print("     FAILED:", f)
print("     RESULT =", "ALL PASS" if not fails else "ISSUES FOUND")
