# -*- coding: utf-8 -*-
"""Render a Markdown summary of the mock hotel ledger from the verification CSV."""

import csv
import os

HERE = os.path.dirname(os.path.abspath(__file__))
CSV = os.path.join(HERE, "\u8d26\u76ee\u6821\u9a8c\u57fa\u51c6.csv")
OUT = os.path.join(HERE, "\u8d26\u76ee\u6458\u8981.md")

with open(CSV, encoding="utf-8-sig", newline="") as f:
    rows = [r for r in csv.reader(f) if r]

head, body = rows[0], rows[1:]

MONEY_KEYS = ("\u6536\u5165", "\u652f\u51fa", "\u5229\u6da6", "\u7a0e\u989d", "\u5e94\u7eb3", "ADR", "RevPAR", "GOPPAR")

# rebuild the canonical hotel name/period without relying on console encoding
with open(os.path.join(HERE, "hotel-meta.txt"), encoding="utf-8") as f:
    meta = dict(line.rstrip("\n").split("=", 1) for line in f if "=" in line)

lines = []
lines.append("# %s \u2014 \u8d26\u76ee\u6458\u8981\uff08\u865a\u62df\u6f14\u793a\u6570\u636e\uff09" % meta["hotel"])
lines.append("")
lines.append("> **\u6570\u636e\u58f0\u660e**\uff1a\u672c\u8d26\u76ee\u8868\u4e3a**\u865a\u6784\u6f14\u793a\u6570\u636e**\uff0c\u9152\u5e97\u3001\u5ba2\u6237\u3001\u4f9b\u5e94\u5546\u5747\u4e3a\u865a\u6784\uff0c"
             "\u4e0d\u5bf9\u5e94\u4efb\u4f55\u771f\u5b9e\u4e3b\u4f53\uff0c\u4e0d\u53ef\u7528\u4e8e\u7533\u62a5\u3001\u5ba1\u8ba1\u6216\u7a0e\u52a1\u7528\u9014\u3002")
lines.append("")
lines.append("| \u9879\u76ee | \u5185\u5bb9 |")
lines.append("|---|---|")
lines.append("| \u9152\u5e97 | %s\uff08\u865a\u6784\uff09|" % meta["hotel"])
lines.append("| \u8d26\u671f | %s |" % meta["period"])
lines.append("| \u5ba2\u623f\u6570 | %s \u95f4 |" % meta["keys"])
lines.append("| \u5e01\u79cd | \u4eba\u6c11\u5e01 CNY |")
lines.append("")
lines.append("## 1. \u5173\u952e\u6307\u6807")
lines.append("")
lines.append("| \u6307\u6807 | \u6570\u503c | \u53e3\u5f84 |")
lines.append("|---|---:|---|")


def fmt(v, basis=""):
    try:
        n = float(v)
    except ValueError:
        return v
    if basis == "\u95f4\u591c":
        return "{:,.0f}".format(n)
    if n != 0 and abs(n) < 1:
        return "%.2f%%" % (n * 100)
    return "{:,.2f}".format(n)


cat_rows = []
for r in body:
    key, val, basis = r[0], r[1], (r[2] if len(r) > 2 else "")
    if key.startswith("\u652f\u51fa-\uff1a"):
        cat_rows.append((key.replace("\u652f\u51fa-\uff1a", ""), val))
        continue
    lines.append("| %s | %s | %s |" % (key, fmt(val, basis), basis))

lines.append("")
lines.append("## 2. \u652f\u51fa\u7ed3\u6784\uff08\u4e0d\u542b\u7a0e\uff09")
lines.append("")
lines.append("| \u7c7b\u522b | \u91d1\u989d\uff08\u5143\uff09 | \u5360\u6bd4 |")
lines.append("|---|---:|---:|")
tot = sum(float(v) for _, v in cat_rows) or 1.0
for name, val in sorted(cat_rows, key=lambda x: -float(x[1])):
    lines.append("| %s | %s | %.1f%% |" % (name, "{:,.2f}".format(float(val)), float(val) / tot * 100))

lines.append("")
lines.append("## 3. \u8ba1\u91cf\u53e3\u5f84")
lines.append("")
lines.append("- \u6536\u5165\u4e3a**\u542b\u7a0e**\u53e3\u5f84\uff1b\u6309\u751f\u6d3b\u670d\u52a1 6% \u4ef7\u7a0e\u5206\u79bb\uff0c\u4e0d\u542b\u7a0e\u6536\u5165 = \u542b\u7a0e\u6536\u5165 / 1.06\u3002")
lines.append("- \u652f\u51fa\u5747\u4e3a**\u4e0d\u542b\u7a0e**\u91d1\u989d\uff1b\u8fdb\u9879\u7a0e\u989d\u6309\u884c\u81ea\u8eab\u7a0e\u7387\u8ba1\u63d0"
             "\uff08\u8d27\u7269 13%\u3001\u6c34\u6c14 9%\u3001\u670d\u52a1 6%\u3001\u4eba\u5de5\u4e0e\u6298\u65e7 0%\uff09\u3002")
lines.append("- \u589e\u503c\u7a0e\u4e3a\u4ef7\u5916\u7a0e\uff1a\u5e94\u7eb3\u589e\u503c\u7a0e = \u9500\u9879 - \u8fdb\u9879\uff0c\u4ec5\u4f5c\u53c2\u8003\u5217\u793a\uff0c\u4e0d\u5728 GOP \u4e2d\u91cd\u590d\u6263\u51cf\u3002")
lines.append("- \u5de5\u4f5c\u7c3f\u5185\u6240\u6709\u5408\u8ba1\u5747\u4e3a**\u6d3b\u516c\u5f0f**\uff08SUM / SUMIF / SUMIFS\uff09\uff0c\u65e0\u786c\u7f16\u7801\u5408\u8ba1\u503c\u3002")
lines.append("")

with open(OUT, "w", encoding="utf-8") as f:
    f.write("\n".join(lines))

print("OK markdown =", os.path.basename(OUT), "rows =", len(body), "categories =", len(cat_rows))
