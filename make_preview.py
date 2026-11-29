# -*- coding: utf-8 -*-
"""Render a PNG preview of the mock hotel ledger (daily revenue + expense mix).

Reads the produced xlsx for daily raw values and the CSV for the expense mix,
so the picture is derived from the same verified numbers.
Console output is ASCII only.
"""

import csv
import glob
import os

from openpyxl import load_workbook
from PIL import Image, ImageDraw, ImageFont

HERE = os.path.dirname(os.path.abspath(__file__))
XLSX = glob.glob(os.path.join(HERE, "*.xlsx"))[0]
CSV = glob.glob(os.path.join(HERE, "*.csv"))[0]
OUT = os.path.join(HERE, "\u8d26\u76ee\u770b\u677f\u9884\u89c8.png")

FONTS = ["C:/Windows/Fonts/msyh.ttc", "C:/Windows/Fonts/msyhbd.ttc",
         "C:/Windows/Fonts/simhei.ttf", "C:/Windows/Fonts/arial.ttf"]


def load_font(size):
    for path in FONTS:
        if os.path.exists(path):
            try:
                return ImageFont.truetype(path, size)
            except Exception:
                continue
    return ImageFont.load_default()


wb = load_workbook(XLSX)
daily = [ws for ws in wb.worksheets if ws.title.startswith("\u6bcf")][0]
days, room, fb, oth = [], [], [], []
for r in range(3, 34):
    d = daily.cell(row=r, column=1).value
    days.append("%d" % d.day)
    room.append(daily.cell(row=r, column=8).value)
    fb.append(daily.cell(row=r, column=9).value)
    oth.append(daily.cell(row=r, column=10).value)

with open(CSV, encoding="utf-8-sig", newline="") as f:
    rows = [r for r in csv.reader(f) if r]
headline = {r[0]: r[1] for r in rows[1:] if len(r) >= 2}
cats = [(r[0].replace("\u652f\u51fa-\uff1a", ""), float(r[1]))
        for r in rows[1:] if r and r[0].startswith("\u652f\u51fa-\uff1a")]
cats.sort(key=lambda x: -x[1])

W, H = 1560, 820
BG = (255, 255, 255)
INK = (32, 42, 58)
GREY = (140, 148, 160)
C_ROOM, C_FB, C_OTH = (47, 85, 151), (237, 125, 49), (165, 165, 165)
C_BAR = (68, 114, 196)

img = Image.new("RGB", (W, H), BG)
dr = ImageDraw.Draw(img)
f_title = load_font(28)
f_sub = load_font(16)
f_lab = load_font(15)
f_small = load_font(13)
f_bold = load_font(16)

dr.text((44, 26), "\u4e91\u6f9c\u56fd\u9645\u9152\u5e97 \u2014 \u8d26\u76ee\u770b\u677f\uff08\u865a\u62df\u6f14\u793a\u6570\u636e\uff09", font=f_title, fill=INK)
dr.text((46, 66), "2026-10-01 \u81f3 2026-10-31   |   \u542b\u7a0e\u6536\u5165 %s \u5143   |   GOP %s \u5143   |   \u6bdb\u5229\u7387 %s   |   \u51fa\u79df\u7387 %s   |   ADR %s   |   RevPAR %s"
        % ("{:,}".format(int(float(headline["\u8425\u4e1a\u6536\u5165\u5408\u8ba1\uff08\u542b\u7a0e\uff09"]))),
           "{:,.0f}".format(float(headline["\u7ecf\u8425\u6bdb\u5229\u6da6\uff08GOP\uff09"])),
           "%.1f%%" % (float(headline["\u7ecf\u8425\u6bdb\u5229\u7387"]) * 100),
           "%.1f%%" % (float(headline["\u5e73\u5747\u51fa\u79df\u7387"]) * 100),
           "{:,.0f}".format(float(headline["ADR"])),
           "{:,.0f}".format(float(headline["RevPAR"]))),
        font=f_sub, fill=GREY)

# ---------------- panel 1: stacked daily revenue
P1L, P1T, P1R, P1B = 90, 180, 880, 720
totals = [sum(x) for x in zip(room, fb, oth)]
ymax = max(totals) * 1.15
dr.line([(P1L, P1B), (P1R, P1B)], fill=GREY, width=1)
for frac in (0.25, 0.5, 0.75, 1.0):
    y = P1B - (P1B - P1T) * frac
    dr.line([(P1L, y), (P1R, y)], fill=(232, 236, 244), width=1)
    dr.text((P1L - 12, y - 8), "{:,.0f}".format(ymax * frac), font=f_small, fill=GREY, anchor="ra")

bw = (P1R - P1L) / len(days)
for i, (a, b, c) in enumerate(zip(room, fb, oth)):
    x = P1L + i * bw
    y = P1B
    for val, col in ((a, C_ROOM), (b, C_FB), (c, C_OTH)):
        h = (P1B - P1T) * val / ymax
        y -= h
        dr.rectangle([x + 1.5, y, x + bw - 2.5, P1B if col == C_OTH and False else y + h], fill=col)
    if i % 2 == 0:
        dr.text((x + bw / 2, P1B + 8), days[i], font=f_small, fill=GREY, anchor="ma")
dr.text(((P1L + P1R) / 2, P1B + 34), "\u65e5\u671f\uff0810 \u6708\uff09", font=f_small, fill=GREY, anchor="ma")

dr.text((P1L, 130), "\u6bcf\u65e5\u6536\u5165\u6784\u6210\uff08\u542b\u7a0e\uff09", font=f_bold, fill=INK)
lx = P1R - 320
for name, col in (("\u5ba2\u623f", C_ROOM), ("\u9910\u996e", C_FB), ("\u5176\u4ed6", C_OTH)):
    dr.rectangle([lx, 137, lx + 16, 151], fill=col)
    dr.text((lx + 22, 131), name, font=f_lab, fill=INK)
    lx += 100

# ---------------- panel 2: expense mix
P2L, P2T, P2R = 1060, 200, 1370
cmaxtot = sum(v for _, v in cats)
dr.text((980, 130), "\u7ecf\u8425\u652f\u51fa\u7ed3\u6784\uff08\u4e0d\u542b\u7a0e\uff0c\u5408\u8ba1 %s \u5143\uff09"
        % "{:,.0f}".format(cmaxtot), font=f_bold, fill=INK)
rowh = 42
for i, (name, val) in enumerate(cats):
    y = P2T + i * rowh
    dr.text((P2L - 100, y - 1), name, font=f_lab, fill=INK)
    w = (P2R - P2L) * val / cats[0][1]
    dr.rectangle([P2L, y, P2L + w, y + 20], fill=C_BAR)
    dr.text((P2L + w + 8, y - 1), "{:,.0f}  ({:.1f}%)".format(val, val / cmaxtot * 100),
            font=f_small, fill=GREY)

dr.line([(44, 766), (W - 44, 766)], fill=(220, 226, 236), width=1)
dr.text((44, 776), "\u7531 build_hotel_ledger.py \u751f\u6210\uff0c\u6570\u636e\u4e3a\u865a\u6784\u6f14\u793a\uff1b\u6240\u6709\u5408\u8ba1\u4e3a\u6d3b\u516c\u5f0f\u3002",
        font=f_small, fill=GREY)

img.save(OUT)
print("OK preview =", os.path.basename(OUT).encode("unicode_escape").decode("ascii"),
      img.size, "cats=%d days=%d" % (len(cats), len(days)))
