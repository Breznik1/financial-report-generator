# -*- coding: utf-8 -*-
"""Recolor the gray table header bars of an existing report PDF to the teal
   house style (teal fill + white text). Everything else is left untouched."""
import fitz, sys, os, re

TEAL = (8 / 255.0, 78 / 255.0, 97 / 255.0)       # #084E61  header fill
TEAL_LIGHT = (231 / 255.0, 237 / 255.0, 238 / 255.0)  # #e7edee shaded subtotal fill
WHITE = (1, 1, 1)
MONEY = re.compile(r"\d[\d,]*\.\d\d")            # a dollar amount -> data/subtotal row, not a header

src = sys.argv[1]
out = sys.argv[2] if len(sys.argv) > 2 else src.replace(".pdf", " (blue tables).pdf")
doc = fitz.open(src)
headers = subs = 0
for page in doc:
    pw = page.rect.width
    # find wide, short gray bars (1- or 2-row headers or shaded subtotal rows);
    # exclude tall full-table background blocks (hundreds of pt tall).
    bars = []
    for dr in page.get_drawings():
        f = dr.get("fill")
        r = dr["rect"]
        if not f or len(f) < 3:
            continue
        grayish = 0.74 <= f[0] <= 0.86 and abs(f[0] - f[1]) < 0.03 and abs(f[1] - f[2]) < 0.03
        if grayish and r.width > pw * 0.45 and 6 < r.height < 48:
            bars.append(r)
    if not bars:
        continue
    td = page.get_text("dict")

    def spans_in(rect):
        out_ = []
        for b in td["blocks"]:
            for ln in b.get("lines", []):
                for s in ln.get("spans", []):
                    sb = fitz.Rect(s["bbox"])
                    if sb.y0 >= rect.y0 - 2 and sb.y1 <= rect.y1 + 2 and sb.intersects(rect):
                        out_.append(s)
        return out_

    jobs = []  # (rect, is_header, [spans])
    for r in bars:
        sp = spans_in(r)
        is_header = not any(MONEY.search(s["text"]) for s in sp)  # headers carry no $ amounts
        jobs.append((r, is_header, sp))
    # paint fills first
    sh_h = page.new_shape(); sh_s = page.new_shape()
    for r, is_header, sp in jobs:
        (sh_h if is_header else sh_s).draw_rect(r)
    sh_h.finish(fill=TEAL, color=TEAL)
    sh_s.finish(fill=TEAL_LIGHT, color=TEAL_LIGHT)
    sh_h.commit(); sh_s.commit()
    # redraw the covered text: header -> white, shaded subtotal -> teal (both bold-aware)
    for r, is_header, sp in jobs:
        col = WHITE if is_header else TEAL
        for s in sp:
            bold = bool(s["flags"] & 16)
            page.insert_text(s["origin"], s["text"], fontsize=s["size"],
                             fontname="hebo" if bold else "helv", color=col)
        if is_header:
            headers += 1
        else:
            subs += 1

doc.save(out, deflate=True, garbage=3)
print("recolored %d header bars + %d shaded subtotal rows -> %s" % (headers, subs, out))
