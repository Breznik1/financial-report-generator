# -*- coding: utf-8 -*-
"""Rebuild the 4 data-table pages (income, vacancy, delinquency, rent roll) of an
   existing report PDF in the blue table style, extracting the data straight from
   the PDF, and splice them back in keeping every other page unchanged."""
import fitz, os, html, subprocess, sys

SRC = r"C:\Users\user\Downloads\11-12 44th Drive Q2 2026 Financial Report.pdf"
OUTDIR = r"C:\Users\user\claude\Financial report generator\Q2\11-12 44th Drive"
CHROME = r"C:\Program Files\Google\Chrome\Application\chrome.exe"
WORK = os.path.join(OUTDIR, "_work")
os.makedirs(WORK, exist_ok=True)
sys.path.insert(0, r"C:\Users\user\claude\Financial report generator")
import sbt_build  # for CSS + styling classes
CSS = sbt_build.CSS

doc = fitz.open(SRC)

def esc(s):
    return html.escape("" if s is None else str(s)).strip()

def lines_of(page, ytol=3):
    """Cluster ALL spans into visual rows by y (this PDF emits each cell as its
       own line at the same y, so we must regroup them)."""
    spans = []
    for b in page.get_text("dict")["blocks"]:
        for ln in b.get("lines", []):
            for s in ln.get("spans", []):
                if s["text"].strip():
                    spans.append((s["bbox"][1], s["bbox"][0], s["bbox"][2], s["text"]))
    spans.sort()  # by y, then x
    rows, cur, anchor = [], [], None
    for y, x0, x1, t in spans:
        if anchor is None or abs(y - anchor) <= ytol:
            cur.append((x0, x1, t))
            anchor = y if anchor is None else anchor
        else:
            rows.append((round(anchor), sorted(cur)))
            cur, anchor = [(x0, x1, t)], y
    if cur:
        rows.append((round(anchor), sorted(cur)))
    return rows

def cellize(spans, cols):
    """Assign spans to columns. cols = list of (lo, hi). Returns list of joined text per column."""
    out = ["" for _ in cols]
    for x0, x1, t in spans:
        cx = (x0 + x1) / 2
        best, bd = None, 1e9
        for i, (lo, hi) in enumerate(cols):
            if lo <= cx <= hi:
                best = i; break
            d = min(abs(cx - lo), abs(cx - hi))
            if d < bd:
                bd, best = d, i
        out[best] = (out[best] + " " + t).strip()
    return out

def tbl_html(header, rows, aligns):
    """aligns = list of 'l'/'r' per column (text cols left, money cols right)."""
    th = "".join(('<th class="l">%s</th>' if aligns[i] == "l" else "<th>%s</th>") % esc(h)
                 for i, h in enumerate(header))
    body = ""
    for cls, cells in rows:
        tds = ""
        for i, c in enumerate(cells):
            klass = ' class="l"' if aligns[i] == "l" else ""
            tds += "<td%s>%s</td>" % (klass, esc(c))
        body += '<tr class="%s">%s</tr>' % (cls, tds)
    return '<table class="grid"><thead><tr>%s</tr></thead><tbody>%s</tbody></table>' % (th, body)

def page_html(title_block, table, footer_center, footer_right, align="center"):
    rt = '<div class="rtitle"%s>%s</div>' % ('' if align == "center" else ' style="text-align:left"', title_block)
    return ('<div class="page data"><div class="pad">%s%s</div>'
            '<div class="secfoot">%s</div><div class="pgnum">%s</div></div>'
            % (rt, table, esc(footer_center), esc(footer_right)))

pages_html = []

# ---------------- INCOME (page 3) ----------------
def build_income():
    cols = [(40, 248), (248, 320), (330, 402), (410, 486), (498, 570)]
    rows = []
    for y, spans in lines_of(doc[3]):
        if y < 118:  # title + header band
            continue
        cells = cellize(spans, cols)
        label = cells[0].strip()
        if not label:
            continue
        nums = cells[1:]
        has_num = any(n.strip() for n in nums)
        up = label.upper()
        if not has_num:
            cls = "head"
        elif up.startswith(("TOTAL", "NET")):
            cls = "total"
        else:
            cls = ""
        rows.append((cls, cells))
    title = ('<div class="t">Q2 2026 Income Statement</div>'
             '<div class="s">11-12 44th Drive Retail Holding LLC</div>'
             '<div class="s">Period = Apr 2026-Jun 2026</div>'
             '<div class="s">Book = Cash ; Tree = YSI Standard Income Statement</div>')
    t = tbl_html(["ACCOUNT", "Apr 2026", "May 2026", "Jun 2026", "Total"], rows, ["l","r","r","r","r"])
    return page_html(title, t, "Page 1 of 1", "Page 2")

# ---------------- DELINQUENCY (page 5) ----------------
def build_delq():
    cols = [(40, 190), (190, 262), (262, 300), (300, 335), (335, 373), (373, 405),
            (405, 442), (442, 490), (492, 527), (527, 565)]
    rows = []
    for y, spans in lines_of(doc[5]):
        if y < 104:  # title + 2-row header
            continue
        if y > 720:  # footer
            continue
        cells = cellize(spans, cols)
        prop, tenant = cells[0].strip(), cells[1].strip()
        has_num = any(cells[i].strip() for i in range(3, 10))
        if prop.startswith("Grand Total") or cells[0].strip().startswith("Grand Total"):
            rows.append(("grand", cells)); continue
        if tenant:                        # a tenant data row
            rows.append(("", cells)); continue
        if prop and has_num:              # property subtotal row
            rows.append(("total", cells)); continue
        if prop and not has_num:          # property section header row
            rows.append(("head", cells)); continue
    title = ('<div class="t">Aged Receivable</div>'
             '<div class="s">Property =  11-12 44th Drive Retail Holding LLC   Month From: 06/2026</div>')
    t = tbl_html(["Property", "Tenant", "Status", "Current Owed", "0-30 Owed", "31-60 Owed",
                  "61-90 Owed", "Over 90 Owed", "Pre-Payments", "Total Owed"], rows,
                 ["l","l","l","r","r","r","r","r","r","r"])
    return page_html(title, t, "Page 1 of 1", "Page 4", align="left")

# ---------------- RENT ROLL (page 6) ----------------
def build_rentroll():
    cols = [(40, 105), (105, 138), (138, 250), (250, 292), (292, 330), (330, 372),
            (372, 412), (412, 463), (463, 511), (511, 562)]
    rows = []
    for y, spans in lines_of(doc[6]):
        if y < 104:
            continue
        if y > 730:
            continue
        cells = cellize(spans, cols)
        unit = cells[0].strip()
        if not unit:
            continue
        if unit.startswith("Grand Total"):
            rows.append(("grand", cells)); continue
        if unit.startswith("Total") or unit in ("Parking", "Commercial", "Residential"):
            rows.append(("total" if unit.startswith("Total") else "head", cells)); continue
        if unit.startswith("11-12"):       # property section header
            rows.append(("head", cells)); continue
        rows.append(("", cells))
    title = ('<div class="t">NY RentRoll Report</div>'
             '<div class="s">Property =  11-12 44th Drive Retail Holding LLC</div>'
             '<div class="s">AsofDate: 06/2026 To: 06/2026</div>')
    t = tbl_html(["Unit", "Sqft", "Name", "Lease Type", "Move In", "Lease From", "Lease To",
                  "Market Rent", "Tenant Rent", "Sec Deposit"], rows,
                 ["l","r","l","l","l","l","l","r","r","r"])
    return page_html(title, t, "Page 1 of 1", "Page 5")

# ---------------- VACANCY (page 4) - empty for this property ----------------
def build_vacancy():
    hdr = ["Unit", "Unit Type", "Future Tenant", "Rent", "Market Rent", "Deposit",
           "Days Vacant", "Loss to Rent", "Move In", "Lease From", "Lease To", "Rent Ready", "Available On"]
    blocks = ""
    for asof in ("04/30/2026", "05/31/2026", "06/30/2026"):
        rows = [("head", ["11-12 44th Drive Retail Holding LLC - Vacant Unrented Ready"] + [""] * 12),
                ("total", ["Total"] + [""] + ["0 Units", "0.00", "0.00"] + [""] * 8),
                ("total", ["Grand Total Count"] + [""] + ["0 Units", "0.00", "0.00"] + [""] * 8)]
        blocks += ('<div class="vac-title">Unit Vacancy</div>'
                   '<div class="vac-sub">All Selected Properties</div>'
                   '<div class="vac-sub">As Of: %s</div>' % asof) + tbl_html(hdr, rows, ["l","l","l","r","r","r","r","r","l","l","l","l","l"])
    blocks += '<div style="margin-top:12px;font-weight:bold;font-size:8.5pt">*Loss to rent, Q2 2026: &nbsp; $0.00</div>'
    return ('<div class="page data"><div class="pad">%s</div>'
            '<div class="secfoot">Page 1 of 1</div><div class="pgnum">Page 3</div></div>' % blocks)

pages_html = [build_income(), build_vacancy(), build_delq(), build_rentroll()]
HTML = '<!doctype html><html><head><meta charset="utf-8"><style>%s</style></head><body>%s</body></html>' % (CSS, "".join(pages_html))
hp = os.path.join(WORK, "tables.html")
open(hp, "w", encoding="utf-8").write(HTML)
pp = os.path.join(WORK, "tables.pdf")
if os.path.exists(pp):
    os.remove(pp)
subprocess.run([CHROME, "--headless=new", "--disable-gpu", "--no-sandbox", "--no-pdf-header-footer",
                "--print-to-pdf=" + pp, "file:///" + hp.replace("\\", "/")], check=True, capture_output=True)

# reassemble: original 0,1,2 + new 4 pages + original 7..end
new = fitz.open(pp)
out = fitz.open()
out.insert_pdf(doc, from_page=0, to_page=2)     # cover, TOC, Summary
out.insert_pdf(new)                              # income, vacancy, delinquency, rent roll (blue)
out.insert_pdf(doc, from_page=7, to_page=doc.page_count - 1)  # trailing + bank exhibits
outpath = os.path.join(OUTDIR, "11-12 44th Drive Q2 2026 Financial Report.pdf")
out.save(outpath, deflate=True, garbage=3)
print("pages:", out.page_count, "-> ", outpath)
