# -*- coding: utf-8 -*-
"""HTML build + Chrome render + Excel export + PDF merge for the report.
   Called by generate_report.py; kept standalone (no circular imports)."""
import os, html, datetime, tempfile, subprocess

TEAL, TEAL_LIGHT, RED = "#084E61", "#CCDADD", "#c0504d"


def money(v, blank_zero=False):
    if v is None or v == "":
        return ""
    try:
        v = float(v)
    except (TypeError, ValueError):
        return html.escape(str(v))
    if blank_zero and abs(v) < 0.005:
        return ""
    s = "{:,.2f}".format(abs(v))
    return "(%s)" % s if v < 0 else s


def num0(v):
    if v is None or v == "":
        return ""
    try:
        return "{:,.0f}".format(float(v))
    except (TypeError, ValueError):
        return html.escape(str(v))


def datestr(v):
    if v is None or v == "":
        return ""
    if isinstance(v, (datetime.datetime, datetime.date)):
        return "%d/%d/%d" % (v.month, v.day, v.year)
    return html.escape(str(v))


def esc(v):
    return html.escape("" if v is None else str(v))


CSS = """
* { box-sizing: border-box; margin: 0; padding: 0; }
@page { size: 8.5in 11in; margin: 0; }
html, body { width: 8.5in; }
body { font-family: 'Times New Roman', Georgia, serif; color: #1a1a1a;
       font-variant-numeric: lining-nums; font-feature-settings: 'lnum' 1, 'tnum' 0; }
.page { position: relative; width: 8.5in; height: 11in; overflow: hidden;
        page-break-after: always; background: #ffffff; }
.page:last-child { page-break-after: auto; }
.pgnum { position: absolute; right: 0.5in; bottom: 0.42in; font-size: 8pt; color: #444; }
.secfoot { position: absolute; left: 0; right: 0; bottom: 0.42in; text-align: center; font-size: 9pt; font-weight: bold; }
.cover { background: linear-gradient(120deg,#eef0f0 0%,#f6f7f7 55%,#ffffff 100%); }
.cover svg.waves { position: absolute; inset: 0; width: 100%; height: 100%; z-index: 0; }
.logo-box { position: absolute; top: 0.55in; left: 0.62in; border: 2.5px solid #1a1a1a; padding: 8px 14px 6px; z-index: 3; }
.logo-box .r1 { font-family: Arial, sans-serif; font-weight: 800; font-size: 27pt; letter-spacing: .18em; line-height: .9; }
.logo-box .r2 { font-family: Arial, sans-serif; font-weight: 700; font-size: 11.5pt; letter-spacing: .34em; text-align: center; margin-top: 2px; }
.bldg { position: absolute; top: 1.35in; left: 3.05in; width: 3.1in; height: 3.1in; border-radius: 50%;
        object-fit: cover; z-index: 2; filter: grayscale(100%); box-shadow: 0 2px 10px rgba(0,0,0,.15); }
.cover-title { position: absolute; right: 0.7in; top: 5.9in; width: 4.9in; text-align: right; z-index: 3; }
.cover-title .t { font-size: 39pt; line-height: 1.03; color: #111; }
.cover-title .rule { height: 2px; background: __RED__; width: 2.0in; margin: 14px 0 10px auto; }
.cover-title .sub { font-size: 15pt; color: #333; }
.cover-foot { position: absolute; left: 0.9in; right: 0.7in; bottom: 0.75in; z-index: 3; display: flex; gap: 0.6in; font-size: 11pt; color: #222; }
.toc h1 { text-align: center; font-size: 27pt; font-weight: normal; margin: 0.7in 0 0.55in; }
.toc ul { list-style: none; max-width: 5.8in; margin: 0 auto; }
.toc li { font-size: 14pt; margin: 12px 0; display: flex; align-items: baseline; }
.toc li .dots { flex: 1; border-bottom: 2px dotted #333; margin: 0 4px; transform: translateY(-4px); }
.toc li .bt { margin-right: 8px; }
.glance svg.wave2 { position: absolute; left: 0; top: 0; height: 100%; width: 2.7in; z-index: 0; }
.glance .body { position: relative; z-index: 2; padding: 0.55in 0.8in 0.7in 0.85in; }
.glance h1 { font-size: 25pt; font-weight: normal; text-align: center; margin-bottom: 4px; }
.glance h2 { font-size: 22pt; font-weight: normal; text-align: center; margin-bottom: 18px; }
.kv { font-size: 13.5pt; line-height: 1.5; }
.kv .row { display: flex; }
.kv .row .k { flex: 0 0 3.7in; }
.kv .sub { font-size: 10.5pt; padding-left: 0.3in; line-height: 1.45; }
.dist { font-size: 18pt; font-weight: bold; margin: 12px 0 4px; }
.note { font-size: 11.5pt; margin-bottom: 12px; }
.block-h { font-size: 13.5pt; font-weight: bold; margin: 9px 0 3px; }
.split { font-size: 12pt; line-height: 1.5; padding-left: 0.28in; }
.split .u { display:inline-block; width: 1.9in; }
.split .a { display:inline-block; width: 1.3in; text-align: left; }
.tot { font-size: 12.5pt; font-weight: bold; margin-top: 3px; }
.letter .pad { padding: 0.95in 0.95in; }
.letter h1 { font-size: 17pt; margin-bottom: 20px; }
.letter p { font-size: 12.5pt; line-height: 1.5; margin-bottom: 13px; text-align: left; }
.letter .sig { margin-top: 36px; font-size: 12pt; line-height: 1.4; }
.data { font-family: 'Segoe UI', Calibri, Arial, sans-serif; }
.data .pad { padding: 0.5in 0.42in 0.95in; }
.rtitle { text-align: center; font-family: 'Segoe UI', Arial, sans-serif; }
.rtitle .t { font-size: 12pt; font-weight: bold; }
.rtitle .s { font-size: 8.5pt; color: #333; }
table.grid { width: 100%; border-collapse: collapse; font-size: 7.6pt; margin-top: 6px; }
table.grid th { background: #084E61; color: #fff; text-align: right; padding: 4px 4px; font-weight: bold; vertical-align: bottom;}
table.grid th.l, table.grid td.l { text-align: left; }
table.grid td { padding: 1.8px 4px; text-align: right; border-bottom: 1px solid #edf0f0; }
table.grid tbody tr:nth-child(even) td { background: #f2f4f4; }
table.grid tr.head td { font-weight: bold; color: #084E61; background: #e7edee; padding-top: 5px; }
table.grid tr.total td { font-weight: bold; color: #084E61; background: #e7edee; border-top: 1px solid #084E61; padding-top: 4px; }
table.grid tr.grand td { font-weight: bold; color: #084E61; background: #dfe7e8; border-top: 2px solid #084E61; border-bottom: 2px solid #084E61; }
.indent1 { padding-left: 14px !important; }
.indent2 { padding-left: 26px !important; }
.vac-title { text-align:center; font-weight:bold; font-size: 12pt; margin-top: 10px;}
.vac-sub { text-align:center; font-size: 8.5pt; }
""".replace("__RED__", RED)


def cover_waves():
    return ('<svg class="waves" viewBox="0 0 850 1100" preserveAspectRatio="none">'
      '<path d="M540,0 C575,180 720,210 850,150 L850,470 C700,520 620,380 560,470 C500,560 470,470 360,560 '
      'C250,650 300,760 150,780 C60,792 20,740 0,700 L0,300 C120,300 160,360 250,300 C350,235 300,120 460,120 '
      'C520,120 525,60 540,0 Z" fill="%s" opacity="0.97"/>'
      '<path d="M0,760 C120,745 150,860 55,995 C28,1035 10,1065 0,1080 Z" fill="%s" opacity="0.92"/></svg>') % (TEAL, TEAL)


def glance_wave():
    return ('<svg class="wave2" viewBox="0 0 270 1100" preserveAspectRatio="none">'
      '<path d="M0,0 L120,0 C170,150 90,300 150,470 C200,620 120,760 175,920 C205,1010 150,1060 120,1100 L0,1100 Z" '
      'fill="%s"/></svg>') % TEAL_LIGHT


def build_report(cfg, meta, IS, VAC, AR, ARG, RR, RRT, RRC, figs):
    import fitz
    warnings = []
    workdir = tempfile.mkdtemp(prefix="sbt_")
    img_b64 = base64.b64encode(open(cfg["_img"], "rb").read()).decode()
    Q = meta["qlabel"]; qn = "Q%d" % meta["q"]; asof = meta["asof"]; m = meta["months"]
    PROP = meta["property"]; PROP_UP = PROP.upper()

    def pctf(x):
        return "%.2f%%" % (x / figs["gpr"] * 100) if figs["gpr"] else "n/a"

    # ---- COVER ----
    cover = ('<div class="page cover">' + cover_waves() +
        '<div class="logo-box"><div class="r1">RYBAK</div><div class="r2">MANAGEMENT</div></div>'
        '<img class="bldg" src="data:image/jpeg;base64,' + img_b64 + '"/>'
        '<div class="cover-title"><div class="t">' + esc(PROP_UP) + '<br>' + Q + ' Report</div>'
        '<div class="rule"></div><div class="sub">Quarterly Shareholder\'s<br>report</div></div>'
        '<div class="cover-foot"><span>&#127760;&nbsp; www.rybakmanagement.com</span>'
        '<span>&#9993;&nbsp; billing@rybakmg.com</span></div></div>')

    # ---- AT A GLANCE ----
    def krow(k, v):
        return '<div class="row"><div class="k">%s</div><div class="v">%s</div></div>' % (k, v)
    kv = (krow("Gross income:", "$ " + money(figs["gross"])) + krow("Total Expenses:", "$ " + money(figs["totexp"]))
          + krow("NOI:", "$ " + money(figs["noi"])))
    has_ip = (figs["interest"] > 0.005 and figs["principal"] > 0.005)
    kv += krow("Debt Service%s:" % (" (Interest and Principal)" if has_ip else ""), "$" + money(figs["debt"]))
    if has_ip:
        kv += ('<div class="sub">1. Mortgage Interest Paid: &nbsp; $%s<br>2. Mortgage Principal Paid: &nbsp; $%s</div>'
               % (money(figs["interest"]), money(figs["principal"])))
    kv += krow("Available Cash:", "$" + money(figs["avail"]))
    if figs["capimp"]:
        kv += krow("Capitalized Building Improvements:", "$" + money(figs["capimp"]))
    kv += krow("Repair Reserve Contribution, %s:" % Q.replace(" of ", " "), "$" + money(figs["repair"]))
    kv += krow("Cash Available for Distribution:", "$" + money(figs["cash_avail"]))
    if figs["release"] > 0.005:
        kv += krow("Plus: Release from Money Market Reserve:", "$" + money(figs["release"]))

    def split(lbl, amt):
        return ('<div class="split"><span class="u">%s</span><span class="a">$%s</span>%s of the Gross Potential Rent</div>'
                % (lbl, money(amt), pctf(amt)))
    note = ('<div class="note">We have transferred $' + money(figs["repair"]) + ' from ' + Q.replace(" of ", " ")
            + ' income to the repair reserve for major expenses.</div>') if figs["repair"] > 0.005 else ""
    splits = ""
    if meta.get("show_splits", True):
        splits = ('<div class="block-h">' + Q + ' Vacancy Loss:</div>'
            + split("Market Units:", figs["vac_mkt"]) + split("Affordable Units:", figs["vac_aff"]) + split("Commercial Units:", figs["vac_com"])
            + '<div class="tot">Total: $' + money(figs["vac_tot"]) + ' or ' + pctf(figs["vac_tot"]) + ' of the Gross Potential Rent</div>'
            '<div class="block-h">' + Q + ' Delinquency (Tenants who are not paying and are in various stages of collection or litigation)</div>'
            + split("Market Units:", figs["del_mkt"]) + split("Affordable Units:", figs["del_aff"]) + split("Commercial Units:", figs["del_com"])
            + '<div class="tot">Total: $' + money(figs["del_tot"]) + ' or ' + pctf(figs["del_tot"]) + ' of the Gross Potential Rent</div>')
    glance = ('<div class="page glance">' + glance_wave() + '<div class="body">'
        '<h1>' + esc(PROP) + ' At a glance:</h1><h2>' + Q + '</h2><div class="kv">' + kv + '</div>'
        '<div class="dist">Recommended Distribution: <u>$' + money(figs["distrib"]) + '</u></div>'
        + note + splits
        + '</div><div class="pgnum">Page 1</div></div>')

    # ---- LETTER ----
    if figs.get("comments"):
        # use the property manager's own written Comments doc verbatim
        lps = figs["comments"]
    else:
        warnings.append("The shareholder letter is an auto-generated DRAFT - review and personalize the narrative before sending.")
        exp_dir = "declined" if (figs["exp_prior"] and figs["totexp"] < figs["exp_prior"]) else "rose"
        exp_pct = abs((figs["totexp"] - figs["exp_prior"]) / figs["exp_prior"] * 100) if figs["exp_prior"] else 0
        gi_dir = "up" if (figs["gross_prior"] and figs["gross"] >= figs["gross_prior"]) else "down"
        vac_units = 0
        if VAC:
            t = VAC[-1]["total"]
            vac_units = int(str(t["units"]).split()[0]) if t and t.get("units") else len(VAC[-1]["units"])
        rel_txt = (" No release from the money market reserve was required this quarter."
                   if figs["release"] <= 0.005 else
                   " To maintain the distribution schedule, $%s was released from the money market reserve." % money(figs["release"]))
        lps = [
            "Dear Partners,",
            "We are pleased to share your %s update for %s." % (Q, PROP),
            ("Gross income for the quarter was $%s (%s versus the prior quarter). Operating expenses %s to $%s, roughly %.0f%% "
             "%s the prior quarter, producing Net Operating Income of $%s and Net Income of $%s."
             % (money(figs["gross"]), gi_dir, exp_dir, money(figs["totexp"]), exp_pct,
                "below" if exp_dir == "declined" else "above", money(figs["noi"]), money(figs["netinc"]))),
            ("On the revenue side, the property ended the quarter with %d vacant, rent-ready unit(s); %s loss-to-rent was $%s "
             "(%s of gross potential rent). All vacant units are being actively marketed."
             % (vac_units, Q, money(figs["vac_tot"]), pctf(figs["vac_tot"]))),
            ("Delinquency remains an area of focus. Tenants in various stages of collection or litigation account for $%s of "
             "receivables aged over 31 days (%s of gross potential rent)." % (money(figs["del_tot"]), pctf(figs["del_tot"]))),
            ("We recommend a distribution of $%s for the quarter, after a $%s contribution to the repair reserve for major "
             "building expenses.%s" % (money(figs["distrib"]), money(figs["repair"]), rel_txt)),
            "Please don't hesitate to reach out with any questions.",
        ]
    body = "".join('<p%s>%s</p>' % (' style="margin-bottom:18px"' if i == 0 else '', esc(p)) for i, p in enumerate(lps))
    # the manager's own Comments doc already ends with a signature; only add one for the auto-draft
    sig = "" if figs.get("comments") else '<div class="sig">Sincerely,<br>Rybak Management</div>'
    letter = ('<div class="page letter"><div class="pad"><h1>' + Q + ' Update:</h1>' + body
              + sig + '</div><div class="pgnum">Page 2</div></div>')

    # ---- INCOME STATEMENT (dynamic pagination) ----
    hdr_i = '<tr><th class="l">ACCOUNT</th><th>%s</th><th>%s</th><th>%s</th><th>Total</th></tr>' % (m[0], m[1], m[2])
    irows = []
    for kind, label, vals in IS:
        if kind == "blank":
            continue  # colored section headers separate sections; blank rows would overflow the page
        cls = {"head": "head", "total": "total", "item": ""}[kind]
        up = label.upper()
        indent = "indent2" if kind == "item" else ("indent1" if up in
                 ("TOTAL RECOVERABLE EXPENSES", "TOTAL PROPERTY EXPENSES", "RECOVERABLE EXPENSES", "PROPERTY EXPENSES") else "")
        cells = "".join("<td>%s</td>" % money(x, True) for x in vals)
        irows.append(('<tr class="%s"><td class="l %s">%s</td>%s</tr>' % (cls, indent, esc(label), cells), kind))
    CAP = 46
    ipages, cur, cnt = [], [], 0
    for htmlrow, kind in irows:
        if kind != "blank" and cnt >= CAP:
            ipages.append(cur); cur, cnt = [], 0
        cur.append(htmlrow)
        if kind != "blank":
            cnt += 1
    if cur:
        ipages.append(cur)
    ititle = ('<div class="rtitle"><div class="t">%s Income Statement</div><div class="s">%s</div>'
              '<div class="s">Period = %s - %s</div><div class="s">Book = Cash ; Tree = YSI Standard Income Statement</div></div>'
              % (Q, esc(PROP), m[0], m[2]))

    # ---- VACANCY (pack blocks) ----
    hdr_v = ('<tr><th class="l">Unit</th><th class="l">Unit Type</th><th class="l">Future Tenant</th><th>Rent</th>'
             '<th>Market Rent</th><th>Deposit</th><th>Days Vacant</th><th>Loss to Rent</th><th class="l">Move In</th>'
             '<th class="l">Lease From</th><th class="l">Lease To</th><th class="l">Rent Ready</th><th class="l">Available On</th></tr>')

    def vac_block(b):
        rws = ""
        for u in b["units"]:
            rws += ('<tr><td class="l">%s</td><td class="l">%s</td><td class="l">%s</td><td>%s</td><td>%s</td><td>%s</td>'
                    '<td>%s</td><td>%s</td><td class="l">%s</td><td class="l">%s</td><td class="l">%s</td><td class="l">%s</td>'
                    '<td class="l">%s</td></tr>' % (esc(u["unit"]), esc(u["type"]), esc(u["future"]), money(u["rent"]),
                    money(u["market"]), money(u["deposit"]), num0(u["days"]), money(u["loss"]), datestr(u["movein"]),
                    datestr(u["lfrom"]), datestr(u["lto"]), esc(u["ready"]), esc(u["avail"])))
        t = b["total"] or {"units": "", "rent": 0, "market": 0, "loss": 0}
        tot = ('<tr class="total"><td class="l">Total</td><td></td><td class="l">%s</td><td>%s</td><td>%s</td><td></td><td></td>'
               '<td>%s</td><td></td><td></td><td></td><td></td><td></td></tr>'
               '<tr class="total"><td class="l">Grand Total Count</td><td></td><td class="l">%s</td><td>%s</td><td>%s</td>'
               '<td></td><td></td><td>%s</td><td></td><td></td><td></td><td></td><td></td></tr>') % (
               esc(t["units"]), money(t["rent"]), money(t["market"]), money(t["loss"]),
               esc(t["units"]), money(t["rent"]), money(t["market"]), money(t["loss"]))
        return ('<div class="vac-title">Unit Vacancy</div><div class="vac-sub">' + esc(PROP) + '</div>'
                '<div class="vac-sub">As Of: %s</div><table class="grid"><thead>%s</thead><tbody>'
                '<tr class="head"><td class="l" colspan="13">%s - Vacant Unrented Ready</td></tr>%s%s'
                '</tbody></table>' % (esc(b["asof"]), hdr_v, esc(PROP), rws, tot)), (len(b["units"]) + 5)
    vac_pages, cur, wt = [], [], 0
    for b in VAC:
        h, w = vac_block(b)
        if cur and wt + w > 34:
            vac_pages.append(cur); cur, wt = [], 0
        cur.append(h); wt += w
    if cur:
        vac_pages.append(cur)
    loss_line = ('<div style="margin-top:14px;font-weight:bold;font-size:8.5pt">*Loss to rent, %s: &nbsp;&nbsp; $ %s</div>'
                 % (Q, money(figs["vac_tot"])))

    # ---- AGED RECEIVABLE ----
    hdr_a = ('<tr><th class="l">Property</th><th class="l">Tenant</th><th class="l">Status</th><th>Current Owed</th>'
             '<th>0-30 Owed</th><th>31-60 Owed</th><th>61-90 Owed</th><th>Over 90 Owed</th><th>Pre-Payments</th>'
             '<th>Total Owed</th></tr>')
    arows = ['<tr class="head"><td class="l" colspan="10">' + esc(PROP) + '</td></tr>']
    for a in AR:
        arows.append('<tr><td class="l">%s</td><td class="l">%s</td><td class="l">%s</td><td>%s</td><td>%s</td><td>%s</td>'
                     '<td>%s</td><td>%s</td><td>%s</td><td>%s</td></tr>' % (esc(PROP), esc(a["tenant"]), esc(a["status"]),
                     money(a["current"]), money(a["d030"]), money(a["d3160"]), money(a["d6190"]), money(a["over90"]),
                     money(a["pre"]), money(a["total"])))
    g = ARG or {}
    arows.append('<tr class="grand"><td class="l">Grand Total</td><td></td><td></td><td>%s</td><td>%s</td><td>%s</td>'
                 '<td>%s</td><td>%s</td><td>%s</td><td>%s</td></tr>' % (money(g.get("current")), money(g.get("d030")),
                 money(g.get("d3160")), money(g.get("d6190")), money(g.get("over90")), money(g.get("pre")), money(g.get("total"))))
    ar_title = ('<div class="rtitle" style="text-align:left"><div class="t">Aged Receivable</div>'
                '<div class="s">Property = %s &nbsp; Status: Current &nbsp; Month From: %s</div></div>' % (esc(PROP), meta["asof_m"]))

    # ---- RENT ROLL (height-aware; bedrooms/bathrooms columns only if present) ----
    has_bb = figs.get("has_bedbath", True)
    bb_head = '<th>Bedrooms</th><th>Bathrooms</th>' if has_bb else ''
    RR_NCOLS = 12 if has_bb else 10
    hdr_r = ('<tr><th class="l">Unit</th><th>Sqft</th>' + bb_head + '<th class="l">Name</th>'
             '<th class="l">Lease Type</th><th class="l">Move In</th><th class="l">Lease From</th><th class="l">Lease To</th>'
             '<th>Market Rent</th><th>Tenant Rent</th><th>Sec Deposit</th></tr>')
    rr_rows = []
    for x in RR:
        w = 2 if len(str(x["name"] or "")) > 23 else 1
        bb = ('<td>%s</td><td>%s</td>' % (num0(x["bed"]), num0(x["bath"]))) if has_bb else ''
        tr = ('<tr><td class="l">%s</td><td>%s</td>%s<td class="l">%s</td><td class="l">%s</td>'
              '<td class="l">%s</td><td class="l">%s</td><td class="l">%s</td><td>%s</td><td>%s</td><td>%s</td></tr>' % (
              esc(x["unit"]), num0(x["sqft"]), bb, esc(x["name"]), esc(x["ltype"]),
              datestr(x["movein"]), datestr(x["lfrom"]), datestr(x["lto"]), money(x["market"]), money(x["trent"]), money(x["dep"])))
        rr_rows.append((tr, w))
    rpages, cur, w = [], [], 0
    for tr, wt in rr_rows:
        if cur and w + wt > 40:
            rpages.append(cur); cur, w = [], 0
        cur.append(tr); w += wt
    if cur:
        rpages.append(cur)
    if rpages:
        tailw = sum(2 if len(str(RR[-len(rpages[-1]) + i]["name"] or "")) > 23 else 1 for i in range(len(rpages[-1])))
        if tailw > 35 and len(rpages[-1]) > 1:
            rpages.append([rpages[-1].pop()])
    rr_title = ('<div class="rtitle"><div class="t">NY RentRoll Report</div><div class="s">Property = %s</div>'
                '<div class="s">AsofDate: %s To: %s</div></div>' % (esc(PROP), meta["asof_m"], meta["asof_m"]))

    # ================= page map =================
    p = 1
    P_GLANCE = p; p += 1
    P_LETTER = p; p += 1
    P_INCOME = p; p += len(ipages)
    P_VAC = p; p += len(vac_pages)
    P_AR = p; p += 1
    P_RR = p; p += len(rpages)
    P_TRAIL = p; p += 1
    has_t12 = meta.get("has_t12")
    P_T12 = None
    if has_t12:
        P_T12 = p; p += 1
    P_BANKREC = p
    bankrec_pages = sum(fitz.open(x).page_count for x in cfg["bankrec"]) if cfg["bankrec"] else 0
    P_BANKSTMT = P_BANKREC + bankrec_pages

    # ---- TOC ----
    toc_items = [("%s Summary" % Q, "1"), ("%s Comments" % Q, "2"), ("%s Income Statement" % Q, str(P_INCOME)),
                 ("%s Units Vacancy Report" % Q, str(P_VAC)),
                 ("Tenant&#39;s Delinquency Report as of %s" % asof, str(P_AR)),
                 ("Rent Roll Report as of %s" % asof, str(P_RR)),
                 ("Trailing Quarterly Financial Reports Summary", str(P_TRAIL))]
    if has_t12:
        toc_items.append((esc(meta["t12_title"]), str(P_T12)))
    toc_items += [("Bank Reconciliation History Reports", str(P_BANKREC)),
                  ("Bank Statements", str(P_BANKSTMT))]
    toc = ('<div class="page toc"><div class="pad"><h1>Table of Contents:</h1><ul>'
           + "".join('<li><span class="bt">&#8226;</span>%s<span class="dots"></span>%s</li>' % (t, pg) for t, pg in toc_items)
           + '</ul></div></div>')

    # ---- assemble generated pages ----
    def dpage(inner, pgn, sec_of=None):
        sf = '<div class="secfoot">%s</div>' % sec_of if sec_of else ""
        return '<div class="page data"><div class="pad">%s</div>%s<div class="pgnum">Page %d</div></div>' % (inner, sf, pgn)

    def tbl(hdr, rows):
        return '<table class="grid"><thead>%s</thead><tbody>%s</tbody></table>' % (hdr, "".join(rows))

    parts = [cover, toc, glance, letter]
    for i, ch in enumerate(ipages):
        parts.append(dpage(ititle + tbl(hdr_i, ch), P_INCOME + i, "Page %d of %d" % (i + 1, len(ipages))))
    for i, blocks in enumerate(vac_pages):
        extra = loss_line if i == len(vac_pages) - 1 else ""
        parts.append(dpage("".join(blocks) + extra, P_VAC + i, "Page %d of %d" % (i + 1, len(vac_pages))))
    parts.append(dpage(ar_title + tbl(hdr_a, arows), P_AR, "Page 1 of 1"))
    for i, pg in enumerate(rpages):
        extra = ""
        if i == len(rpages) - 1:
            t = RRT or {}
            mid = "<td></td>" * (RR_NCOLS - 5)  # between Sqft and the 3 money columns
            extra = ('<tr class="grand"><td class="l">Grand Total</td><td>%s</td>%s<td>%s</td><td>%s</td><td>%s</td></tr>'
                     '<tr><td class="l" colspan="%d" style="padding-top:8px">Unit Count &mdash; Residential: %s &nbsp;&nbsp; '
                     'Commercial: %s &nbsp;&nbsp; Total: %s</td></tr>') % (num0(t.get("sqft")), mid, money(t.get("market")),
                     money(t.get("tenant")), money(t.get("dep")), RR_NCOLS, num0(RRC.get("res")), num0(RRC.get("com")), num0(RRC.get("tot")))
        first = ('<tr class="head"><td class="l" colspan="%d">%s</td></tr>' % (RR_NCOLS, esc(PROP))) if i == 0 else ''
        parts.append(dpage(rr_title + tbl(hdr_r, [first] + pg + [extra]), P_RR + i, "Page %d of %d" % (i + 1, len(rpages))))

    HTML = '<!doctype html><html><head><meta charset="utf-8"><style>%s</style></head><body>%s</body></html>' % (CSS, "".join(parts))
    gen_html = os.path.join(workdir, "report.html")
    open(gen_html, "w", encoding="utf-8").write(HTML)

    # ---- Chrome render ----
    gen_pdf = os.path.join(workdir, "generated.pdf")
    subprocess.run([cfg["_chrome"], "--headless=new", "--disable-gpu", "--no-sandbox", "--no-pdf-header-footer",
                    "--print-to-pdf=" + gen_pdf, "file:///" + gen_html.replace("\\", "/")], check=True, capture_output=True)

    # ---- Excel export: trailing (+ T12 if present) ----
    trail_pdf = os.path.join(workdir, "trailing.pdf")
    t12_pdf = os.path.join(workdir, "t12.pdf")
    jobs = [(cfg["trailing"], trail_pdf, 1.05)]
    if cfg.get("t12"):
        jobs.append((cfg["t12"], t12_pdf, 0.7))
    export_excel(jobs)

    # ---- merge ----
    out = fitz.open()
    out.insert_pdf(fitz.open(gen_pdf))
    gen_pages = out.page_count
    appended = [trail_pdf] + ([t12_pdf] if cfg.get("t12") else []) + cfg["bankrec"] + cfg["stmts"]
    report_page = gen_pages - 1
    BAND = 30.0
    for path in appended:
        src = fitz.open(path)
        for pno in range(src.page_count):
            r = src[pno].rect; W, H = r.width, r.height
            s = (H - BAND) / H
            npg = out.new_page(width=W, height=H)
            npg.show_pdf_page(fitz.Rect((W - W * s) / 2, 0, (W + W * s) / 2, H * s), src, pno)
            txt = "Page %d" % report_page
            tw = fitz.get_text_length(txt, fontname="helv", fontsize=8)
            npg.insert_text((W - tw - 0.55 * 72, H - 12), txt, fontsize=8, fontname="helv", color=(0.27, 0.27, 0.27))
            report_page += 1
        src.close()

    outname = "%s Financial Report.pdf" % meta["qshort"]
    outparent = os.path.dirname(cfg["dir"].rstrip("\\/")) or cfg["dir"]
    outpath = os.path.join(outparent, outname)
    try:
        out.save(outpath, deflate=True, garbage=3)
    except Exception:
        outpath = os.path.join(cfg["dir"], outname)
        out.save(outpath, deflate=True, garbage=3)
    return outpath, out.page_count, warnings


import base64  # (placed after functions to keep header tidy)


def export_excel(jobs):
    import win32com.client as win32
    import pythoncom
    pythoncom.CoInitialize()
    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False; excel.DisplayAlerts = False
    try:
        for path, outpdf, topmargin in jobs:
            wbk = excel.Workbooks.Open(os.path.abspath(path), ReadOnly=True)
            try:
                ws = wbk.Worksheets(1); ws.Activate()
                ps = ws.PageSetup
                ps.Orientation = 1; ps.Zoom = False; ps.FitToPagesWide = 1; ps.FitToPagesTall = 1
                ps.LeftMargin = excel.InchesToPoints(0.3); ps.RightMargin = excel.InchesToPoints(0.3)
                ps.TopMargin = excel.InchesToPoints(topmargin); ps.HeaderMargin = excel.InchesToPoints(0.35)
                ps.BottomMargin = excel.InchesToPoints(0.5); ps.CenterHorizontally = True
                if os.path.exists(outpdf):
                    os.remove(outpdf)
                ws.ExportAsFixedFormat(0, outpdf)
            finally:
                wbk.Close(SaveChanges=False)
    finally:
        excel.Quit()
        pythoncom.CoUninitialize()
