# -*- coding: utf-8 -*-
"""Editable Word (.docx) of the report's text pages: At-a-Glance, Letter,
   Income Statement, Vacancy, Delinquency, Rent Roll. Native Word tables so
   everything (text and numbers) is editable. Called by generate_report.py.
   The bank exhibits are scanned PDFs and are intentionally not included."""
import os, html, datetime

TEAL = 8 + 78 * 256 + 97 * 65536          # #084E61
ZEBRA = 242 + 244 * 256 + 244 * 65536     # #f2f4f4
SECBG = 231 + 237 * 256 + 238 * 65536     # #e7edee
WHITE = 16777215
INK = 42 + 42 * 256 + 42 * 65536
MUTED = 124 + 134 * 256 + 136 * 65536
GREENc = 46 + 125 * 256 + 50 * 65536
LEFT, CENTER, RIGHT, JUSTIFY = 0, 1, 2, 3
WD_STORY, SEP_TAB, SINGLE = 6, 1, 1


def money(v, bz=False):
    if v is None or v == "":
        return ""
    try:
        v = float(v)
    except (TypeError, ValueError):
        return str(v)
    if bz and abs(v) < 0.005:
        return ""
    s = "{:,.2f}".format(abs(v))
    return "(%s)" % s if v < 0 else s


def num0(v):
    if v is None or v == "":
        return ""
    try:
        return "{:,.0f}".format(float(v))
    except (TypeError, ValueError):
        return str(v)


def datestr(v):
    if v is None or v == "":
        return ""
    if isinstance(v, (datetime.datetime, datetime.date)):
        return "%d/%d/%d" % (v.month, v.day, v.year)
    return str(v)


def build_editable(cfg, meta, IS, VAC, AR, ARG, RR, RRT, RRC, figs):
    import pythoncom
    import win32com.client as win32
    pythoncom.CoInitialize()
    word = win32.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = False
    doc = word.Documents.Add()
    sel = word.Selection
    Q = meta["qlabel"]
    m = meta["months"]

    def go_end():
        sel.EndKey(Unit=WD_STORY)

    def setf(rng, size=None, bold=None, color=None, italic=None, name="Segoe UI"):
        if name:
            rng.Font.Name = name
        if size is not None:
            rng.Font.Size = size
        if bold is not None:
            rng.Font.Bold = bold
        if color is not None:
            rng.Font.Color = color
        if italic is not None:
            rng.Font.Italic = italic

    def heading(text, sub=None):
        go_end(); sel.ParagraphFormat.Alignment = LEFT
        sel.ParagraphFormat.SpaceBefore = 6; sel.ParagraphFormat.SpaceAfter = 2
        p = sel.Range.Start; sel.TypeText(text)
        setf(doc.Range(p, sel.Range.End), size=19, bold=True, color=TEAL)
        sel.TypeParagraph()
        if sub:
            p = sel.Range.Start; sel.TypeText(sub)
            setf(doc.Range(p, sel.Range.End), size=9.5, color=MUTED, italic=True)
            sel.TypeParagraph()
        sel.ParagraphFormat.SpaceBefore = 0

    def blk(text):
        go_end(); sel.ParagraphFormat.SpaceBefore = 8; sel.ParagraphFormat.SpaceAfter = 3
        p = sel.Range.Start; sel.TypeText(text)
        setf(doc.Range(p, sel.Range.End), size=12.5, bold=True, color=TEAL)
        sel.TypeParagraph(); sel.ParagraphFormat.SpaceBefore = 0

    def make_table(header, lines, right_cols, size=8):
        go_end()
        block = "\r".join(["\t".join(header)] + lines)
        start = sel.Range.Start
        sel.TypeText(block)
        rng = doc.Range(start, sel.Range.End)
        tbl = rng.ConvertToTable(Separator=SEP_TAB)
        tbl.Range.Font.Name = "Segoe UI"; tbl.Range.Font.Size = size
        tbl.Range.ParagraphFormat.SpaceAfter = 0
        tbl.AllowAutoFit = True
        try:
            tbl.Borders.InsideLineStyle = SINGLE; tbl.Borders.OutsideLineStyle = SINGLE
            tbl.Borders.InsideColor = 224 + 228 * 256 + 228 * 65536
            tbl.Borders.OutsideColor = 210 + 216 * 256 + 216 * 65536
        except Exception:
            pass
        tbl.Rows(1).Shading.BackgroundPatternColor = TEAL
        tbl.Rows(1).Range.Font.Color = WHITE; tbl.Rows(1).Range.Font.Bold = True
        tbl.Rows(1).HeadingFormat = True
        for c in right_cols:
            try:
                tbl.Columns(c).Select(); word.Selection.ParagraphFormat.Alignment = RIGHT
            except Exception:
                pass
        go_end(); sel.TypeParagraph()
        return tbl

    def zebra(tbl, types):
        for i, typ in enumerate(types):
            rr = i + 2
            if rr > tbl.Rows.Count:
                break
            if typ in ("sec", "total", "grand"):
                tbl.Rows(rr).Shading.BackgroundPatternColor = SECBG
                tbl.Rows(rr).Range.Font.Bold = True
                if typ in ("sec", "total"):
                    tbl.Rows(rr).Range.Font.Color = TEAL
            elif i % 2 == 1:
                tbl.Rows(rr).Shading.BackgroundPatternColor = ZEBRA

    ps = doc.PageSetup
    ps.PageWidth = 8.5 * 72; ps.PageHeight = 11 * 72
    ps.TopMargin = ps.BottomMargin = 0.7 * 72
    ps.LeftMargin = ps.RightMargin = 0.6 * 72

    def pct(x):
        return "%.2f%%" % (x / figs["gpr"] * 100) if figs["gpr"] else ""

    # ---------- At a Glance ----------
    PROP = meta["property"]
    heading(PROP + " — At a Glance", "%s" % Q)
    has_ip = (figs["interest"] > 0.005 and figs["principal"] > 0.005)
    kv = [("Gross income", "$ " + money(figs["gross"])), ("Total Expenses", "$ " + money(figs["totexp"])),
          ("NOI", "$ " + money(figs["noi"])),
          ("Debt Service" + (" (Interest and Principal)" if has_ip else ""), "$" + money(figs["debt"]))]
    if has_ip:
        kv += [("    Mortgage Interest Paid", "$" + money(figs["interest"])),
               ("    Mortgage Principal Paid", "$" + money(figs["principal"]))]
    kv += [("Available Cash", "$" + money(figs["avail"]))]
    if figs["capimp"]:
        kv.append(("Capitalized Building Improvements", "$" + money(figs["capimp"])))
    kv += [("Repair Reserve Contribution, %s" % Q.replace(" of ", " "), "$" + money(figs["repair"])),
           ("Cash Available for Distribution", "$" + money(figs["cash_avail"]))]
    if figs["release"] > 0.005:
        kv.append(("Plus: Release from Money Market Reserve", "$" + money(figs["release"])))
    kv.append(("RECOMMENDED DISTRIBUTION", "$" + money(figs["distrib"])))
    kvt = make_table(["Item", "Amount"], ["\t".join(r) for r in kv], right_cols=[2], size=11)
    kvt.Rows(1).Delete()  # drop header, this is a plain figures list
    kvt.Rows(kvt.Rows.Count).Shading.BackgroundPatternColor = TEAL
    kvt.Rows(kvt.Rows.Count).Range.Font.Color = WHITE
    kvt.Rows(kvt.Rows.Count).Range.Font.Bold = True

    def mini(title, mkt, aff, com, tot):
        lines = []
        for lab, v in [("Market Units", mkt), ("Affordable Units", aff), ("Commercial Units", com), ("Total", tot)]:
            lines.append("\t".join([lab, "$" + money(v), pct(v)]))
        t = make_table([title, "Amount", "% of GPR"], lines, right_cols=[2, 3], size=9)
        zebra(t, ["", "", "", "total"])
        return t
    if meta.get("show_splits", True):
        blk("%s Vacancy Loss" % Q)
        mini("Segment", figs["vac_mkt"], figs["vac_aff"], figs["vac_com"], figs["vac_tot"])
        blk("%s Delinquency*" % Q)
        mini("Segment", figs["del_mkt"], figs["del_aff"], figs["del_com"], figs["del_tot"])
        go_end()
        p = sel.Range.Start
        sel.TypeText("Percentages are of %s Gross Potential Rent of $%s. *Tenants who are not paying and are in various stages of collection or litigation."
                     % (Q, money(figs["gpr"])))
        setf(doc.Range(p, sel.Range.End), size=8.5, italic=True, color=MUTED)
        sel.TypeParagraph()
    sel.InsertBreak(7)

    # ---------- Letter ----------
    heading("%s Update" % Q)
    if figs.get("comments"):
        lps = figs["comments"]           # manager's own written comments (includes its own signature)
        add_sig = False
    else:
        add_sig = True
        exp_dir = "declined" if (figs["exp_prior"] and figs["totexp"] < figs["exp_prior"]) else "rose"
        exp_pct = abs((figs["totexp"] - figs["exp_prior"]) / figs["exp_prior"] * 100) if figs["exp_prior"] else 0
        gi_dir = "up" if (figs["gross_prior"] and figs["gross"] >= figs["gross_prior"]) else "down"
        vac_units = 0
        if VAC:
            t = VAC[-1]["total"]
            try:
                vac_units = int(str(t["units"]).split()[0]) if t and t.get("units") else len(VAC[-1]["units"])
            except Exception:
                vac_units = len(VAC[-1]["units"])
        rel = (" No release from the money market reserve was required this quarter."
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
             % (vac_units, Q, money(figs["vac_tot"]), pct(figs["vac_tot"]))),
            ("Delinquency remains an area of focus. Tenants in various stages of collection or litigation account for $%s of "
             "receivables aged over 31 days (%s of gross potential rent)." % (money(figs["del_tot"]), pct(figs["del_tot"]))),
            ("We recommend a distribution of $%s for the quarter, after a $%s contribution to the repair reserve for major "
             "building expenses.%s" % (money(figs["distrib"]), money(figs["repair"]), rel)),
            "Please don't hesitate to reach out with any questions.",
        ]
    for i, para in enumerate(lps):
        go_end(); sel.ParagraphFormat.SpaceAfter = 10
        sel.ParagraphFormat.Alignment = LEFT if i == 0 else JUSTIFY
        p = sel.Range.Start; sel.TypeText(para)
        setf(doc.Range(p, sel.Range.End), size=11, color=INK)
        sel.TypeParagraph()
    if add_sig:
        go_end(); sel.ParagraphFormat.Alignment = LEFT; sel.TypeParagraph()
        p = sel.Range.Start; sel.TypeText("Sincerely,\rRybak Management")
        setf(doc.Range(p, sel.Range.End), size=11, color=INK)
    sel.InsertBreak(7)

    # ---------- Income Statement ----------
    heading("%s Income Statement" % Q,
            "%s · Period = %s – %s · Book = Cash ; Tree = YSI Standard Income Statement" % (PROP, m[0], m[2]))
    lines, types = [], []
    for kind, label, vals in IS:
        if kind == "blank":
            continue
        lines.append("\t".join([label] + [money(x) for x in vals]))
        types.append("sec" if kind == "head" else ("total" if kind == "total" else "item"))
    it = make_table(["ACCOUNT", m[0], m[1], m[2], "Total"], lines, right_cols=[2, 3, 4, 5], size=8)
    zebra(it, types)
    sel.InsertBreak(7)

    # ---------- Vacancy ----------
    heading("%s Units Vacancy Report" % Q, "%s · Vacant, unrented & rent-ready units by month-end" % PROP)
    for b in VAC:
        blk("As of %s" % b["asof"])
        lines, types = [], []
        for u in b["units"]:
            lines.append("\t".join([str(u["unit"]), str(u["type"]), money(u["market"]), money(u["deposit"]),
                                    num0(u["days"]), money(u["loss"]), datestr(u["movein"]), datestr(u["lto"]), str(u["ready"] or "")]))
            types.append("item")
        t = b["total"] or {"units": "", "market": 0, "loss": 0}
        lines.append("\t".join(["Total — %s" % t.get("units", ""), "", money(t.get("market")), "", "", money(t.get("loss")), "", "", ""]))
        types.append("total")
        tv = make_table(["Unit", "Unit Type", "Market Rent", "Deposit", "Days Vacant", "Loss to Rent", "Move In", "Lease To", "Ready"],
                        lines, right_cols=[3, 4, 5, 6], size=8)
        zebra(tv, types)
    go_end()
    p = sel.Range.Start; sel.TypeText("Total loss to rent, %s: $%s" % (Q, money(figs["vac_tot"])))
    setf(doc.Range(p, sel.Range.End), size=10, bold=True, color=TEAL)
    sel.TypeParagraph(); sel.InsertBreak(7)

    # ---------- Delinquency ----------
    heading("Tenant Delinquency Report", "Aged Receivable · %s · as of %s" % (PROP, meta["asof"]))
    lines, types = [], []
    for a in AR:
        lines.append("\t".join([str(a["tenant"]), str(a["status"] or ""), money(a["current"]), money(a["d030"]),
                                money(a["d3160"]), money(a["d6190"]), money(a["over90"]), money(a["total"])]))
        types.append("item")
    g = ARG or {}
    lines.append("\t".join(["Grand Total", "", money(g.get("current")), money(g.get("d030")), money(g.get("d3160")),
                            money(g.get("d6190")), money(g.get("over90")), money(g.get("total"))]))
    types.append("grand")
    at = make_table(["Tenant", "Status", "Current", "0-30", "31-60", "61-90", "Over 90", "Total Owed"], lines,
                    right_cols=[3, 4, 5, 6, 7, 8], size=8)
    zebra(at, types)
    sel.InsertBreak(7)

    # ---------- Rent Roll ----------
    heading("Rent Roll Report", "%s · as of %s" % (PROP, meta["asof"]))
    has_bb = figs.get("has_bedbath", True)
    lines, types = [], []
    for x in RR:
        bdba = (num0(x["bed"]) + "/" + num0(x["bath"])) if has_bb else ""
        lines.append("\t".join([str(x["unit"]), num0(x["sqft"]), bdba,
                                str(x["name"]), str(x["ltype"] or ""), datestr(x["lfrom"]), datestr(x["lto"]),
                                money(x["market"]), money(x["trent"]), money(x["dep"])]))
        types.append("item")
    t = RRT or {}
    lines.append("\t".join(["Grand Total", num0(t.get("sqft")), "", "", "", "", "",
                            money(t.get("market")), money(t.get("tenant")), money(t.get("dep"))]))
    types.append("grand")
    rt = make_table(["Unit", "Sqft", "Bd/Ba", "Name", "Lease Type", "Lease From", "Lease To", "Market", "Tenant", "Deposit"],
                    lines, right_cols=[2, 8, 9, 10], size=8)
    zebra(rt, types)
    go_end()
    p = sel.Range.Start
    sel.TypeText("Unit count — Residential: %s   Commercial: %s   Total: %s"
                 % (num0(RRC.get("res")), num0(RRC.get("com")), num0(RRC.get("tot"))))
    setf(doc.Range(p, sel.Range.End), size=9, italic=True, color=MUTED)

    outname = "%s Financial Report - EDITABLE (text pages).docx" % meta["qshort"]
    outparent = os.path.dirname(cfg["dir"].rstrip("\\/")) or cfg["dir"]
    outpath = os.path.join(outparent, outname)
    try:
        doc.SaveAs2(outpath, FileFormat=16)
    except Exception:
        outpath = os.path.join(cfg["dir"], outname)
        doc.SaveAs2(outpath, FileFormat=16)
    doc.Close(SaveChanges=False)
    word.Quit()
    pythoncom.CoUninitialize()
    return outpath
