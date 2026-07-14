# -*- coding: utf-8 -*-
"""
Property - Quarterly Shareholder Report generator.

Auto-detects the quarter from the source workbooks and produces the standard
branded PDF report: cover, table of contents, at-a-glance summary, shareholder
letter, income statement, unit vacancy, tenant delinquency (aged receivable),
rent roll, trailing quarterly summary, T12, and the bank exhibits
(reconciliations + statements) appended in full.

USAGE
    python generate_report.py "C:\\path\\to\\Fiancial report data"
    python generate_report.py           (auto-finds the data folder)

Nothing is hardcoded to a quarter - drop in next quarter's files and re-run.

Requires: Windows, Python 3.9+, Microsoft Excel, Google Chrome,
and the packages: openpyxl, pymupdf, pywin32   (see README.md).
"""
import os, sys, re, base64, datetime, html, glob, subprocess

HERE = os.path.dirname(os.path.abspath(__file__))
ASSET_IMG = os.path.join(HERE, "assets", "building.jpg")
TEAL, TEAL_LIGHT, RED = "#084E61", "#CCDADD", "#c0504d"
MONTHS = {m.lower(): i for i, m in enumerate(
    ["", "January", "February", "March", "April", "May", "June", "July",
     "August", "September", "October", "November", "December"])}
QMONTHS = {1: (1, 2, 3), 2: (4, 5, 6), 3: (7, 8, 9), 4: (10, 11, 12)}
QEND = {1: "03-31", 2: "06-30", 3: "09-30", 4: "12-31"}


def die(msg):
    print("\n[ERROR] " + msg); sys.exit(1)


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


def find_chrome():
    for p in [r"C:\Program Files\Google\Chrome\Application\chrome.exe",
              r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
              os.path.expandvars(r"%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe"),
              r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
              r"C:\Program Files\Microsoft\Edge\Application\msedge.exe"]:
        if os.path.exists(p):
            return p
    die("Google Chrome (or Edge) not found - install Chrome to render the PDF.")


# ============================================================ discovery
def _pick(files, prefix):
    for f in sorted(files):
        if os.path.basename(f).startswith(prefix):
            return f
    return None


def discover(data_dir):
    xlsx = [f for f in glob.glob(os.path.join(data_dir, "*.xlsx"))
            if "(1)" not in f and not os.path.basename(f).startswith("~$")]
    pdfs = glob.glob(os.path.join(data_dir, "*.pdf"))
    cfg = {"dir": data_dir}
    for key, pref in [("income", "1-"), ("vacancy", "2-"), ("ar", "3-"),
                      ("rentroll", "4-"), ("trailing", "5-")]:
        cfg[key] = _pick(xlsx, pref)
        if not cfg[key]:
            die("Missing the '%s' workbook (file starting with '%s') in:\n    %s" % (key, pref, data_dir))
    cfg["t12"] = _pick(xlsx, "6-")   # optional: some properties have no T12 section
    if not cfg["t12"]:
        print("  [note] no T12 workbook (6-) found - the T12 section will be omitted.")

    def norm(p):
        return os.path.basename(p).lower().replace(" ", "")
    accounts = [("operating", "operating"), ("moneymarket", "money market"),
                ("repairreserve", "repair reserve"), ("securit", "security deposit")]
    bankrec, stmts = [], []
    for key, _ in accounts:
        bankrec += sorted(p for p in pdfs if "bankrec" in norm(p) and key in norm(p))
    for key, _ in accounts:
        acc = [p for p in pdfs if "bankstatement" in norm(p) and key in norm(p)]

        def monkey(p):
            b = os.path.basename(p).lower()
            n = next((v for k, v in MONTHS.items() if k and k in b), 0)
            yr = re.search(r"(20\d\d)", b)
            return (int(yr.group(1)) if yr else 0, n)
        stmts += sorted(acc, key=monkey)
    cfg["bankrec"], cfg["stmts"] = bankrec, stmts
    if not cfg["bankrec"]:
        print("  [warn] no Bank Reconciliation PDFs found.")
    if not cfg["stmts"]:
        print("  [warn] no Bank Statement PDFs found.")
    return cfg


# ============================================================ parsing
def load(path):
    import openpyxl
    return openpyxl.load_workbook(path, data_only=True)


def _read_config(cfg):
    """Optional per-property report_config.txt (property=, short=) in the data
       folder or its parent. Overrides auto-detected name/code."""
    out = {}
    for d in (cfg["dir"], os.path.dirname(cfg["dir"].rstrip("\\/"))):
        p = os.path.join(d, "report_config.txt")
        if os.path.exists(p):
            for line in open(p, encoding="utf-8-sig"):
                if "=" in line:
                    k, v = line.split("=", 1)
                    out[k.strip().lower()] = v.strip()
            break
    return out


def _short_code(name):
    m = re.match(r"\s*(\d+)", name)          # starts with a number, e.g. "123 Example"
    if m:
        return m.group(1)
    caps = "".join(w[0] for w in re.findall(r"[A-Za-z]+", name) if w[0:1].isupper())
    return caps or (name.split() or ["Report"])[0]


def detect_meta(cfg):
    ws = load(cfg["income"]).active
    a1 = str(ws.cell(1, 1).value or "")
    mo = re.search(r"Q\s*([1-4])\s*of\s*(\d{4})", a1, re.I)
    if not mo:
        die("Could not read the quarter from the income statement title (cell A1): %r" % a1)
    q, year = int(mo.group(1)), int(mo.group(2))
    prop = str(ws.cell(2, 1).value or "").strip() or "Property"   # A2 = property name
    conf = _read_config(cfg)
    display = conf.get("property", prop)
    short = conf.get("short", _short_code(display))
    month_labels = []
    for r in range(1, 12):
        if str(ws.cell(r, 1).value or "").strip().upper() == "ACCOUNT":
            month_labels = [str(ws.cell(r, c).value or "").strip() for c in (2, 3, 4)]
            break
    if not month_labels or not month_labels[0]:
        month_labels = ["%s %d" % (m, year) for m in ("Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec".split()[QMONTHS[q][0]-1:QMONTHS[q][2]])]
    t12_title = ""
    if cfg.get("t12"):
        t12_title = str(load(cfg["t12"]).active.cell(1, 1).value or "T12 Report").strip()
    show_splits = conf.get("show_splits", "yes").strip().lower() not in ("no", "false", "off", "0")
    return {"q": q, "year": year, "qlabel": "Q%d of %d" % (q, year),
            "qshort": "%s Q%d %d" % (short, q, year), "months": month_labels,
            "property": display, "short": short, "show_splits": show_splits,
            "asof": "%s-%d" % (QEND[q], year), "asof_m": "%02d/%d" % (QMONTHS[q][2], year),
            "t12_title": t12_title, "qmonths": QMONTHS[q], "has_t12": bool(cfg.get("t12"))}


def parse_income(path):
    ws = load(path).active
    rows, hdr_row = [], None
    for r in range(1, ws.max_row + 1):
        if str(ws.cell(r, 1).value or "").strip().upper() == "ACCOUNT":
            hdr_row = r; break
    for r in range((hdr_row or 5) + 1, ws.max_row + 1):
        acct = ws.cell(r, 1).value
        vals = [ws.cell(r, c).value for c in (2, 3, 4, 5)]
        if acct is None:
            rows.append(("blank", "", [])); continue
        label = str(acct).strip(); up = label.upper()
        totals = {"TOTAL INCOME", "TOTAL RECOVERABLE EXPENSES", "TOTAL PROPERTY EXPENSES",
                  "TOTAL EXPENSES", "NET OPERATING INCOME", "TOTAL DEBT SERVICE",
                  "NET INCOME", "CAPITALIZED BUILDING IMPROVEMENTS COST"}
        heads = {"INCOME", "EXPENSES", "RECOVERABLE EXPENSES", "PROPERTY EXPENSES", "DEBT SERVICE"}
        kind = "total" if up in totals else "head" if up in heads else "item"
        rows.append((kind, label, vals))
    return rows


def income_total(IS, name):
    for k, l, v in IS:
        if l.upper() == name:
            try:
                return float(v[3] or 0)
            except (TypeError, ValueError):
                return 0.0
    return 0.0


def parse_vacancy(path):
    wb = load(path)
    ws = wb["Report1"] if "Report1" in wb.sheetnames else wb.active
    blocks, cur, r = [], None, 1

    def cv(row, col):
        return ws.cell(row, col).value
    while r <= ws.max_row:
        a = cv(r, 1)
        if a == "Unit Vacancy":
            asof = str(cv(r + 2, 1) or "").replace("As Of:", "").strip()
            cur = {"asof": asof, "units": [], "total": None}; blocks.append(cur); r += 3; continue
        if a == "Unit":
            r += 1; continue
        if cur is not None and a == "Total":
            cur["total"] = {"units": cv(r, 3), "rent": cv(r, 4), "market": cv(r, 5), "loss": cv(r, 8)}; r += 1; continue
        if cur is not None and isinstance(a, str) and (a.startswith("Total for") or a.startswith("Grand Total") or a.startswith("*Loss")):
            r += 1; continue
        if cur is not None and isinstance(a, str) and ("Vacant Unrented" in a or a.strip().endswith("Ready")):
            r += 1; continue
        if cur is not None and a not in (None, "") and cv(r, 2):
            cur["units"].append({"unit": a, "type": cv(r, 2), "future": cv(r, 3), "rent": cv(r, 4),
                                 "market": cv(r, 5), "deposit": cv(r, 6), "days": cv(r, 7), "loss": cv(r, 8),
                                 "movein": cv(r, 9), "lfrom": cv(r, 10), "lto": cv(r, 11),
                                 "ltype": cv(r, 12), "ready": cv(r, 13), "avail": cv(r, 14)})
        r += 1
    return blocks


def _find_header(ws, need, scan=10):
    """Return (row, {col_label_lower: colindex}) for the first row whose cells
       contain all keywords in `need`. Merges the row below (2-line headers)."""
    for r in range(1, min(ws.max_row, scan) + 1):
        cells = {c: str(ws.cell(r, c).value or "").strip().lower() for c in range(1, ws.max_column + 1)}
        joined = " ".join(cells.values())
        if all(k in joined for k in need):
            # merge next row's text into each column (handles "Current"/"Owed")
            for c in range(1, ws.max_column + 1):
                below = str(ws.cell(r + 1, c).value or "").strip().lower()
                if below:
                    cells[c] = (cells[c] + " " + below).strip()
            return r, cells
    return None, {}


def _col(cells, *keywords):
    for c, txt in cells.items():
        if all(k in txt for k in keywords):
            return c
    return None


def parse_ar(path):
    ws = load(path).active
    hr, cells = _find_header(ws, ["tenant", "current"])
    if not hr:
        return [], None
    ct = _col(cells, "tenant"); cs = _col(cells, "status")
    c_cur = _col(cells, "current"); c030 = _col(cells, "0-30"); c3160 = _col(cells, "31-60")
    c6190 = _col(cells, "61-90"); cov = _col(cells, "over"); cpre = _col(cells, "pre")
    ctot = _col(cells, "total")

    def g(r, c):
        return ws.cell(r, c).value if c else None
    rows, grand = [], None
    for r in range(hr + 2, ws.max_row + 1):
        first = str(ws.cell(r, 1).value or "").strip()
        tenant = g(r, ct)
        if first.startswith("Grand Total") or (tenant and str(tenant).startswith("Grand Total")):
            grand = {"current": g(r, c_cur), "d030": g(r, c030), "d3160": g(r, c3160), "d6190": g(r, c6190),
                     "over90": g(r, cov), "pre": g(r, cpre), "total": g(r, ctot)}
            continue
        if not tenant or str(tenant).strip() in ("Type", "Tenant"):
            continue
        rows.append({"prop": "", "tenant": tenant, "status": g(r, cs), "current": g(r, c_cur),
                     "d030": g(r, c030), "d3160": g(r, c3160), "d6190": g(r, c6190),
                     "over90": g(r, cov), "pre": g(r, cpre), "total": g(r, ctot)})
    return rows, grand


def parse_rentroll(path):
    ws = load(path).active
    hr, cells = _find_header(ws, ["unit", "market rent"])
    if not hr:
        return [], None, {"res": 0, "com": 0, "tot": 0}, False
    cu = _col(cells, "unit"); csq = _col(cells, "sqft"); cbed = _col(cells, "bedroom")
    cbath = _col(cells, "bathroom"); cname = _col(cells, "name"); clt = _col(cells, "lease type")
    cmi = _col(cells, "move in"); clf = _col(cells, "lease from"); clto = _col(cells, "lease to")
    cmk = _col(cells, "market rent"); ctr = _col(cells, "tenant rent"); cdep = _col(cells, "deposit")
    has_bedbath = bool(cbed and cbath)

    def g(r, c):
        return ws.cell(r, c).value if c else None
    rows, total, counts = [], None, {}
    for r in range(hr + 1, ws.max_row + 1):
        unit = ws.cell(r, cu).value if cu else None
        if unit is None:
            continue
        s = str(unit).strip()
        if s.startswith("Total") and g(r, cmk) is not None:
            total = {"sqft": g(r, csq), "market": g(r, cmk), "tenant": g(r, ctr), "dep": g(r, cdep)}
            continue
        if s in ("Residential", "Commercial") and isinstance(g(r, csq), (int, float)):
            counts["res" if s == "Residential" else "com"] = g(r, csq); continue
        name = g(r, cname)
        if name is None or s in ("Unit", "Property") or s.startswith(("Total", "Grand Total")):
            continue
        rows.append({"unit": unit, "sqft": g(r, csq), "bed": g(r, cbed), "bath": g(r, cbath),
                     "name": name, "ltype": g(r, clt), "movein": g(r, cmi), "lfrom": g(r, clf),
                     "lto": g(r, clto), "market": g(r, cmk), "trent": g(r, ctr), "dep": g(r, cdep)})
    if not counts:  # derive counts from lease type when not provided
        counts["com"] = sum(1 for x in rows if str(x["ltype"] or "").strip().lower() == "commercial")
        counts["res"] = len(rows) - counts["com"]
    counts["tot"] = (counts.get("res", 0) or 0) + (counts.get("com", 0) or 0)
    return rows, total, counts, has_bedbath


def parse_trailing(path):
    wb = load(path)
    ws = wb.active
    last = 1
    for c in range(2, ws.max_column + 1):
        if ws.cell(1, c).value not in (None, ""):
            last = c
    prior = last - 1 if last - 1 >= 2 else last
    yearago = last - 4 if last - 4 >= 2 else 2
    out = {"labels": {}}
    for r in range(1, ws.max_row + 1):
        lbl = ws.cell(r, 1).value
        if not lbl:
            continue
        out[str(lbl).strip()] = {"cur": ws.cell(r, last).value, "prior": ws.cell(r, prior).value,
                                 "yearago": ws.cell(r, yearago).value}
    out["labels"] = {"cur": ws.cell(1, last).value, "prior": ws.cell(1, prior).value, "yearago": ws.cell(1, yearago).value}
    return out


def gpr_from_t12(path, qmonths):
    wb = load(path)
    ws = wb.active
    date_row = gpr_row = None
    for r in range(1, min(ws.max_row, 12) + 1):
        vals = [ws.cell(r, c).value for c in range(2, 14)]
        if sum(1 for v in vals if isinstance(v, (datetime.datetime, datetime.date))) >= 6:
            date_row = r
        if isinstance(ws.cell(r, 1).value, str) and "gross potential rent" in ws.cell(r, 1).value.lower():
            gpr_row = r
    if not date_row or not gpr_row:
        return None
    total = 0.0
    for c in range(2, 14):
        d = ws.cell(date_row, c).value
        if isinstance(d, (datetime.datetime, datetime.date)) and d.month in qmonths:
            try:
                total += float(ws.cell(gpr_row, c).value or 0)
            except (TypeError, ValueError):
                pass
    return total


def gpr_from_rentroll(RR):
    """Fallback GPR when there's no T12: quarterly gross potential = 3 * monthly market rent."""
    tot = 0.0
    for x in RR:
        try:
            tot += float(x.get("market") or 0)
        except (TypeError, ValueError):
            pass
    return tot * 3


def read_comments_docx(data_dir):
    """If a '...Comments.docx' / '...Partner Update.docx' is in the data folder,
       return its paragraphs (skipping the title line). Else None."""
    import glob as _glob
    cands = [f for f in _glob.glob(os.path.join(data_dir, "*.docx"))
             if not os.path.basename(f).startswith("~$")
             and any(k in os.path.basename(f).lower() for k in ("comment", "partner update", "letter"))]
    if not cands:
        return None
    import zipfile
    xml = zipfile.ZipFile(cands[0]).read("word/document.xml").decode("utf-8", "ignore")
    paras = []
    for chunk in re.split(r"</w:p>", xml):
        text = "".join(re.findall(r"<w:t[^>]*>(.*?)</w:t>", chunk, re.S))
        text = html.unescape(re.sub(r"<[^>]+>", "", text)).strip()
        if text:
            paras.append(text)
    # drop a leading title line like "Q2 2026 Partner Update"
    if paras and re.search(r"partner update|report", paras[0], re.I) and len(paras[0]) < 40:
        paras = paras[1:]
    return paras or None


def tr_get(TR, key, field="cur", default=0.0):
    d = TR.get(key)
    if not d:
        return default
    v = d.get(field)
    try:
        return float(v) if v not in (None, "") else default
    except (TypeError, ValueError):
        return default


def compute_figs(IS, VAC, TR, gpr):
    gross = income_total(IS, "TOTAL INCOME") or tr_get(TR, "Gross income")
    totexp = income_total(IS, "TOTAL EXPENSES") or tr_get(TR, "Total Expenses")
    noi = income_total(IS, "NET OPERATING INCOME") or tr_get(TR, "NOI")
    interest = income_total(IS, "MORTGAGE INTEREST")
    principal = income_total(IS, "MORTGAGE PRINCIPAL")
    debt = income_total(IS, "TOTAL DEBT SERVICE") or (interest + principal) or tr_get(TR, "Debt Service")
    capimp = income_total(IS, "CAPITALIZED BUILDING IMPROVEMENTS COST")
    netinc = income_total(IS, "NET INCOME") or tr_get(TR, "Net Income") or (noi - debt - capimp)
    repair = tr_get(TR, "Repair Reserve Contribution", default=0.0)
    distrib = tr_get(TR, "Distributed Amount", default=netinc - repair)
    cash_avail = netinc - repair
    # a money-market release only makes sense when funding an actual (positive) distribution
    release = max(0.0, distrib - cash_avail) if distrib > 0.005 else 0.0
    # vacancy loss split by lease type
    vl = {"Fair Market": 0.0, "Stabilized": 0.0, "Commercial": 0.0}
    for b in VAC:
        for u in b["units"]:
            lt = (u.get("ltype") or "").strip()
            try:
                loss = float(u.get("loss") or 0)
            except (TypeError, ValueError):
                loss = 0
            if lt in vl:
                vl[lt] += loss
    return {
        "gross": gross, "totexp": totexp, "noi": noi, "interest": interest, "principal": principal,
        "debt": debt, "capimp": capimp, "netinc": netinc, "avail": noi - debt, "repair": repair,
        "distrib": distrib, "cash_avail": cash_avail, "release": release, "gpr": gpr or 0.0,
        "vac_mkt": vl["Fair Market"], "vac_aff": vl["Stabilized"], "vac_com": vl["Commercial"],
        "vac_tot": sum(vl.values()),
        "del_mkt": tr_get(TR, "Delinquencies Over 31 Days (Market)"),
        "del_aff": tr_get(TR, "Delinquencies Over 31 Days (Affordable)"),
        "del_com": tr_get(TR, "Delinquencies Over 31 Days (Commercial)"),
        "del_tot": tr_get(TR, "Delinquencies Over 31 Days (Market)") + tr_get(TR, "Delinquencies Over 31 Days (Affordable)")
                   + tr_get(TR, "Delinquencies Over 31 Days (Commercial)"),
        "gross_prior": tr_get(TR, "Gross income", "prior"), "exp_prior": tr_get(TR, "Total Expenses", "prior"),
    }


def main(argv):
    import sbt_build
    print("=" * 66)
    print("  Financial Report Generator - Quarterly Shareholder Report")
    print("=" * 66)
    data_dir = argv[1] if len(argv) > 1 and os.path.isdir(argv[1]) else None
    if not data_dir:
        # auto-find: a folder containing 1-*.xlsx and bank statement PDFs
        for base in [os.getcwd(), os.path.dirname(HERE)]:
            for root, dirs, files in os.walk(base):
                if any(f.startswith("1-") and f.endswith(".xlsx") for f in files) and \
                   any("bank statement" in f.lower() for f in files):
                    data_dir = root; break
                if root.count(os.sep) - base.count(os.sep) >= 3:
                    dirs[:] = []
            if data_dir:
                break
    if not data_dir:
        die('Data folder not found. Pass it explicitly:\n'
            '    python generate_report.py "C:\\...\\Fiancial report data"')
    print("Data folder : %s" % data_dir)

    cfg = discover(data_dir)
    # per-property cover photo: look for cover.jpg/png in the data folder, its parent,
    # or the parent's "Master Format" subfolder; fall back to the built-in default photo.
    parent = os.path.dirname(data_dir.rstrip("\\/"))
    cover = None
    for d in (data_dir, parent, os.path.join(parent, "Master Format")):
        for ext in ("jpg", "jpeg", "png"):
            cand = os.path.join(d, "cover." + ext)
            if os.path.exists(cand):
                cover = cand; break
        if cover:
            break
    cfg["_img"] = cover or ASSET_IMG
    if not os.path.exists(cfg["_img"]):
        die("No cover photo found. Put a cover.jpg in the property folder.")
    cfg["_chrome"] = find_chrome()
    meta = detect_meta(cfg)
    print("Property    : %s  (code %s)" % (meta["property"], meta["short"]))
    print("Quarter     : %s  (months: %s)" % (meta["qlabel"], ", ".join(meta["months"])))
    print("Cover photo : %s" % os.path.basename(cfg["_img"]))

    IS = parse_income(cfg["income"])
    VAC = parse_vacancy(cfg["vacancy"])
    AR, ARG = parse_ar(cfg["ar"])
    RR, RRT, RRC, RR_HASBB = parse_rentroll(cfg["rentroll"])
    TR = parse_trailing(cfg["trailing"])
    gpr = gpr_from_t12(cfg["t12"], meta["qmonths"]) if cfg.get("t12") else None
    if not gpr:
        gpr = gpr_from_rentroll(RR)
    figs = compute_figs(IS, VAC, TR, gpr)
    figs["has_bedbath"] = RR_HASBB
    figs["comments"] = read_comments_docx(data_dir)

    # sanity checks
    print("-" * 66)
    print("Gross income        : $%s" % money(figs["gross"]))
    print("Total expenses      : $%s" % money(figs["totexp"]))
    print("NOI                 : $%s" % money(figs["noi"]))
    print("Net income          : $%s" % money(figs["netinc"]))
    print("Recommended distrib.: $%s   (from trailing 'Distributed Amount')" % money(figs["distrib"]))
    print("Gross potential rent: $%s" % money(figs["gpr"]))
    print("Vacancy loss total  : $%s (%.2f%%)" % (money(figs["vac_tot"]),
          figs["vac_tot"] / figs["gpr"] * 100 if figs["gpr"] else 0))
    print("Delinquency >31 days: $%s (%.2f%%)" % (money(figs["del_tot"]),
          figs["del_tot"] / figs["gpr"] * 100 if figs["gpr"] else 0))
    loss_tr = tr_get(TR, "Loss to rent (Total Building), $") or tr_get(TR, "Loss to rent (Total Building)")
    if loss_tr and abs(loss_tr - figs["vac_tot"]) > 1:
        print("  [warn] vacancy-loss split ($%s) != trailing loss-to-rent ($%s) - check source files."
              % (money(figs["vac_tot"]), money(loss_tr)))
    print("-" * 66)
    print("Rendering... (Chrome + Excel)")

    outpath, pages, warnings = sbt_build.build_report(cfg, meta, IS, VAC, AR, ARG, RR, RRT, RRC, figs)
    print("=" * 66)
    print("SUCCESS  ->  %s" % outpath)
    print("Pages    :   %d" % pages)

    # editable Word of the text pages (At-a-Glance..Rent Roll)
    docx_path = None
    try:
        import sbt_word
        print("Building editable Word (text pages)...")
        docx_path = sbt_word.build_editable(cfg, meta, IS, VAC, AR, ARG, RR, RRT, RRC, figs)
        print("EDITABLE ->  %s" % docx_path)
    except Exception as e:
        warnings.append("Editable Word doc was NOT created (%s: %s). The PDF is still complete." % (type(e).__name__, e))
    print("-" * 66)
    print("REVIEW BEFORE SENDING:")
    print("  * Recommended distribution ($%s) is the default from the trailing summary;" % money(figs["distrib"]))
    print("    confirm the final number with ownership.")
    for w in warnings:
        print("  * " + w)
    print("=" * 66)


if __name__ == "__main__":
    main(sys.argv)
