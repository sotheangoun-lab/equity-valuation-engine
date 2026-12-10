"""EVE Step 2 — clone the latest EVE model for a new company.

    python new_company.py --source "Models\\EVE_Model_COST_v2.xlsx" --config companies\\HD.yaml \
                          --out "Models\\EVE_Model_HD_v2.xlsx" [--cache-from "HD\\EVE_Model_HD.xlsx"]
    python new_company.py --source "Models\\EVE_Model_HD_v2.xlsx" --config companies\\COST.yaml \
                          --out "Models\\EVE_Model_COST_rebuilt.xlsx"   # rebuild test: matches the published COST model

What it does (package-level edits; never touches formulas except where listed):
  1. Makes the workbook year-agnostic (idempotent): every label, key and constant that
     spells a fiscal year (FY2027E, 2036, FY2026–36E …) becomes a formula on LastHistFY, so
     the same file works for any fiscal-year end. CaseGrid FY / keys and Output case_grid
     fiscal_year become formulas too.
  2. Writes the company inputs from the YAML config: ticker, source file, peers, Market
     manual inputs, weeks per year, scenario assumptions (yellow cells) and their notes,
     scheduled debt maturities.
  3. Clears the source company's notes (col D prose that names it) and the cached query
     tables (Data, Market, Beta, CompsData); optional --cache-from copies another model's
     query caches so the file shows the right company before Excel's Refresh All.
  4. Removes calcChain, sets iterative calc + full calc on load, asserts Excel limits.

After it runs: open in Excel → Data › Refresh All → F9 → Checks → Save.
"""
from __future__ import annotations

import argparse
import datetime as dt
import re
import shutil
import tempfile
import zipfile
from pathlib import Path

import yaml
from lxml import etree
from openpyxl.utils import column_index_from_string, get_column_letter

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
M = "{%s}" % NS
N = {"m": NS}
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

YEAR_SHEETS = ["DCF", "RevDCF", "Comps", "Valuation", "CaseGrid", "Checks", "WACC", "Schedules", "IS", "BS",
               "CF", "Hist_Analysis", "Assumptions", "Cover"]
NOTE_SHEETS = ["IS", "BS", "CF", "Schedules", "Hist_Analysis", "Assumptions", "WACC", "Checks"]
EXCEL_EPOCH = dt.date(1899, 12, 30)


# ======================================================================== package
class Book:
    def __init__(self, path: Path):
        self.tmp = Path(tempfile.mkdtemp())
        with zipfile.ZipFile(path) as z:
            z.extractall(self.tmp)
        self.wb = etree.parse(str(self.tmp / "xl/workbook.xml"))
        rels = etree.parse(str(self.tmp / "xl/_rels/workbook.xml.rels"))
        rid = {r.get("Id"): r.get("Target") for r in rels.getroot()}
        self.sheet_file = {}
        for s in self.wb.getroot().iter(M + "sheet"):
            self.sheet_file[s.get("name")] = self.tmp / "xl" / rid[s.get("{%s}id" % R_NS)]
        ss = etree.parse(str(self.tmp / "xl/sharedStrings.xml"))
        self.strings = ["".join(si.itertext()) for si in ss.getroot().findall("m:si", N)]
        self.trees = {}

    def sheet(self, name):
        if name not in self.trees:
            self.trees[name] = etree.parse(str(self.sheet_file[name]))
        return self.trees[name]

    def cells(self, name):
        return self.sheet(name).getroot().iter(M + "c")

    def cell(self, name, ref, create=True):
        root = self.sheet(name).getroot()
        sd = root.find("m:sheetData", N)
        rnum = int(re.sub(r"[A-Z]", "", ref))
        row = sd.find(f"m:row[@r='{rnum}']", N)
        if row is None:
            if not create:
                return None
            row = etree.SubElement(sd, M + "row", r=str(rnum))
            rows = sorted(sd.findall("m:row", N), key=lambda x: int(x.get("r")))
            for r_ in rows:
                sd.remove(r_)
                sd.append(r_)
        c = row.find(f"m:c[@r='{ref}']", N)
        if c is None:
            if not create:
                return None
            c = etree.SubElement(row, M + "c", r=ref)
            cs = sorted(row.findall("m:c", N), key=lambda x: column_index_from_string(re.sub(r"\d", "", x.get("r"))))
            for x in cs:
                row.remove(x)
                row.append(x)
        return c

    def text(self, c):
        """Display text of a constant cell, else None."""
        if c.find("m:f", N) is not None:
            return None
        v = c.find("m:v", N)
        if c.get("t") == "s" and v is not None:
            return self.strings[int(v.text)]
        if c.get("t") == "inlineStr":
            return "".join(c.find("m:is", N).itertext())
        return None

    def label(self, c):
        """Text of a constant cell or the cached text result of a formula cell."""
        t = self.text(c)
        if t is not None:
            return t
        v = c.find("m:v", N)
        return v.text if (c.get("t") == "str" and v is not None) else None

    def number(self, c):
        if c.find("m:f", N) is not None or c.get("t") in ("s", "inlineStr", "str", "b", "e"):
            return None
        v = c.find("m:v", N)
        return float(v.text) if v is not None and v.text not in (None, "") else None

    def save(self, out: Path):
        for name, t in self.trees.items():
            t.write(str(self.sheet_file[name]), xml_declaration=True, encoding="UTF-8", standalone=True)
        self.wb.write(str(self.tmp / "xl/workbook.xml"), xml_declaration=True, encoding="UTF-8", standalone=True)
        out.parent.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
            for p in sorted(self.tmp.rglob("*")):
                if p.is_file():
                    z.write(p, p.relative_to(self.tmp).as_posix())
        shutil.rmtree(self.tmp)


# ======================================================================== cell writers
def _clear(c):
    for tag in ("f", "v", "is"):
        for e in c.findall(f"m:{tag}", N):
            c.remove(e)
    if "t" in c.attrib:
        del c.attrib["t"]


def set_text(c, s):
    _clear(c)
    if s is None or s == "":
        return
    c.set("t", "inlineStr")
    is_ = etree.SubElement(c, M + "is")
    t = etree.SubElement(is_, M + "t")
    t.text = str(s)
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")


def set_num(c, x):
    _clear(c)
    if x is None:
        return
    if isinstance(x, (dt.date, dt.datetime)):
        d = x.date() if isinstance(x, dt.datetime) else x
        x = (d - EXCEL_EPOCH).days
    v = etree.SubElement(c, M + "v")
    v.text = repr(float(x)) if not float(x).is_integer() else str(int(x))


def set_value(c, x):
    if isinstance(x, str):
        set_text(c, x)
    else:
        set_num(c, x)


def set_formula(c, f, string_result=False):
    _clear(c)
    if string_result:
        c.set("t", "str")
    fe = etree.SubElement(c, M + "f")
    fe.text = f


# ======================================================================== 1. year-agnostic
_YEAR = re.compile(r"(FY)?(20[1-4]\d)(E?)((?:–|-)(\d\d)E)?")


def year_formula(text: str, lfy: int):
    """'EBIT margin FY2036E' -> '"EBIT margin FY"&(LastHistFY+10)&"E"'. None if no year."""
    parts, pos, found = [], 0, False
    for mt in _YEAR.finditer(text):
        y = int(mt.group(2))
        if not 2010 <= y <= 2045:
            continue
        found = True
        if mt.start() > pos:
            parts.append(_q(text[pos:mt.start()]))
        k = y - lfy
        parts.append(_q(mt.group(1) or "") if mt.group(1) else None)
        parts.append(f"(LastHistFY{k:+d})" if k else "LastHistFY")
        if mt.group(3):
            parts.append(_q("E"))
        if mt.group(4):
            y2 = 2000 + int(mt.group(5)) if int(mt.group(5)) < 60 else 1900 + int(mt.group(5))
            parts.append(_q(mt.group(4)[0]))
            parts.append(f"RIGHT(LastHistFY{y2 - lfy:+d},2)")
            parts.append(_q("E"))
        pos = mt.end()
    if not found:
        return None
    if pos < len(text):
        parts.append(_q(text[pos:]))
    return "&".join(p for p in parts if p)


def _q(s):
    """Quoted Excel text constant; split into ≤ 250-character pieces (Excel's 255 limit)."""
    if not s:
        return None
    return "&".join('"' + s[i:i + 250].replace('"', '""') + '"' for i in range(0, len(s), 250))


def make_year_agnostic(book: Book, lfy: int, skip_notes: set):
    n = 0
    for sh in YEAR_SHEETS:
        for c in list(book.cells(sh)):
            ref = c.get("r")
            col = re.sub(r"\d", "", ref)
            s = book.text(c)
            if s is not None:
                if (sh, ref) in skip_notes:
                    continue
                f = year_formula(s, lfy)
                if f:
                    set_formula(c, f, string_result=True)
                    n += 1
    # Output: labels (col E) that spell a fiscal year
    for c in list(book.cells("Output")):
        if c.get("r").startswith("E") and (book.text(c) or ""):
            f = year_formula(book.text(c), lfy)
            if f:
                set_formula(c, f, string_result=True)
                n += 1
    # CaseGrid: FY constants and keys
    for c in list(book.cells("CaseGrid")):
        ref = c.get("r")
        col, row = re.sub(r"\d", "", ref), int(re.sub(r"[A-Z]", "", ref))
        if col == "C" and 7 <= row <= 296:
            x = book.number(c)
            if x and 2010 <= x <= 2045:
                set_formula(c, f"LastHistFY{int(x) - lfy:+d}")
                n += 1
    # Output: case_grid fiscal_year constants
    out_rows = {}
    for c in book.cells("Output"):
        ref = c.get("r")
        if ref.startswith("C") and book.text(c) == "case_grid":
            out_rows[int(ref[1:])] = True
    for r in out_rows:
        c = book.cell("Output", f"G{r}")
        x = book.number(c)
        if x and 2010 <= x <= 2045:
            set_formula(c, f"LastHistFY{int(x) - lfy:+d}")
            n += 1
    # Formulas with a literal year inside a text constant
    for sh in YEAR_SHEETS:
        for c in book.cells(sh):
            f = c.find("m:f", N)
            if f is not None and f.text and re.search(r'"[^"]*FY20[1-4]\dE[^"]*"', f.text):
                def rep(mt):
                    inner = year_formula(mt.group(0)[1:-1], lfy)
                    return "(" + inner + ")" if inner else mt.group(0)
                f.text = re.sub(r'"[^"]*FY20[1-4]\dE[^"]*"', rep, f.text)
                n += 1
    return n


# ======================================================================== 2. company inputs
def fiscal_weeks(rule: str, years):
    """Weeks per fiscal year for a 52/53-week calendar: 'sunday_nearest_<mon><day>' (e.g. jan31, aug31)."""
    mt = re.match(r"sunday_nearest_([a-z]{3})(\d+)", rule)
    mon = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"].index(mt.group(1)) + 1
    day = int(mt.group(2))

    def fye(fy):
        # retail convention: a Jan/Feb year-end belongs to the prior fiscal year (FY2025 ends ~1 Feb 2026)
        cal = fy + 1 if mon <= 2 else fy
        anchor = dt.date(cal, mon, day)
        fwd = (6 - anchor.weekday()) % 7          # days to the next Sunday (0 if a Sunday)
        return anchor + dt.timedelta(days=fwd if fwd <= 3 else fwd - 7)
    return {y: (fye(y) - fye(y - 1)).days // 7 for y in years}, fye


def apply_config(book: Book, cfg: dict, lfy_new: int):
    t = cfg["ticker"]
    # Inputs
    set_text(book.cell("Inputs", "C5"), t)
    set_text(book.cell("Inputs", "D5"), f"Company ticker, as used in the pipeline (evp run {t})")
    set_text(book.cell("Inputs", "C6"), cfg["source_path"])
    if "val_date" in cfg:
        set_num(book.cell("Inputs", "C7"), cfg["val_date"])
    # Peers (tbl_peers Comps A6:B13) and subject label
    peers = cfg["peers"]
    for i in range(8):
        a, b = book.cell("Comps", f"A{6 + i}", create=(i < len(peers))), book.cell("Comps", f"B{6 + i}",
                                                                                 create=(i < len(peers)))
        if i < len(peers):
            set_text(a, peers[i][0]), set_text(b, peers[i][1])
        else:
            for c in (a, b):
                if c is not None:
                    _clear(c)
    set_formula(book.cell("Comps", "B17"), f'"{cfg["short_name"]} (subject)"', string_result=True)
    # Market manual inputs: F value, G as-of, H source
    keys = {}
    for c in book.cells("Market"):
        if c.get("r").startswith("A") and book.text(c):
            keys[book.text(c)] = int(c.get("r")[1:])
    mm = dict(cfg.get("market_manual") or {})
    # the source company's manual share price must never survive as the new company's fallback
    mm.setdefault("share_price", [None, None, "Manual fallback — enter the close at ValDate if the live price fails"])
    for k, spec in mm.items():
        r = keys[k]
        val, asof, src = spec
        set_value(book.cell("Market", f"F{r}"), val)
        set_num(book.cell("Market", f"G{r}"), asof) if asof else _clear(book.cell("Market", f"G{r}"))
        set_text(book.cell("Market", f"H{r}"), src)
    # Weeks per fiscal year (Assumptions row 8: E = first actual, O:X forecast)
    hist0 = lfy_new - 9
    wk, _ = fiscal_weeks(cfg["fye_rule"], range(hist0, lfy_new + 11))
    set_num(book.cell("Assumptions", "E8"), wk[hist0])
    for j, col in enumerate("OPQRSTUVWX"):
        set_num(book.cell("Assumptions", f"{col}8"), wk[lfy_new + 1 + j])
    long = [y for y in range(lfy_new + 1, lfy_new + 11) if wk[y] == 53]
    set_text(book.cell("Assumptions", "D8"),
             f"FY{hist0} = {wk[hist0]} wks (rule: {cfg['fye_rule']}). History from period ends. "
             f"Forecast 53-wk years: {', '.join(f'FY{y}E' for y in long) or 'none'}")
    # Assumptions: key|scenario rows, columns Y (yrs 1–5) and Z (yr 10), D note
    rows = {}
    for c in book.cells("Assumptions"):
        if c.get("r").startswith("A") and book.label(c) and "|" in book.label(c):
            rows[book.label(c)] = int(c.get("r")[1:])
    sc = {"bear": 1, "base": 2, "bull": 3}
    for key, spec in cfg["assumptions"].items():
        for s, val in spec.items():
            if s == "note":
                continue
            r = rows[f"{key}|{sc[s]}"]
            y, z = (val if isinstance(val, list) else [val, None])
            cy, cz = book.cell("Assumptions", f"Y{r}"), book.cell("Assumptions", f"Z{r}")
            if cy.find("m:f", N) is not None:
                raise SystemExit(f"Assumptions Y{r} ({key}|{sc[s]}) is a formula, not an input")
            set_num(cy, y)
            if z is not None:
                set_num(cz, z)
        notes = spec.get("note")
        if isinstance(notes, dict):
            for s, txt in notes.items():
                set_text(book.cell("Assumptions", f"D{rows[f'{key}|{sc[s]}']}"), txt)
        elif notes:
            set_text(book.cell("Assumptions", f"D{rows[f'{key}|2']}"), notes)
    # Bear / Bull rows that follow Base (formula in Y) and have no note: label them, as in the original model
    for k, r in rows.items():
        if k.endswith(("|1", "|3")):
            d = book.cell("Assumptions", f"D{r}")
            if book.cell("Assumptions", f"Y{r}").find("m:f", N) is not None and not book.text(d):
                set_text(d, "Same as Base")
    # Scheduled debt maturities (Schedules row debt_maturities, forecast years 2..10; year 1 = BS current)
    srow = None
    for c in book.cells("Schedules"):
        if c.get("r").startswith("A") and book.text(c) == "debt_maturities":
            srow = int(c.get("r")[1:])
    mats = cfg.get("debt_maturities", {})
    for j, col in enumerate("PQRSTUVWX"):
        fy = lfy_new + 2 + j
        set_num(book.cell("Schedules", f"{col}{srow}"), -abs(mats.get(fy, 0)))
    # Company history inputs on Hist_Analysis (constants, not in the pipeline): {key: {FY: value}}, 0 elsewhere
    hrow = {}
    for c in book.cells("Hist_Analysis"):
        if c.get("r").startswith("A") and book.text(c):
            hrow[book.text(c)] = int(c.get("r")[1:])
    for key, byfy in (cfg.get("history_inputs") or {}).items():
        r = hrow[key]
        for j, col in enumerate("EFGHIJKLMN"):
            set_num(book.cell("Hist_Analysis", f"{col}{r}"), (byfy or {}).get(lfy_new - 9 + j, 0))
    # Text inside formulas that names the source company: {old: new}, applied to every formula
    reps = cfg.get("formula_text_replace") or {}
    if reps:
        for sh in book.sheet_file:
            for c in book.cells(sh):
                f = c.find("m:f", N)
                if f is not None and f.text:
                    for old, new in reps.items():
                        f.text = f.text.replace(old, new)
    # Explicit cell overrides {Sheet!A1: text}
    for ref, val in (cfg.get("cells") or {}).items():
        sh, a1 = ref.split("!")
        if isinstance(val, str) and val.startswith("="):
            set_formula(book.cell(sh, a1), val[1:], string_result=True)
        else:
            set_value(book.cell(sh, a1), val)


def clear_company_notes(book: Book, words, skip: set, lfy_src: int):
    """Clear col-D notes that describe the source company: they name it, cite one of its historical
    years, or are scenario rationale (Assumptions rows keyed metric|scenario). Forecast-year notes stay
    (they become formulas in make_year_agnostic)."""
    # whole words only: "COST" must not match cost_of_debt / cost_of_revenue
    wpat = re.compile(r"\b(?:" + "|".join(map(re.escape, words)) + r")\b", re.I) if words else None
    n = 0
    akeys = {}
    for c in book.cells("Assumptions"):
        if c.get("r").startswith("A") and book.label(c) and "|" in book.label(c):
            akeys[int(c.get("r")[1:])] = True
    for sh in NOTE_SHEETS:
        if sh in ("WACC", "Checks"):
            continue
        for c in book.cells(sh):
            ref = c.get("r")
            if (sh, ref) in skip or not ref.startswith("D"):
                continue
            s = book.text(c)
            if not s:
                continue
            hist_year = any(2010 <= int(y) <= lfy_src for y in re.findall(r"20[1-4]\d", s))
            scen_row = sh == "Assumptions" and int(ref[1:]) in akeys
            if (wpat and wpat.search(s)) or hist_year or scen_row:
                set_text(c, "")
                n += 1
    return n


def replace_labels(book: Book, cfg: dict):
    """Constant labels that name the source company: {old: new}, any sheet. Runs before the
    year transform, so labels that also contain years are still plain text here."""
    treps = cfg.get("text_replace") or {}
    if treps:
        for sh in book.sheet_file:
            if sh in ("Data", "CompsData", "Beta"):
                continue
            for c in book.cells(sh):
                t = book.text(c)
                if t and any(o in t for o in treps):
                    for o, n_ in treps.items():
                        t = t.replace(o, n_)
                    set_text(c, t)


# ======================================================================== 3. caches
def clear_range(book, sheet, c1, r1, c2, r2):
    for c in list(book.cells(sheet)):
        ref = c.get("r")
        col, row = column_index_from_string(re.sub(r"\d", "", ref)), int(re.sub(r"[A-Z]", "", ref))
        if c1 <= col <= c2 and r1 <= row <= r2:
            _clear(c)


def write_table(book, sheet, top_left, rows):
    col0 = column_index_from_string(re.sub(r"\d", "", top_left))
    row0 = int(re.sub(r"[A-Z]", "", top_left))
    for i, r in enumerate(rows):
        for j, v in enumerate(r):
            ref = f"{get_column_letter(col0 + j)}{row0 + i}"
            c = book.cell(sheet, ref)
            if c.get("s") is None and row0 + i > 2:
                above = book.cell(sheet, f"{get_column_letter(col0 + j)}{row0 + i - 1}", create=False)
                if above is not None and above.get("s"):
                    c.set("s", above.get("s"))
            if v is None or (isinstance(v, float) and v != v):
                _clear(c)
            else:
                set_value(c, v)


def load_data_csv(path):
    import pandas as pd
    d = pd.read_csv(path)
    d["period_end"] = pd.to_datetime(d["period_end"]).dt.date
    return [[r.item, int(r.fiscal_year), float(r.value_scaled), f"{r.item}|{int(r.fiscal_year)}", r.period_end]
            for r in d.itertuples()]


CACHES = [("Market", "K4:O20"), ("Beta", "A1:C62"), ("CompsData", "A1:G400"), ("CompsData", "J1:L12"),
          ("CompsData", "P1:V14")]


def _rc(a):
    return column_index_from_string(re.sub(r"\d", "", a)), int(re.sub(r"[A-Z]", "", a))


def resize_table(book: Book, sheet: str, top_left: str, n_rows: int):
    """Set the ref of the query table whose header starts at top_left to header + n_rows body rows."""
    rels = book.sheet_file[sheet].parent / "_rels" / (book.sheet_file[sheet].name + ".rels")
    if not rels.exists():
        return
    for tgt in re.findall(r'Target="\.\./tables/(table\d+\.xml)"', rels.read_text(encoding="utf-8")):
        tp = book.tmp / "xl/tables" / tgt
        t = tp.read_text(encoding="utf-8")
        ref = re.search(r'<table [^>]*ref="([A-Z]+\d+):([A-Z]+)(\d+)"', t)
        if ref and ref.group(1) == top_left:
            new = f"{ref.group(1)}:{ref.group(2)}{_rc(top_left)[1] + max(n_rows, 1)}"
            t = re.sub(r'(<table [^>]*ref=")[^"]+"', lambda m: m.group(1) + new + '"', t, count=1)
            t = re.sub(r'(<autoFilter ref=")[^"]+"', lambda m: m.group(1) + new + '"', t, count=1)
            tp.write_text(t, encoding="utf-8")


def copy_caches(book: Book, src):
    """Clear the source company's query caches; copy another model's caches (same company) if given."""
    import openpyxl
    wb = openpyxl.load_workbook(src, data_only=True, read_only=True) if src else None
    for sheet, rng in CACHES:
        a, b = rng.split(":")
        (c1, r1), (c2, r2) = _rc(a), _rc(b)
        clear_range(book, sheet, c1, r1 + 1, c2, r2 + 400)
        if wb is None or sheet not in wb.sheetnames:
            continue
        vals = [list(r) for r in wb[sheet].iter_rows(min_row=r1, max_row=r2 + 400, min_col=c1, max_col=c2,
                                                      values_only=True)]
        while vals and all(v is None for v in vals[-1]):
            vals.pop()
        if len(vals) <= 1 or vals[0][0] is None:
            continue  # nothing cached (e.g. a query the older model did not have)
        write_table(book, sheet, a, vals)
        # Table refs are left as in the source: resized query tables were dropped by Excel on open
        # (PD_Data, qCompsData) or kept their small size on refresh (qMarket) — HD build, 2026-12-08.


# ======================================================================== 4. finish
def finish(book: Book):
    tmp = book.tmp
    cc = tmp / "xl/calcChain.xml"
    if cc.exists():
        cc.unlink()
        rel = tmp / "xl/_rels/workbook.xml.rels"
        rel.write_text(re.sub(r'<Relationship [^>]*calcChain[^>]*/>', "", rel.read_text(encoding="utf-8")),
                       encoding="utf-8")
        ct = tmp / "[Content_Types].xml"
        ct.write_text(re.sub(r'<Override [^>]*calcChain[^>]*/>', "", ct.read_text(encoding="utf-8")),
                      encoding="utf-8")
    root = book.wb.getroot()
    cp = root.find("m:calcPr", N)
    if cp is None:
        cp = etree.SubElement(root, M + "calcPr")
    for k, v in dict(calcId="191029", iterate="1", iterateCount="100", iterateDelta="0.001",
                     fullCalcOnLoad="1").items():
        cp.set(k, v)
    if "calcMode" in cp.attrib:
        del cp.attrib["calcMode"]
    # Excel limits
    for name in book.sheet_file:
        for c in book.cells(name):
            f = c.find("m:f", N)
            if f is not None and f.text:
                assert len(f.text) <= 8192, f"{name}!{c.get('r')}: formula > 8,192 chars"
                for lit in re.findall(r'"((?:[^"]|"")*)"', f.text):
                    assert len(lit) <= 255, f"{name}!{c.get('r')}: text constant > 255 chars"


def main(argv=None):
    ap = argparse.ArgumentParser(description="Clone the latest EVE model for a new company")
    ap.add_argument("--source", required=True)
    ap.add_argument("--config", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--cache-from", help="older EVE model of the same company: copy its query caches")
    ap.add_argument("--data-csv", help="item,fiscal_year,value_scaled,period_end (Step 1 tbl_data) to "
                                       "pre-load the Data sheet before Excel's refresh")
    a = ap.parse_args(argv)
    cfg = yaml.safe_load(Path(a.config).read_text(encoding="utf-8"))
    book = Book(Path(a.source))
    # Inputs C9 is a formula (MAX(data_fy)); read its cached value
    c9 = book.cell("Inputs", "C9").find("m:v", N)
    lfy_src = int(float(c9.text)) if c9 is not None else int(cfg["source_last_fy"])
    skip = {tuple(r.split("!")) for r in (cfg.get("cells") or {})}
    replace_labels(book, cfg)
    n_notes = clear_company_notes(book, cfg.get("source_words", []), skip, lfy_src)
    n_year = make_year_agnostic(book, lfy_src, skip)
    if a.data_csv:
        rows = load_data_csv(a.data_csv)
        clear_range(book, "Data", 1, 2, 5, 5000)
        write_table(book, "Data", "A2", rows)
        lfy_new = max(r[1] for r in rows)
    else:
        lfy_new = int(cfg["last_fy"])
    copy_caches(book, Path(a.cache_from) if a.cache_from else None)
    apply_config(book, cfg, lfy_new)
    finish(book)
    book.save(Path(a.out))
    print(f"{a.out}: {n_year} year labels → formulas, {n_notes} source notes cleared, LFY {lfy_src} → {lfy_new}")


if __name__ == "__main__":
    main()
