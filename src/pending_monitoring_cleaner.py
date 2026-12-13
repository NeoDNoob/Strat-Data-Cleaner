"""Pending Monitoring Cleaner (Retail Pending Monitoring – SD2).

Works on the .xlsx XML directly instead of through openpyxl, because an openpyxl save would strip the
cross-sheet dropdowns (Reference!...) and the LET/FILTER formulas.

What it does
  1. Output holds only the store sheets: the Summary and PROC sheets are removed, along with their shapes,
     charts and named ranges. Other non-store sheets (Dashboard, Instructions, Template...) are removed too,
     unless a store sheet's formulas or dropdowns read from them. The Reference sheet stays because the
     store dropdowns read their lists from it. Also drops the calc chain and asks Excel to recalculate on open.
  2. Store sheets: trims formatting/rows far below the data, shrinks tables that run to row 1,048,576,
     rebuilds the Status conditional formatting and the dropdowns as one clean full-column rule per column,
     points dropdowns at the full Reference list, and drops dropdowns left on notes columns by copy-paste.
     Every store sheet is read by its own header row, so stores with their own columns (extra dropdowns,
     a "Date Posted" or "Lead Status" column, a header that is not on row 1, a different status list)
     are cleaned the same way. Dropdowns and colour rules on a store's unique columns are kept.
  3. Item Description (SOH): an entry that is not in the column's dropdown list moves to the
     "Item Description Manual Input" column (added after any text already there); one that only differs
     in capitals/spacing is re-spelled to the list.
  4. Safe data fixes: status casing/spacing ("To Prioritize" -> "TO PRIORITIZE"), typo'd text dates
     ("11//03/2026", "9.26.26"), a lone stray date at the bottom of a sheet.
  5. Drops unused shared strings.
Everything it cannot fix safely is reported (future dates, notes typed in Status, blank statuses...).

Entry point: process_pending_monitoring(file_path, progress=None) -> (rows, output_path, stats)
"""
import datetime
import html
import os
import posixpath
import re
import zipfile
from pathlib import Path

BUFFER_ROWS = 300            # formatted empty rows kept under the last entry of each store sheet
STRAY_GAP = 1000             # a lone value this far below the data is treated as a stray
HEADER_SCAN_ROWS = 10        # the header row of a store sheet is looked for in its first rows
# Sheets that are never stores (lower-case). Any other worksheet with a Date or Status column is a store.
REFERENCE_NAMES = ("reference", "references", "ref", "lists", "list", "dropdown", "dropdowns", "lookup", "lookups")
NON_STORE = {"summary", "proc", "dashboard", "instructions", "readme", "read me", "template"} | set(REFERENCE_NAMES)
# A dropdown on a column whose header contains one of these is a copy-paste leftover (free text goes there).
FREE_TEXT_HINTS = ("note", "remark", "comment", "manual", "reason", "feedback", "detail", "address", "message", "link")
X14_DV_URI = "{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"
MAX_ROW = 1048576
EXCEL_EPOCH = datetime.date(1899, 12, 30)


# ----------------------------------------------------------------------------------------- helpers
def col_to_num(col):
    n = 0
    for ch in col:
        n = n * 26 + ord(ch) - 64
    return n


def num_to_col(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def split_ref(ref):
    m = re.match(r"\$?([A-Z]{1,3})\$?(\d+)$", ref)
    return m.group(1), int(m.group(2))


def sqref_cells(sqref):
    """Yields (col_letter, first_row, last_row) for every column a sqref touches (K2:K9, K5, K:K)."""
    for part in sqref.split():
        a, _, b = part.partition(":")
        ma = re.fullmatch(r"\$?([A-Z]{1,3})\$?(\d*)", a)
        mb = re.fullmatch(r"\$?([A-Z]{1,3})\$?(\d*)", b) if b else ma
        if not ma or not mb:
            continue                                            # whole rows (2:9): no single column
        r1, r2 = int(ma.group(2) or 1), int(mb.group(2) or MAX_ROW)
        for c in range(col_to_num(ma.group(1)), col_to_num(mb.group(1)) + 1):
            yield num_to_col(c), r1, r2


def unesc(s):
    return html.unescape(s)


def esc(s):
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")


def norm_status(s):
    return re.sub(r"\s+", " ", str(s)).strip().upper()


# ----------------------------------------------------------------------------------------- shared strings
class SharedStrings:
    def __init__(self, xml):
        self.head = xml[:xml.index("<sst")]
        self.open_tag = re.search(r"<sst[^>]*>", xml).group(0)
        self.items = re.findall(r"<si>.*?</si>|<si/>", xml, re.S)
        self.text_of = [unesc("".join(re.findall(r"<t[^>]*>(.*?)</t>", si, re.S))) for si in self.items]
        self.index = {}
        for i, t in enumerate(self.text_of):
            self.index.setdefault(t, i)

    def text(self, i):
        return self.text_of[int(i)]

    def get_or_add(self, text):
        if text in self.index:
            return self.index[text]
        sp = ' xml:space="preserve"' if text != text.strip() else ""
        self.items.append(f"<si><t{sp}>{esc(text)}</t></si>")
        self.text_of.append(text)
        self.index[text] = len(self.items) - 1
        return self.index[text]


CELL_RE = re.compile(r'<c r="([A-Z]{1,3})(\d+)"([^>]*?)(?:/>|>(.*?)</c>)', re.S)
ROW_RE = re.compile(r'<row r="(\d+)"[^>]*?(?:/>|>(.*?)</row>)', re.S)


def cell_text(attrs, body, sst):
    """Plain text/number of a cell, or None when empty."""
    if not body:
        return None
    if 't="inlineStr"' in attrs:
        return unesc("".join(re.findall(r"<t[^>]*>(.*?)</t>", body, re.S)))
    v = re.search(r"<v>(.*?)</v>", body, re.S)
    if not v:
        return "" if "<f" in body else None
    if 't="s"' in attrs:
        return sst.text(v.group(1))
    return unesc(v.group(1))


# ----------------------------------------------------------------------------------------- package
def read_package(path):
    with zipfile.ZipFile(path) as z:
        order = z.namelist()
        return order, {n: z.read(n) for n in order}


def write_package(path, order, parts):
    tmp = str(path) + ".tmp"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as z:
        for n in order:
            if n in parts:
                data = parts[n]
                z.writestr(n, data.encode("utf-8") if isinstance(data, str) else data)
    os.replace(tmp, path)


def sheet_map(parts):
    """[(name, sheetId-index, path)] in workbook order."""
    wb = parts["xl/workbook.xml"].decode("utf-8")
    rels = parts["xl/_rels/workbook.xml.rels"].decode("utf-8")
    targets = {}
    for rel in re.findall(r"<Relationship [^>]*>", rels):
        rid = re.search(r'\bId="([^"]+)"', rel).group(1)
        targets[rid] = re.search(r'Target="([^"]+)"', rel).group(1)
    out = []
    for tag in re.findall(r"<sheet\b[^>]*/>", wb):
        name, rid = re.search(r'\bname="([^"]+)"', tag).group(1), re.search(r'\br:id="([^"]+)"', tag).group(1)
        t = targets[rid].lstrip("/")
        out.append((unesc(name), rid, t if t.startswith("xl/") else "xl/" + t))
    return out


# ----------------------------------------------------------------------------------------- step 1: non-store sheets
def rels_path_of(path):
    d, b = posixpath.split(path)
    return f"{d}/_rels/{b}.rels"


def rel_targets(parts, path):
    """Package paths of the internal parts that `path` links to (drawings, charts, tables, comments...)."""
    rp = rels_path_of(path)
    if rp not in parts:
        return []
    out = []
    for rel in re.findall(r"<Relationship\b[^>]*>", parts[rp].decode("utf-8")):
        if 'TargetMode="External"' in rel:
            continue
        t = unesc(re.search(r'Target="([^"]+)"', rel).group(1))
        out.append(t.lstrip("/") if t.startswith("/") else posixpath.normpath(posixpath.join(posixpath.dirname(path), t)))
    return out


def reachable(parts, roots):
    seen, todo = set(), list(roots)
    while todo:
        p = todo.pop()
        if p in seen or p not in parts:
            continue
        seen.add(p)
        todo.extend(rel_targets(parts, p))
    return seen


def references_sheet(text, name):
    """True when formula text reads from sheet `name` ('Sheet Name'!A1 or Sheet!A1)."""
    quoted = "'" + name.replace("'", "''") + "'!"
    return quoted.lower() in text.lower() or \
        re.search(r"(?<![\w.'])" + re.escape(name) + r"!", text, re.I) is not None


def formula_text(xml):
    """Every formula on a sheet: cells, dropdown lists and conditional-formatting rules."""
    return "\n".join(unesc(f) for f in re.findall(
        r"<(?:f|formula|formula1|formula2|xm:f)\b[^>]*>(.*?)</(?:f|formula|formula1|formula2|xm:f)>", xml, re.S))


def remove_sheets(parts, names, report, open_on=None):
    """Removes the named sheets with everything only they use (drawings/shapes, charts, tables, comments),
    their sheet-scoped and sheet-pointing named ranges, and fixes the tab indexes that follow them."""
    names = set(names)
    sheets = sheet_map(parts)
    gone = [i for i, s in enumerate(sheets) if s[0] in names]
    if not gone:
        return
    gone_rids = {sheets[i][1] for i in gone}
    gone_paths = [sheets[i][2] for i in gone]
    gone_names = [sheets[i][0] for i in gone]
    before = reachable(parts, gone_paths)

    def new_index(i):
        return None if i in gone else i - sum(g < i for g in gone)

    wb = parts["xl/workbook.xml"].decode("utf-8")
    wb = re.sub(r"<sheet\b[^>]*/>", lambda m: "" if re.search(r'\br:id="([^"]+)"', m.group(0)).group(1) in gone_rids
                else m.group(0), wb)

    dropped_names = []

    def fix_name(m):
        whole, text = m.group(0), unesc(m.group(2))
        local = re.search(r'localSheetId="(\d+)"', m.group(1))
        if local and new_index(int(local.group(1))) is None or any(references_sheet(text, n) for n in gone_names):
            nm = re.search(r'\bname="([^"]+)"', m.group(1))
            if nm and not unesc(nm.group(1)).startswith("_xlnm."):
                dropped_names.append(unesc(nm.group(1)))
            return ""
        if local:
            return whole.replace(local.group(0), f'localSheetId="{new_index(int(local.group(1)))}"', 1)
        return whole
    wb = re.sub(r"<definedName\b([^>]*)>(.*?)</definedName>", fix_name, wb, flags=re.S)
    wb = re.sub(r"<definedNames>\s*</definedNames>", "", wb)

    left = len(sheets) - len(gone)
    for attr in ("activeTab", "firstSheet"):
        def fix_tab(m):
            i = int(m.group(1))
            ni = new_index(i)
            ni = (i - sum(g < i for g in gone)) if ni is None else ni
            return f'{attr}="{min(max(ni, 0), max(left - 1, 0))}"'
        wb = re.sub(r'\b%s="(\d+)"' % attr, fix_tab, wb)
    parts["xl/workbook.xml"] = wb.encode("utf-8")

    rels = parts["xl/_rels/workbook.xml.rels"].decode("utf-8")
    rels = re.sub(r"<Relationship\b[^>]*/>", lambda m: "" if re.search(r'\bId="([^"]+)"', m.group(0)).group(1)
                  in gone_rids else m.group(0), rels)
    parts["xl/_rels/workbook.xml.rels"] = rels.encode("utf-8")

    # delete what only the removed sheets used: anything they reached that the rest of the file no longer reaches
    still = reachable(parts, ["xl/workbook.xml"] + [p for p in rel_targets(parts, "_rels/.rels")])
    doomed = {p for p in before if p not in still}
    for p in doomed:
        parts.pop(p, None)
        parts.pop(rels_path_of(p), None)
    ct = parts["[Content_Types].xml"].decode("utf-8")
    ct = re.sub(r'<Override\b[^>]*\bPartName="/([^"]+)"[^>]*/>', lambda m: "" if m.group(1) in doomed else m.group(0), ct)
    parts["[Content_Types].xml"] = ct.encode("utf-8")

    # exactly one selected tab, the active one (a removed tab may have been the selected one); the file opens on
    # `open_on` (the first store) when given
    wb = parts["xl/workbook.xml"].decode("utf-8")
    names_now = [n for n, _, _ in sheet_map(parts)]
    if open_on in names_now:
        active = names_now.index(open_on)
        wb = re.sub(r'\bactiveTab="\d+"', f'activeTab="{active}"', wb) if "activeTab=" in wb else \
            re.sub(r"<workbookView\b", f'<workbookView activeTab="{active}"', wb, count=1)
        wb = re.sub(r'\bfirstSheet="\d+"', 'firstSheet="0"', wb)
        parts["xl/workbook.xml"] = wb.encode("utf-8")
    else:
        active = re.search(r'\bactiveTab="(\d+)"', wb)
        active = int(active.group(1)) if active else 0
    for i, (_, _, path) in enumerate(sheet_map(parts)):
        if path not in parts:
            continue
        x = parts[path].decode("utf-8")
        y = re.sub(r'\s+tabSelected="[^"]*"', "", x)
        if i == active:
            y = re.sub(r"<sheetView\b", '<sheetView tabSelected="1"', y, count=1)
        if y != x:
            parts[path] = y.encode("utf-8")

    report["actions"].append(f"Removed sheet(s): {', '.join(gone_names)} (output keeps only the store sheets"
                             f"{' and the dropdown lists' if left > 0 else ''})")
    if dropped_names:
        report["actions"].append(f"Removed named range(s) that pointed at removed sheets: {', '.join(dropped_names)}")


def drop_calc_chain(parts):
    """The calc chain lists every formula cell by sheet; Excel rebuilds it. Also force a full recalc on open."""
    parts.pop("xl/calcChain.xml", None)
    rels = parts["xl/_rels/workbook.xml.rels"].decode("utf-8")
    parts["xl/_rels/workbook.xml.rels"] = re.sub(r'<Relationship [^>]*calcChain[^>]*/>', "", rels).encode("utf-8")
    ct = parts["[Content_Types].xml"].decode("utf-8")
    parts["[Content_Types].xml"] = re.sub(r'<Override PartName="/xl/calcChain.xml"[^>]*/>', "", ct).encode("utf-8")
    wb = parts["xl/workbook.xml"].decode("utf-8")
    if "fullCalcOnLoad" not in wb:
        wb = re.sub(r"<calcPr([^>]*?)/>", r'<calcPr\1 fullCalcOnLoad="1"/>', wb, count=1)
    parts["xl/workbook.xml"] = wb.encode("utf-8")



def hnorm(h):
    return re.sub(r"\s+", " ", str(h)).strip().lower()


def is_text(attrs):
    """Shared, inline or formula text. Numbers may carry t="n" (files saved by other tools) or no t at all."""
    return re.search(r'\bt="(?:s|str|inlineStr)"', attrs) is not None


def has_value(attrs, body, sst):
    """True when the cell shows something. A formula counts only when its last result is not blank, so columns
    of formulas filled far down (=IF(A9="","",...)) do not count as entries."""
    if not body:
        return False
    if "<f" in body:
        v = re.search(r"<v>(.*?)</v>", body, re.S)
        return bool(v and v.group(1).strip())
    t = cell_text(attrs, body, sst)
    return t is not None and str(t).strip() != ""


# ----------------------------------------------------------------------------------------- reference lists
class Reference:
    """The sheet the dropdowns read their lists from (Reference, Lists, ...)."""

    def __init__(self, name, xml, sst):
        self.name = name
        self.cells = {}                                         # col -> {row: text}
        for _, body in ROW_RE.findall(xml):
            for col, row, attrs, cbody in CELL_RE.findall(body or ""):
                t = cell_text(attrs, cbody, sst)
                if t not in (None, ""):
                    self.cells.setdefault(col, {})[int(row)] = str(t).strip()
        self.last = {c: max(rows) for c, rows in self.cells.items()}
        status_col = next((c for c in sorted(self.cells, key=col_to_num)
                           if "status" in hnorm(self.cells[c].get(1, ""))), "C")
        self.status = [v for r, v in sorted(self.cells.get(status_col, {}).items()) if r > 1]


def list_choices(formula, ref):
    """The choices of a list dropdown ("A,B,C" or a Reference range), or None when they cannot be read here."""
    f = formula.strip()
    if f.startswith('"') and f.endswith('"'):
        return [x.strip() for x in f[1:-1].split(",") if x.strip()]
    m = parse_range(f)
    if not ref or not m or m["sheet"].lower() != ref.name.lower() or m["c1"] != m["c2"]:
        return None
    col = ref.cells.get(m["c1"], {})
    return [col[r] for r in range(m["r1"], m["r2"] + 1) if r in col]


def parse_range(formula):
    m = re.fullmatch(r"(.+)!(\$?)([A-Z]+)(\$?)(\d+):(\$?)([A-Z]+)(\$?)(\d+)", formula.strip())
    if not m:
        return None
    sheet = m.group(1)
    if sheet.startswith("'") and sheet.endswith("'"):
        sheet = sheet[1:-1].replace("''", "'")
    return {"prefix": m.group(1), "sheet": sheet, "d1": m.group(2), "c1": m.group(3), "d1r": m.group(4),
            "r1": int(m.group(5)), "d2": m.group(6), "c2": m.group(7), "d2r": m.group(8), "r2": int(m.group(9))}


def widen_reference(formula, ref):
    """Reference!$B$2:$B$534 -> Reference!$B$2:$B$569 (the real end of that list). Never shrinks a range."""
    m = parse_range(formula)
    if not ref or not m or m["sheet"].lower() != ref.name.lower() or m["c1"] != m["c2"]:
        return formula
    end = max(m["r2"], ref.last.get(m["c1"], 0))
    start = max(m["r1"], 2)                                     # row 1 is the list's header, not a choice
    return f"{m['prefix']}!{m['d1']}{m['c1']}{m['d1r']}{start}:{m['d2']}{m['c2']}{m['d2r']}{end}"


# ----------------------------------------------------------------------------------------- dates
DATE_FORMATS = ("%m/%d/%Y", "%m/%d/%y", "%Y-%m-%d", "%m-%d-%Y", "%m-%d-%y", "%m.%d.%Y", "%m.%d.%y",
                "%B %d %Y", "%b %d %Y")


def parse_text_date(s, lo, hi):
    """Typo-tolerant m/d/y parse; accepted only when it lands inside the sheet's own date range."""
    t = re.sub(r"([/.\-])\1+", r"\1", s.strip())          # 11//03/2026 -> 11/03/2026
    t = re.sub(r"[,]", " ", t)
    m = re.fullmatch(r"(\d{1,2})([/.\-])(\d{1,2})\2(\d{3})", t)  # 7/16/026 -> 7/16/2026
    if m:
        t = f"{m.group(1)}/{m.group(3)}/2{m.group(4)}"
    for fmt in DATE_FORMATS:
        try:
            d = datetime.datetime.strptime(re.sub(r"\s+", " ", t), fmt).date()
        except ValueError:
            continue
        if lo and hi and lo - datetime.timedelta(days=45) <= d <= hi + datetime.timedelta(days=45):
            return d
    return None


# ----------------------------------------------------------------------------------------- step 2: store sheets
def header_roles(headers):
    """Date and Status columns by header name. Each store may word them its own way ("Date Posted",
    "Lead Status"); an exact "Date"/"Status" wins over a partial match, then the left-most column."""
    by = {c: hnorm(h) for c, h in headers.items()}
    cols = sorted(by, key=col_to_num)

    def pick(*tests):
        for test in tests:
            for c in cols:
                if test(by[c]):
                    return c
        return None
    roles = {}
    d = pick(lambda h: h == "date", lambda h: h.startswith("date"), lambda h: re.search(r"\bdate\b", h))
    s = pick(lambda h: h == "status", lambda h: re.search(r"\bstatus\b", h))
    if d:
        roles["date"] = d
    if s:
        roles["status"] = s
    return roles


def find_header(rows, sst):
    """(header_row, {col: header}) from the first HEADER_SCAN_ROWS rows: the row with the most text cells,
    preferring one that names a Date or Status column."""
    best = None
    for r, body in rows:
        r = int(r)
        if r > HEADER_SCAN_ROWS:
            break
        cells = {}
        for c, _, a, b in CELL_RE.findall(body or ""):
            t = cell_text(a, b, sst)
            if t is None or not str(t).strip() or re.fullmatch(r"-?\d+(\.\d+)?", str(t).strip()):
                continue
            cells[c] = str(t).strip()
        if len(cells) < 2:
            continue
        score = len(cells) + 10 * len(header_roles(cells))
        if best is None or score > best[0]:
            best = (score, r, cells)
    return (best[1], best[2]) if best else (1, {})


def status_by_values(headers, colvals, canon, skip):
    """The column whose entries are mostly status values: finds a Status column whose header was typed over."""
    best = None
    for c in headers:
        if c in skip:
            continue
        vals = [norm_status(v) for v in colvals.get(c, [])]
        if len(vals) >= 5:
            share = sum(v in canon for v in vals) / len(vals)
            if share >= 0.6 and (best is None or share > best[0]):
                best = (share, c)
    return best[1] if best else None


def typed_over(header, canon):
    """A header that is really a status value typed over the header cell ("DONE - OTHER STORE")."""
    key = norm_status(header)
    return key in canon or any(key.startswith(k + " ") or key.startswith(k + "-") for k in canon)


def item_columns(headers):
    """(SOH item column, manual-input item column) by header, e.g. "Item Description (SOH)" and
    "Item Description Manual Input (Not in SAP, Bundles, or has multiple QTYs)". Either may be None."""
    by = {c: hnorm(h) for c, h in headers.items()}
    cols = sorted(by, key=col_to_num)
    manual = next((c for c in cols if "manual" in by[c] and "item" in by[c]), None)
    soh = next((c for c in cols if "soh" in by[c] and "manual" not in by[c]), None) \
        or next((c for c in cols if by[c].startswith("item description") and c != manual), None)
    return soh, manual


def move_item(body, row, ic, mc, choices, sst, log):
    """Row XML with an SOH item that is not in the dropdown list moved to the manual-input column.
    A value that only differs in capitals/spacing is re-spelled to the list instead. log(kind, cell, text)."""
    cells = {m.group(1): m for m in CELL_RE.finditer(body)}
    cm = cells.get(ic)
    if not cm or not cm.group(4) or "<f" in cm.group(4):
        return body
    txt = cell_text(cm.group(3), cm.group(4), sst)
    if txt is None or not str(txt).strip():
        return body
    txt = str(txt)
    key = norm_status(txt)
    style = re.search(r' s="\d+"', cm.group(3))
    style = style.group(0) if style else ""
    if key in choices:
        if choices[key] == txt:
            return body
        log("respelled", f"{ic}{row}", txt)
        return body.replace(cm.group(0), f'<c r="{ic}{row}"{style} t="s"><v>{sst.get_or_add(choices[key])}</v></c>', 1)
    if not mc:
        log("no_manual", f"{ic}{row}", txt)
        return body
    mm = cells.get(mc)
    old = cell_text(mm.group(3), mm.group(4), sst) if mm and mm.group(4) and "<f" not in mm.group(4) else None
    if mm and mm.group(4) and "<f" in mm.group(4):
        log("manual_formula", f"{mc}{row}", txt)          # never overwrite a formula
        return body
    old = str(old).strip() if old not in (None, "") else ""
    if not old or norm_status(old) == key:
        new_text = old or txt.strip()
        log("moved", f"{ic}{row}", txt)
    else:
        new_text = f"{old} / {txt.strip()}"
        log("merged", f"{mc}{row}", f'"{old}" + "{txt.strip()}"')
    body = body.replace(cm.group(0), f'<c r="{ic}{row}"{style}/>', 1)
    if mm:
        mstyle = re.search(r' s="\d+"', mm.group(3))
        return body.replace(mm.group(0), f'<c r="{mc}{row}"{mstyle.group(0) if mstyle else ""} t="s">'
                                         f'<v>{sst.get_or_add(new_text)}</v></c>', 1)
    new_cell = f'<c r="{mc}{row}" t="s"><v>{sst.get_or_add(new_text)}</v></c>'
    after = next((m for m in CELL_RE.finditer(body) if col_to_num(m.group(1)) > col_to_num(mc)), None)
    return body[:after.start()] + new_cell + body[after.start():] if after else body + new_cell


def collect_dropdowns(xml):
    """Every dropdown on the sheet: classic <dataValidations> and the x14 ones that point at another sheet."""
    out = []
    for blk in re.finditer(r"<dataValidations\b[^>]*>(.*?)</dataValidations>", xml, re.S):
        for m in re.finditer(r"<dataValidation\b[^>]*?(?:/>|>.*?</dataValidation>)", blk.group(1), re.S):
            dv = m.group(0)
            kind = re.search(r'\btype="(\w+)"', dv)
            f = re.search(r"<formula1>(.*?)</formula1>", dv, re.S)
            sq = re.search(r'\bsqref="([^"]*)"', dv)
            out.append({"kind": "classic", "xml": dv, "sqref": sq.group(1) if sq else "",
                        "formula": unesc(f.group(1)) if f and kind and kind.group(1) == "list" else None})
    ext = re.search(r'<ext [^>]*uri="%s"[^>]*>.*?</ext>' % re.escape(X14_DV_URI), xml, re.S)
    if ext:
        for dv in re.findall(r"<x14:dataValidation .*?</x14:dataValidation>", ext.group(0), re.S):
            f = re.search(r"<xm:f>(.*?)</xm:f>", dv, re.S)
            sq = re.search(r"<xm:sqref>(.*?)</xm:sqref>", dv)
            kind = re.search(r'\btype="(\w+)"', dv)
            out.append({"kind": "x14", "xml": dv, "sqref": sq.group(1) if sq else "",
                        "formula": unesc(f.group(1)) if f and (not kind or kind.group(1) == "list") else None})
    return out


def plan_dropdowns(dvs, headers, colvals, ref, sc, protect=()):
    """Which list goes on which column: {col: (dv, widened formula, choices)} plus how many ranges are dropped.
    A column keeps the list that covers most of it. Dropped: dropdowns with no list, on columns with no
    header, on free-text columns (Notes, Manual Input...), and lists that almost none of the column's
    entries come from (a copy-paste leftover)."""
    groups, dropped = {}, 0
    for dv in dvs:
        if not dv["formula"]:
            dropped += 1
            continue
        for col, r1, r2 in sqref_cells(dv["sqref"]):
            if col not in headers:
                dropped += 1
                continue
            base = re.sub(r"\d+$", "", dv["formula"])                    # same list, different end row
            end = re.search(r"(\d+)$", dv["formula"])
            cov, mx, _ = groups.setdefault(col, {}).get(base, (0, 0, dv))
            groups[col][base] = (cov + min(r2 - r1 + 1, MAX_ROW), max(mx, int(end.group(1)) if end else 0), dv)
    keep = {}
    for col, lists in groups.items():
        base, (_, end, dv) = max(lists.items(), key=lambda kv: kv[1][0])
        dropped += len(lists) - 1
        formula = f"{base}{end}" if end and parse_range(f"{base}{end}") else dv["formula"]
        formula = widen_reference(formula, ref)
        choices = list_choices(formula, ref)
        if col != sc and col not in protect:          # Status and SOH item lists are never leftovers
            if any(h in hnorm(headers[col]) for h in FREE_TEXT_HINTS):
                dropped += 1
                continue
            vals = colvals.get(col, [])
            if choices and len(vals) >= 10:
                canon = {norm_status(x) for x in choices}
                if sum(norm_status(v) in canon for v in vals) / len(vals) < 0.1:
                    dropped += 1
                    continue
        keep[col] = (dv, formula, choices)
    return keep, dropped


def rebuild_dropdowns(xml, keep, first_row):
    """One full-column rule per kept column, each in the same form (classic or x14) it had before."""
    classic, x14 = [], []
    for col in sorted(keep, key=col_to_num):
        dv, formula, _ = keep[col]
        sq = f"{col}{first_row}:{col}{MAX_ROW}"
        if dv["kind"] == "classic":
            new = re.sub(r'\bsqref="[^"]*"', f'sqref="{sq}"', dv["xml"])
            new = re.sub(r"<formula1>.*?</formula1>", lambda _m: f"<formula1>{esc(formula)}</formula1>", new, flags=re.S)
            classic.append(new)
        else:
            new = re.sub(r"<xm:f>.*?</xm:f>", lambda _m: f"<xm:f>{esc(formula)}</xm:f>", dv["xml"], flags=re.S)
            new = re.sub(r"<xm:sqref>.*?</xm:sqref>", f"<xm:sqref>{sq}</xm:sqref>", new)
            x14.append(new)

    blk = re.search(r"<dataValidations\b[^>]*>.*?</dataValidations>", xml, re.S)     # at most one per sheet
    if blk:
        open_tag = re.sub(r'count="\d+"', f'count="{len(classic)}"', re.match(r"<dataValidations\b[^>]*>", blk.group(0)).group(0))
        new_block = open_tag + "".join(classic) + "</dataValidations>" if classic else ""
        xml = xml[:blk.start()] + new_block + xml[blk.end():]

    ext = re.search(r'(<ext [^>]*uri="%s"[^>]*>)(<x14:dataValidations[^>]*>)(.*?)(</x14:dataValidations>)(</ext>)'
                    % re.escape(X14_DV_URI), xml, re.S)
    if ext:
        if x14:
            open_tag = re.sub(r'count="\d+"', f'count="{len(x14)}"', ext.group(2))
            xml = xml.replace(ext.group(0), ext.group(1) + open_tag + "".join(x14) + ext.group(4) + ext.group(5))
        else:
            xml = xml.replace(ext.group(0), "")
            xml = re.sub(r"<extLst>\s*</extLst>", "", xml)
    return xml


def _formula_refs(rules):
    """(absolute_column, column) of every cell reference in the rules' formulas, string literals ignored."""
    out = []
    for f in re.findall(r"<formula>(.*?)</formula>", rules, re.S):
        f = re.sub(r"&quot;.*?&quot;|\"[^\"]*\"", "", f)
        out += [(bool(a), c) for a, c in re.findall(r"(?<![A-Za-z_.])(\$?)([A-Z]{1,3})\$?\d+(?![\d(])", f)]
    return out


def is_status_block(sqref, rules, sc):
    """A colour rule set for the Status column itself (possibly fragmented, or pasted onto a neighbour),
    as opposed to a store's own rules on other columns or a whole-row highlight driven by $Status."""
    cols = {c for c, _, _ in sqref_cells(sqref)}
    if sc not in cols:
        return False
    for absolute, c in _formula_refs(rules):
        if absolute and (c != sc or cols != {sc}):
            return False
    return True


def rebuild_status_colours(xml, sc, first_row):
    blocks = [(m, re.search(r'sqref="([^"]*)"', m.group(1))) for m in
              re.finditer(r"<conditionalFormatting\b([^>]*)>(.*?)</conditionalFormatting>", xml, re.S)]
    status = [(m, sq.group(1)) for m, sq in blocks if sq and is_status_block(sq.group(1), m.group(2), sc)]
    if not status:
        return xml, 0
    rules = max(status, key=lambda x: x[0].group(2).count("<cfRule"))[0].group(2)
    rules = re.sub(r"(<formula>.*?)(?<![A-Za-z$])([A-Z]{1,3})(\d+)(\)+</formula>)",
                   lambda m: f"{m.group(1)}{sc}{first_row}{m.group(4)}", rules)
    block = f'<conditionalFormatting sqref="{sc}{first_row}:{sc}{MAX_ROW}">{rules}</conditionalFormatting>'
    first = status[0][0].start()
    gone = {m.group(0) for m, _ in status}
    out, pos = [], 0
    for m, _ in blocks:
        if m.group(0) in gone:
            out.append(xml[pos:m.start()])
            if m.start() == first:
                out.append(block)
            pos = m.end()
    out.append(xml[pos:])
    return "".join(out), len(status)


def clean_store_sheet(name, xml, sst, ref, report, today):
    """Cleans one store sheet. Returns None (sheet untouched) when it has neither a Date nor a Status column."""
    rows = ROW_RE.findall(xml)
    hdr_row, headers = find_header(rows, sst)
    first_row = hdr_row + 1
    roles = header_roles(headers)
    dc, sc = roles.get("date"), roles.get("status")
    issues = report["issues"]
    global_canon = {norm_status(s): s for s in (ref.status if ref else [])}

    # --- pass 1: which rows hold data, each column's entries, sheet date range, date style
    value_rows, dates, date_style, colvals = [], [], None, {}
    for r, body in rows:
        if int(r) <= hdr_row or not body:
            continue
        has = False
        for col, _, attrs, cbody in CELL_RE.findall(body):
            if not has_value(attrs, cbody, sst):
                continue
            has = True
            if col in headers:
                t = cell_text(attrs, cbody, sst)
                if isinstance(t, str) and is_text(attrs):
                    colvals.setdefault(col, []).append(t)
            if col == dc and not is_text(attrs):
                v = re.search(r"<v>(.*?)</v>", cbody)
                try:
                    dates.append(EXCEL_EPOCH + datetime.timedelta(days=int(float(v.group(1)))))
                    date_style = date_style or re.search(r's="(\d+)"', attrs)
                except (AttributeError, ValueError, OverflowError):
                    pass
        if has:
            value_rows.append(int(r))

    # Status column whose header was typed over: by the header text itself, then by what the column holds
    renamed = None
    if not sc and global_canon:
        sc = next((c for c in sorted(headers, key=col_to_num) if typed_over(headers[c], global_canon)), None) \
            or status_by_values(headers, colvals, global_canon, {dc})
        if sc and typed_over(headers[sc], global_canon):
            renamed = (headers[sc], "Status")
    if not dc and not sc:
        return None

    # dropdowns first: a store's own Status list (if it has one) is what its statuses are checked against
    ic, mc = item_columns(headers)
    keep, dv_dropped = plan_dropdowns(collect_dropdowns(xml), headers, colvals, ref, sc, protect={ic})
    canon = global_canon
    if sc in keep and keep[sc][2]:
        canon = {norm_status(s): s for s in keep[sc][2]}

    # SOH items: the list the column's dropdown reads, else the Reference column headed like the SOH list
    item_list = keep[ic][2] if ic in keep and keep[ic][2] else None
    if ic and not item_list and ref:
        rc = next((col for col in sorted(ref.cells, key=col_to_num)
                   if "soh" in hnorm(ref.cells[col].get(1, "")) or "item desc" in hnorm(ref.cells[col].get(1, ""))), None)
        item_list = [v for r_, v in sorted(ref.cells.get(rc, {}).items()) if r_ > 1] if rc else None
    item_choices = {norm_status(s): s for s in item_list} if item_list else None
    item_log = {}

    def log_item(kind, cell, text):
        item_log.setdefault(kind, []).append((cell, text))

    dates_sorted = sorted(dates)
    lo = dates_sorted[0] if dates_sorted else None
    hi = dates_sorted[-1] if dates_sorted else None

    # strays: values far below the rest of the data
    strays = set()
    for prev, cur in zip(value_rows, value_rows[1:]):
        if cur - prev > STRAY_GAP:
            strays.update(v for v in value_rows if v >= cur)
            break
    last_data = max([v for v in value_rows if v not in strays] or [hdr_row])

    # a stray that is a real entry (typed below a long block of empty formatted rows) moves up under the data;
    # a stray that is only a date is removed
    row_bodies = {int(r): b or "" for r, b in rows}
    moved = {}
    for r in sorted(strays):
        vals = [c for c, _, a, b in CELL_RE.findall(row_bodies.get(r, "")) if has_value(a, b, sst)]
        if vals and vals != [dc]:
            moved[r] = last_data + 1 + len(moved)
    if moved:
        report["actions"].append(f"{name}: moved {len(moved)} entr{'y' if len(moved) == 1 else 'ies'} typed far below "
                                 f"the data (row {min(moved)}+) up to row {min(moved.values())}")
        last_data = max(moved.values())
    keep_until = last_data + BUFFER_ROWS

    # --- pass 2: rewrite rows
    stats = {"status_fixed": 0, "dates_fixed": 0, "rows_trimmed": 0, "formulas_trimmed": 0}
    out_rows = []

    def fix_cell(m):
        col, row, attrs, body = m.group(1), int(m.group(2)), m.group(3), m.group(4)
        whole = m.group(0)
        bare = re.sub(r' t="[^"]*"', "", attrs)
        if row <= hdr_row:
            if row == hdr_row and renamed and col == sc:
                return f'<c r="{col}{row}"{bare} t="s"><v>{sst.get_or_add("Status")}</v></c>'
            return whole
        txt = cell_text(attrs, body, sst)
        if col == sc and txt not in (None, "") and canon:
            key = norm_status(txt)
            if key in canon and canon[key] != txt and "<f" not in (body or ""):
                stats["status_fixed"] += 1
                return f'<c r="{col}{row}"{bare} t="s"><v>{sst.get_or_add(canon[key])}</v></c>'
            if key not in canon:
                issues.append((name, f"{col}{row}", f'Status is not a dropdown value: "{txt}"'))
        if dc and col == dc and isinstance(txt, str) and is_text(attrs) and txt.strip() and "<f" not in (body or ""):
            d = parse_text_date(txt, lo, hi)
            if d:
                stats["dates_fixed"] += 1
                serial = (d - EXCEL_EPOCH).days
                style = f' s="{date_style.group(1)}"' if date_style else re.search(r'( s="\d+")?', attrs).group(0)
                return f'<c r="{col}{row}"{style}><v>{serial}</v></c>'
            issues.append((name, f"{col}{row}", f'Date typed as text, could not read it: "{txt}"'))
        if dc and col == dc and txt not in (None, "") and not is_text(attrs):
            try:
                d = EXCEL_EPOCH + datetime.timedelta(days=int(float(txt)))
                if d > today:
                    issues.append((name, f"{col}{row}", f"Date is in the future: {d:%Y-%m-%d}"))
            except (ValueError, OverflowError):
                pass
        return whole

    blank_status = 0
    for rm in ROW_RE.finditer(xml):
        r = int(rm.group(1))
        body = rm.group(2) or ""
        if r in moved.values() and r not in moved:
            continue                                   # empty formatted row whose slot a moved entry takes
        if r in strays and r not in moved:
            issues.append((name, f"{dc or 'A'}{r}", "Stray value far below the data, removed"))
            stats["rows_trimmed"] += 1
            continue
        if r > keep_until and r not in moved:
            stats["rows_trimmed"] += 1
            stats["formulas_trimmed"] += body.count("<f")
            continue
        new = rm.group(0)
        if body:
            work = body
            if item_choices and r > hdr_row:
                work = move_item(body, r, ic, mc, item_choices, sst, log_item)
            new_body = CELL_RE.sub(fix_cell, work)
            if new_body != body:
                new = new.replace(body, new_body, 1)
                if mc and work != body:                                   # the manual cell may be new in this row
                    sp = re.search(r'spans="(\d+):(\d+)"', new[:new.index(">")])
                    if sp and col_to_num(mc) > int(sp.group(2)):
                        new = new.replace(sp.group(0), f'spans="{sp.group(1)}:{col_to_num(mc)}"', 1)
            if r > hdr_row and r in value_rows and sc:
                st = [cell_text(a, b, sst) for c, _, a, b in CELL_RE.findall(body) if c == sc]
                if not st or st[0] in (None, ""):
                    blank_status += 1
        if r in moved:
            nr = moved[r]
            new = re.sub(r'(<row r=")%d"' % r, r'\g<1>%d"' % nr, new, 1)
            new = re.sub(r'(<c r="[A-Z]{1,3})%d"' % r, r'\g<1>%d"' % nr, new)
        out_rows.append((moved.get(r, r), new))
    if ic and not item_choices:
        report["actions"].append(f"{name}: could not read the SOH item list, item column left as it is")
    mhead = headers.get(mc, "the manual-input column")
    if item_log.get("moved"):
        report["actions"].append(f"{name}: moved {len(item_log['moved'])} item(s) not in the SOH list from "
                                 f"{headers[ic]} to {mhead}")
    if item_log.get("respelled"):
        report["actions"].append(f"{name}: fixed {len(item_log['respelled'])} item(s) to the SOH list spelling")
    for cell, text in item_log.get("merged", []):
        issues.append((name, cell, f"Manual input already had text, item added after it: {text}"))
    for cell, text in item_log.get("manual_formula", []):
        issues.append((name, cell, f'Item "{text}" not in the SOH list, not moved (manual column has a formula)'))
    if item_log.get("no_manual"):
        issues.append((name, ic, f"{len(item_log['no_manual'])} item(s) not in the SOH list, and the sheet has no "
                                 "manual-input item column to move them to"))
    if blank_status:
        issues.append((name, "-", f"{blank_status} entr{'y has' if blank_status == 1 else 'ies have'} no Status"))

    out_rows = [x for _, x in sorted(out_rows, key=lambda t: t[0])]
    sd_open = re.search(r"<sheetData[^>]*?/?>", xml)
    if "</sheetData>" in xml:
        new_xml = xml[:sd_open.start()] + sd_open.group(0) + "".join(out_rows) + xml[xml.index("</sheetData>"):]
    else:
        new_xml = xml
    last_kept = max([int(r) for r, _ in ROW_RE.findall("".join(out_rows))] or [1])

    # dimension
    max_col = max([col_to_num(c) for c in headers] or [1])
    new_xml = re.sub(r'<dimension ref="[^"]*"/>', f'<dimension ref="A1:{num_to_col(max_col)}{last_kept}"/>', new_xml, 1)

    # hyperlinks on removed rows
    def keep_link(m):
        c, r = split_ref(m.group(1).split(":")[0])
        if r in moved:
            return m.group(0).replace(f'ref="{m.group(1)}"', f'ref="{c}{moved[r]}"')
        return m.group(0) if r <= last_kept else ""
    new_xml = re.sub(r'<hyperlink ref="([^"]+)"[^>]*/>', keep_link, new_xml)
    new_xml = re.sub(r"<hyperlinks>\s*</hyperlinks>", "", new_xml)

    # --- conditional formatting: one Status rule set over the whole Status column; the store's other rules stay
    cf_merged = 0
    if sc:
        new_xml, cf_merged = rebuild_status_colours(new_xml, sc, first_row)

    # --- dropdowns
    new_xml = rebuild_dropdowns(new_xml, keep, first_row)
    if dv_dropped:
        report["actions"].append(f"{name}: removed {dv_dropped} stray dropdown range(s) on notes/other columns")

    report["actions"].extend(
        a for a in (
            f"{name}: header on row {hdr_row}" if hdr_row != 1 else "",
            f"{name}: no Date column found, date checks skipped" if not dc else "",
            f"{name}: no Status column found, status checks skipped" if not sc else "",
            f"{name}: merged {cf_merged} Status colour block(s) into one" if cf_merged > 1 else "",
            f"{name}: one full-column dropdown each on " + ", ".join(headers[c] for c in sorted(keep, key=col_to_num))
            if keep else "",
            f"{name}: fixed {stats['status_fixed']} status value(s) to the dropdown spelling" if stats["status_fixed"] else "",
            f"{name}: converted {stats['dates_fixed']} text date(s) to real dates" if stats["dates_fixed"] else "",
            f"{name}: renamed header {sc}{hdr_row} \"{renamed[0]}\" to \"Status\"" if renamed else "",
            f"{name}: {stats['formulas_trimmed']:,} filled-down formula cell(s) below the {BUFFER_ROWS}-row buffer removed"
            if stats["formulas_trimmed"] else "",
        ) if a)
    report["rows_trimmed"] += stats["rows_trimmed"]
    report["entries"] += len([v for v in value_rows if v not in strays])
    return new_xml, last_data, renamed


def fix_tables(parts, sheet_path, last_data, renamed, report, name):
    rels_path = sheet_path.replace("worksheets/", "worksheets/_rels/") + ".rels"
    if rels_path not in parts:
        return
    rels = parts[rels_path].decode("utf-8")
    for target in re.findall(r'Target="([^"]*tables/table\d+\.xml)"', rels):
        tpath = target.lstrip("/") if target.startswith("/") else \
            os.path.normpath(os.path.join(os.path.dirname(sheet_path), target)).replace("\\", "/")
        if tpath not in parts:
            continue
        t = parts[tpath].decode("utf-8")
        m = re.search(r'<table [^>]*ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"', t)
        if m and int(m.group(4)) > last_data + BUFFER_ROWS and "totalsRowCount" not in t[:m.end()]:
            end = max(last_data, int(m.group(2)) + 1)
            old, new = f"{m.group(1)}{m.group(2)}:{m.group(3)}{m.group(4)}", f"{m.group(1)}{m.group(2)}:{m.group(3)}{end}"
            t = t.replace(f'ref="{old}"', f'ref="{new}"')
            t = re.sub(r'(<autoFilter [^>]*ref=")[^"]*"', lambda a: f'{a.group(1)}{new}"', t, 1)
            report["actions"].append(f"{name}: table range {old} -> {new}")
        if renamed:
            t = t.replace(f'name="{esc(renamed[0])}"', 'name="Status"', 1)
        parts[tpath] = t.encode("utf-8")


# ----------------------------------------------------------------------------------------- step 4: shared strings GC
def compact_shared_strings(parts, sst):
    sheet_paths = [p for p in parts if re.fullmatch(r"xl/worksheets/[^/]+\.xml", p)]
    used = set()
    pat = re.compile(r'(<c [^>]*t="s"[^>]*>(?:<f[^>]*/>|<f[^>]*>.*?</f>)?<v>)(\d+)(</v>)', re.S)
    texts = {}
    for p in sheet_paths:
        texts[p] = parts[p].decode("utf-8") if isinstance(parts[p], bytes) else parts[p]
        used.update(int(m.group(2)) for m in pat.finditer(texts[p]))
    order = sorted(used)
    remap = {old: new for new, old in enumerate(order)}
    total = 0
    for p, t in texts.items():
        t, k = pat.subn(lambda m: f"{m.group(1)}{remap[int(m.group(2))]}{m.group(3)}", t)
        total += k
        parts[p] = t.encode("utf-8")
    items = [sst.items[i] for i in order]
    open_tag = re.sub(r'count="\d+"', f'count="{total}"', sst.open_tag)
    open_tag = re.sub(r'uniqueCount="\d+"', f'uniqueCount="{len(items)}"', open_tag)
    parts["xl/sharedStrings.xml"] = (sst.head + open_tag + "".join(items) + "</sst>").encode("utf-8")
    return len(sst.items) - len(items)


# ----------------------------------------------------------------------------------------- entry point
SST_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"
SST_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings"


def load_shared_strings(parts, order):
    """The workbook's text table, created empty when the file has none (a store sheet of numbers only)."""
    if "xl/sharedStrings.xml" not in parts:
        parts["xl/sharedStrings.xml"] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="0" uniqueCount="0"></sst>'
        ).encode("utf-8")
        order.append("xl/sharedStrings.xml")
        ct = parts["[Content_Types].xml"].decode("utf-8")
        parts["[Content_Types].xml"] = ct.replace(
            "</Types>", f'<Override PartName="/xl/sharedStrings.xml" ContentType="{SST_TYPE}"/></Types>').encode("utf-8")
        rels = parts["xl/_rels/workbook.xml.rels"].decode("utf-8")
        parts["xl/_rels/workbook.xml.rels"] = rels.replace(
            "</Relationships>", f'<Relationship Id="rIdSst1" Type="{SST_REL}" Target="sharedStrings.xml"/></Relationships>'
        ).encode("utf-8")
    xml = parts["xl/sharedStrings.xml"].decode("utf-8")
    xml = re.sub(r"(<sst[^>]*?)\s*/>", r"\1></sst>", xml, 1)
    return SharedStrings(xml)


OUTPUT_DIR = Path.home() / "Desktop" / "Cleaned Data"     # same folder as the other cleaners


def default_output(src):
    """Desktop/Cleaned Data/<name> - Cleaned.xlsx, numbered (2), (3)... so an earlier result is never overwritten."""
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    out = OUTPUT_DIR / f"{src.stem} - Cleaned{src.suffix}"
    n = 2
    while out.exists():
        out = OUTPUT_DIR / f"{src.stem} - Cleaned ({n}){src.suffix}"
        n += 1
    return out


def process_pending_monitoring(file_path, progress=None, output_path=None, today=None):
    say = progress or (lambda _t: None)
    today = today or datetime.date.today()
    src = Path(file_path)
    if src.suffix.lower() not in (".xlsx", ".xlsm"):
        raise ValueError("The Pending Monitoring Cleaner works on .xlsx workbooks. Save the file as .xlsx first.")
    out = Path(output_path) if output_path else default_output(src)
    report = {"actions": [], "issues": [], "rows_trimmed": 0, "entries": 0}

    say("Reading workbook")
    order, parts = read_package(src)
    sheets = sheet_map(parts)
    by_lower = {s[0].strip().lower(): s for s in sheets}
    sst = load_shared_strings(parts, order)

    drop_calc_chain(parts)
    all_sheets = sheets
    sheets = [s for s in sheets if "worksheets/" in s[2] and s[2] in parts]          # chart sheets skipped

    ref_sheet = next((by_lower[n] for n in REFERENCE_NAMES if n in by_lower), None)
    ref = Reference(ref_sheet[0], parts[ref_sheet[2]].decode("utf-8"), sst) if ref_sheet else None
    if not ref:
        report["actions"].append("No Reference sheet: dropdown lists kept as they are, statuses not re-spelled")
    elif not ref.status:
        report["actions"].append(f"{ref.name} has no Status list: statuses checked against each store's own dropdown")

    cleaned, skipped, store_names = 0, [], []
    for name, _, path in sheets:
        if name.strip().lower() in NON_STORE or (ref and name == ref.name):
            continue
        say(f"Cleaning {name}")
        result = clean_store_sheet(name, parts[path].decode("utf-8"), sst, ref, report, today)
        if result is None:
            skipped.append(name)
            continue
        new_xml, last_data, renamed = result
        parts[path] = new_xml.encode("utf-8")
        fix_tables(parts, path, last_data, renamed, report, name)
        store_names.append(name)
        cleaned += 1
    if not cleaned:
        raise ValueError("No store sheets found. A store sheet needs a Date or a Status column in its first "
                         f"{HEADER_SCAN_ROWS} rows.")
    if skipped:
        report["actions"].append(f"Left untouched (no Date or Status column): {', '.join(skipped)}")

    # only the store sheets go out. Kept besides them: the Reference sheet and any other sheet a store's formulas
    # or dropdowns read from (directly or through a named range), so nothing in the stores breaks. Summary and
    # PROC always go; sheets that could not be read as stores are left in (they may be stores in an odd layout).
    say("Removing Summary and other non-store sheets")
    paths = {n: p for n, _, p in all_sheets}
    store_formulas = "\n".join(formula_text(parts[paths[n]].decode("utf-8")) for n in store_names)
    wb_xml = parts["xl/workbook.xml"].decode("utf-8")
    for nm, text in re.findall(r'<definedName\b[^>]*\bname="([^"]+)"[^>]*>(.*?)</definedName>', wb_xml, re.S):
        if re.search(r"(?<![\w.])" + re.escape(unesc(nm)) + r"(?![\w(])", store_formulas, re.I):
            store_formulas += "\n" + unesc(text)
    always_out = {"summary", "proc"}
    remove = []
    for name, _, path in all_sheets:
        low = name.strip().lower()
        if name in store_names or name in skipped or (ref and name == ref.name and low not in always_out):
            continue
        used = references_sheet(store_formulas, name)
        if low in always_out or not used:
            if used:
                report["issues"].append((name, "-", "Store sheet formulas read from this sheet, which was removed: "
                                                     "they will show #REF!"))
            remove.append(name)
    remove_sheets(parts, remove, report, open_on=store_names[0])

    say("Compacting")
    dropped = compact_shared_strings(parts, sst)
    if dropped:
        report["actions"].append(f"Dropped {dropped:,} unused text entries")
    if report["rows_trimmed"]:
        report["actions"].append(f"Trimmed {report['rows_trimmed']:,} empty formatted row(s) below the data")

    say("Saving")
    write_package(out, order, parts)
    size_in, size_out = src.stat().st_size, out.stat().st_size
    report["actions"].insert(0, f"{cleaned} store sheet(s) cleaned")
    report["actions"].append(f"File size {size_in / 1e6:.2f} MB -> {size_out / 1e6:.2f} MB")

    stats = {
        "rows_in": report["entries"], "rows_out": report["entries"],
        "notes": report["actions"],
        "issues": [f"{s} {c}: {m}" for s, c, m in report["issues"]],
    }
    return report["entries"], str(out), stats         # same order as the other cleaners: (rows, path, stats)


if __name__ == "__main__":
    import sys
    n, o, st = process_pending_monitoring(sys.argv[1], progress=print)
    print("\nOUTPUT:", o, "| entries:", n)
    print("\n".join(st["notes"]))
    print(f"\nTO REVIEW ({len(st['issues'])}):")
    print("\n".join(st["issues"]))