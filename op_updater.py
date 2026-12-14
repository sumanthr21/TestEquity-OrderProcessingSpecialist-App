"""
Core engine for the Test Equity OS - Order Processing Specialist (E-Commerce Specialist) report automation.

How the master report works
---------------------------
Every summary (month sheets such as Dec'2026, Daily, Weekly, charts) is a COUNTIFS formula over ONE raw-data sheet
called "Data" (about 430,000 rows, counted by Agent, Date and Task). So "updating the report" means:
  1. append each person's EOD rows to the bottom of the "Data" sheet, and
  2. move the report date (cell B4) on the current month sheet to that day.
Excel recalculates everything else when the file is opened.

The EOD files carry no date and no task: the date is chosen in the app and the Task is worked out from the contact,
the PO terms and (for PDF orders) the "Type of PO", exactly as the report already does.

Why the workbook XML is edited directly, and as a stream
--------------------------------------------------------
The master holds 300+ charts that a normal library (openpyxl / pandas) silently drops on save, and the Data sheet is
~250 MB of XML. So the sheet is copied through in chunks and the new rows are inserted right after its last row.
"""
from __future__ import annotations

import datetime as dt
import io
import re
import zipfile
from collections import Counter
from dataclasses import dataclass, field
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape

import openpyxl

import config

EPOCH = dt.datetime(1899, 12, 30)
MONTHS = {m: i + 1 for i, m in enumerate(
    ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"])}
NS_MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
NS_REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
NS_PKG = "{http://schemas.openxmlformats.org/package/2006/relationships}"
CHUNK = 8 * 1024 * 1024
WINDOW = 800 * 1024             # bytes of rows before the end of the data that are inspected for row formatting


# --------------------------------------------------------------------------- helpers
def to_serial(v):
    if v is None or v == "":
        return None
    if isinstance(v, dt.datetime):
        return (v - EPOCH).days
    if isinstance(v, dt.date):
        return (dt.datetime(v.year, v.month, v.day) - EPOCH).days
    if isinstance(v, (int, float)):
        return int(v)
    return None


def serial_to_date(n) -> dt.date:
    return (EPOCH + dt.timedelta(days=int(n))).date()


def week_label(d: dt.date) -> str:
    """'Week N' as the master labels it: Monday-Sunday weeks; Week 1 is the week containing the first weekday
    (Mon-Fri) of the month (the rule that reproduces every date/week pair in the sibling Hisco masters;
    Dec 9 2026 -> Week 2 matches this master as well)."""
    fw = d.replace(day=1)
    while fw.weekday() >= 5:
        fw += dt.timedelta(days=1)
    week1_monday = fw - dt.timedelta(days=fw.weekday())
    return f"Week {(d - week1_monday).days // 7 + 1}"


def col_letter(i: int) -> str:
    s, i = "", i + 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def _norm(s) -> str:
    return re.sub(r"\s+", " ", str(s).replace("\u00a0", " ").strip().lower())


def _text(v):
    """Value exactly as typed; blank -> None; whole floats -> int."""
    if v is None:
        return None
    if isinstance(v, float) and v.is_integer():
        return int(v)
    if isinstance(v, str) and v.strip() == "":
        return None
    return v


def canonical_agent(raw):
    """(name, known?) using config.AGENT_ALIASES / config.AGENTS; None when blank."""
    if raw is None or str(raw).strip() == "":
        return None, False
    key = _norm(raw)
    for a in config.AGENTS:
        if _norm(a) == key:
            return a, True
    if key in config.AGENT_ALIASES:
        return config.AGENT_ALIASES[key], True
    return str(raw).strip(), False


def agent_from_filename(filename: str) -> str | None:
    tokens = re.findall(r"[a-z]+", filename.lower().rsplit(".", 1)[0])
    for n in (2, 1):
        for i in range(len(tokens) - n + 1):
            key = " ".join(tokens[i:i + n])
            if key in config.AGENT_ALIASES:
                return config.AGENT_ALIASES[key]
    return None


# --------------------------------------------------------------------------- rules the report already follows
def map_terms(raw):
    """PO terms as typed in the EOD -> 'PO Terms' as the report shows them (Net 30 -> 'Net 30 Order', ...)."""
    if raw is None:
        return None
    s = str(raw).strip()
    low = s.lower()
    low = re.sub(r"^(te|hisco)\s*-\s*", "", low)
    if low.startswith("guest") or low in ("cc order", "credit card", "cc", "cc payment"):
        return "CC Order"
    m = re.match(r"net\s*(\d+)", low)
    if m:
        return f"Net {m.group(1)} Order"
    return s


def task_for_standard(contact, terms) -> str:
    """Task of a 'Maintain order' row: the PO terms prefix first, then the contact, else TestEquity."""
    t = _norm(terms or "")
    c = _norm(contact or "")
    if t.startswith("guest"):
        return config.TASK_GUEST
    if t.startswith("hisco"):
        return config.TASK_HISCO
    if t.startswith("te-") or t.startswith("te -"):
        return config.TASK_TEQUIPMENT
    if c == "hisco":
        return config.TASK_HISCO
    if c == "te order":
        return config.TASK_TEQUIPMENT
    return config.TASK_TESTEQUITY


def _order(v):
    """Order numbers are numbers in the report (4248749) unless they carry a suffix ('4247492-00')."""
    v = _text(v)
    if isinstance(v, str) and v.strip().isdigit():
        return int(v.strip())
    return v


# --------------------------------------------------------------------------- EOD parsing
@dataclass
class EodResult:
    filename: str
    layout: str | None = None                    # "standard" or "pdf"
    agent: str | None = None
    rows: list[dict] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)


def parse_eod(data: bytes, filename: str, agent: str | None = None) -> EodResult:
    """Read one person's EOD. Two layouts are recognised:

    * standard - CONTACTS | CONFIRMATION/PO # | ORDER# | PO TERMS [| NOTE] | name   (a header row is optional)
    * pdf      - Contacts | TEQUIPMENT/HISCO/TestEquity | PO# | Email Subject | Order# | Type of PO | PO terms | Note
    """
    res = EodResult(filename=filename, agent=agent)
    try:
        wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
        raw = [list(r) + [None] * (12 - len(r)) for r in wb.worksheets[0].iter_rows(max_col=12, values_only=True)]
    except Exception as e:  # noqa: BLE001
        res.errors.append(f"Could not open file: {e}")
        return res
    raw = [r for r in raw if any(c is not None and str(c).strip() != "" for c in r)]
    if not raw:
        res.errors.append("The file is empty.")
        return res

    head = [_norm(c) if c is not None else "" for c in raw[0]]
    has_header = head[0] in ("contacts", "contact") or "order#" in head or "order #" in head
    body = raw[1:] if has_header else raw
    if "type of po" in head:
        res.layout = "pdf"
    elif has_header and not any("confirmation" in h or h.startswith("po") for h in head):
        res.errors.append("Header row not recognised (expected CONTACTS, CONFIRMATION/PO #, ORDER#, PO TERMS ...).")
        return res
    else:
        res.layout = "standard"

    fname_agent = agent or agent_from_filename(filename)
    res.agent = fname_agent
    note_col = head.index("note") if "note" in head else None
    names_seen = Counter()
    notes_dropped = 0
    for r in body:
        if res.layout == "pdf":
            terms_raw = _text(r[6])
            tp = _norm(r[5] or "")
            task = config.PDF_TASKS.get(tp)
            row = {"Task": task or (str(r[5]).strip() if r[5] else None), "Contacts": _text(r[0]), "Task1": _text(r[1]),
                   "Confirmation": _text(r[2]), "Subject": _text(r[3]), "Order": _order(r[4]),
                   "Terms": map_terms(terms_raw), "Note": _text(r[7]), "_terms_raw": terms_raw, "_type": r[5]}
            who = next((canonical_agent(c)[0] for c in r[8:12] if c is not None and canonical_agent(c)[1]), None)
            if order_blank(row):
                continue
        else:
            if r[2] in (None, "") and r[1] in (None, ""):
                continue
            terms_raw = _text(r[3])
            note = None
            if note_col is not None and note_col < 12:
                v = _text(r[note_col])
                if v is not None and not canonical_agent(v)[1]:
                    note = v
                    notes_dropped += 0 if config.CARRY_STANDARD_NOTE else 1
            if not config.CARRY_STANDARD_NOTE:
                note = None
            row = {"Task": task_for_standard(r[0], terms_raw), "Contacts": _text(r[0]), "Task1": None,
                   "Confirmation": _text(r[1]), "Subject": None, "Order": _order(r[2]),
                   "Terms": map_terms(terms_raw), "Note": note, "_terms_raw": terms_raw}
            who = next((canonical_agent(c)[0] for c in r[4:8] if c is not None and canonical_agent(c)[1]), None)
        row["Agent"] = who or fname_agent
        names_seen[row["Agent"]] += 1
        res.rows.append(row)

    if not res.rows:
        res.errors.append("No order rows found.")
        return res
    if len([n for n in names_seen if n]) > 1:
        res.warnings.append("More than one person's name in this file: " + ", ".join(sorted(str(n) for n in names_seen)))
    res.agent = names_seen.most_common(1)[0][0] if names_seen.most_common(1)[0][0] else fname_agent
    if not res.agent:
        res.warnings.append("Could not tell who this EOD is from - choose the person.")
    elif res.agent not in config.AGENTS:
        res.warnings.append(f"'{res.agent}' is not in config.AGENTS, so the dashboard will not count these rows.")
    if notes_dropped:
        res.warnings.append(f"{notes_dropped} row(s) have text in the NOTE column. The report does not keep that column "
                            "for these rows, so it is not copied (config.CARRY_STANDARD_NOTE).")
    odd = Counter(str(r["_type"]) for r in res.rows if res.layout == "pdf" and r["Task"] not in config.PDF_TASKS.values())
    if odd:
        res.warnings.append("Unknown 'Type of PO': " + ", ".join(sorted(odd)) + " (added as typed; the dashboard will not count them).")
    noorder = sum(1 for r in res.rows if r["Order"] is None)
    if noorder:
        res.warnings.append(f"{noorder} row(s) have no Order #.")
    keys = [str(r["Order"]) for r in res.rows if r["Order"] is not None]
    dup = [k for k, n in Counter(keys).items() if n > 1]
    if dup:
        res.warnings.append(f"{len(dup)} Order # appear more than once in this file (e.g. {dup[0]}).")
    unmapped = Counter(str(r["_terms_raw"]) for r in res.rows if r["_terms_raw"] and not re.match(r"(net \d+ order|cc order)$", str(r["Terms"]).lower()))
    if unmapped:
        res.warnings.append("PO terms not recognised (added as typed): " + ", ".join(sorted(unmapped)))
    return res


def order_blank(row) -> bool:
    return row["Order"] is None and row["Confirmation"] is None


# --------------------------------------------------------------------------- workbook plumbing
def _sheet_parts(zf: zipfile.ZipFile) -> dict[str, str]:
    wb = ET.fromstring(zf.read("xl/workbook.xml"))
    rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    target = {r.attrib["Id"]: r.attrib["Target"] for r in rels.iter(f"{NS_PKG}Relationship")}
    out = {}
    for s in wb.iter(f"{NS_MAIN}sheet"):
        t = target[s.attrib[f"{NS_REL}id"]]
        out[s.attrib["name"]] = t.lstrip("/") if t.startswith("/") else "xl/" + t
    return out


def find_month_sheet(names, d: dt.date) -> str | None:
    """Month sheets are named like Dec'2026, July'2026, Aug'2024 - Revised (3-letter prefix + year)."""
    for n in names:
        m = re.match(r"^([A-Za-z]+)'(\d{2}|\d{4})\s*$", n)
        if not m or MONTHS.get(m.group(1)[:3].lower()) != d.month:
            continue
        y = int(m.group(2))
        if (y if y > 99 else 2000 + y) == d.year:
            return n
    return None


def check_master(master: bytes) -> None:
    try:
        parts = _sheet_parts(zipfile.ZipFile(io.BytesIO(master)))
    except Exception as e:  # noqa: BLE001
        raise ValueError(f"This does not look like an .xlsx workbook ({e}).") from e
    if config.DATA_SHEET not in parts:
        raise ValueError("No 'Data' sheet found - this is not the Order Processing Specialist master report.")
    if "Quote" in parts:
        raise ValueError("This looks like the Hisco Quote report. Use the Hisco Quotes app for it.")


def master_report_date(master: bytes) -> dt.date | None:
    """The report date currently set on the newest month sheet (cell B4) - the app suggests the next working day."""
    zf = zipfile.ZipFile(io.BytesIO(master))
    parts = _sheet_parts(zf)
    for name, part in parts.items():
        if re.match(r"^[A-Za-z]+'\d{2,4}$", name):
            m = re.search(rb'<c r="%s"[^>]*><v>(\d+)</v></c>' % config.MONTH_SHEET_DATE_CELL.encode(), zf.read(part))
            return serial_to_date(int(m.group(1))) if m else None
    return None


def next_working_day(d: dt.date) -> dt.date:
    d += dt.timedelta(days=1)
    while d.weekday() >= 5:
        d += dt.timedelta(days=1)
    return d


def _iter_chunks(zf: zipfile.ZipFile, part: str):
    with zf.open(part) as f:
        while True:
            c = f.read(CHUNK)
            if not c:
                return
            yield c


def rows_already_present(master: bytes, d: dt.date) -> dict:
    """Rows of the Data sheet that already carry this date, in total and per agent (streams the sheet)."""
    zf = zipfile.ZipFile(io.BytesIO(master))
    part = _sheet_parts(zf)[config.DATA_SHEET]
    pat = re.compile(rb'<c r="C\d+"(?: s="\d+")?><v>%d</v></c>' % to_serial(d))
    n, carry = 0, b""
    for chunk in _iter_chunks(zf, part):
        buf = carry + chunk
        n += len(pat.findall(buf[:len(buf) - 80]))
        carry = buf[-80:]
    n += len(pat.findall(carry))
    return n


# --------------------------------------------------------------------------- building rows
def _inline(ref, style, text):
    s = f' s="{style}"' if style else ""
    return f'<c r="{ref}"{s} t="inlineStr"><is><t xml:space="preserve">{escape(text)}</t></is></c>'


def _num(ref, style, n):
    s = f' s="{style}"' if style else ""
    return f'<c r="{ref}"{s}><v>{n}</v></c>'


def build_cells(row: dict, month: str, report_date: dt.date) -> list:
    """One (kind, value) per Data column A..Q; kind 's' text, 'd' date, 'n' number, None blank."""
    def val(v):
        if v is None:
            return (None, None)
        if isinstance(v, (dt.datetime, dt.date)):
            return ("d", to_serial(v))
        if isinstance(v, bool):
            return ("s", str(v))
        if isinstance(v, (int, float)):
            return ("n", int(v)) if float(v).is_integer() else ("n", v)
        return ("s", str(v))

    blank = (None, None)
    return [
        ("n", report_date.year), ("s", month), ("d", to_serial(report_date)), ("s", week_label(report_date)),   # A-D
        blank,                                                                                                   # E Location
        val(row.get("Agent")), val(row.get("Task")),                                                             # F, G
        val(row.get("Contacts")), val(row.get("Task1")), val(row.get("Confirmation")),                           # H, I, J
        val(row.get("Order")), val(row.get("Terms")), val(row.get("Note")), val(row.get("Subject")),             # K, L, M, N
    ]


def _learn_styles(tail_rows):
    """Most common style per (column, kind) from the last rows; kind 's' text, 'd' date, 'n' number."""
    seen: dict[tuple, Counter] = {}
    for m in tail_rows:
        for col, st, attrs, body in re.findall(
                rb'<c r="([A-Z]+)\d+"(?: s="(\d+)")?([^>]*?)(/>|>(?:<v>[^<]*</v>|<is>.*?</is>)?)', m.group(3), flags=re.S):
            if body == b"/>":
                continue
            style = st.decode() if st else None
            if b't="s"' in attrs or b"inlineStr" in attrs or b't="str"' in attrs:
                kind = "s"
            else:
                v = re.search(rb"<v>([^<]*)</v>", body)
                try:
                    num = float(v.group(1)) if v else 0
                except ValueError:
                    num = 0
                kind = "d" if col == b"C" and 40000 <= num <= 60000 else "n"
            seen.setdefault((col.decode(), kind), Counter())[style] += 1
    return {k: c.most_common(1)[0][0] for k, c in seen.items()}


def _style_for(styles, col, kind):
    for k in [kind, "s", "n", "d"]:
        if (col, k) in styles:
            return styles[(col, k)]
    return None


@dataclass
class UpdateResult:
    data: bytes
    rows_added: int
    first_row: int
    last_row: int
    month_sheet: str
    report_date: dt.date


def _find_end_of_rows(zin: zipfile.ZipFile, part: str):
    """Pass 1: stream the Data sheet once; return (byte offset of '</sheetData>', the rows just before it)."""
    pos, prev = 0, b""
    for chunk in _iter_chunks(zin, part):
        buf = prev + chunk
        j = buf.find(b"</sheetData>")
        if j >= 0:
            abs_off = pos - len(prev) + j
            return abs_off, buf[:j][-WINDOW:]
        pos += len(chunk)
        prev = buf[-WINDOW:]
        # keep `prev` aligned: pos counts bytes consumed, prev is the last WINDOW bytes of them
    raise ValueError("Could not find the end of the rows in the Data sheet.")


def append_rows(master: bytes, rows: list[dict], report_date: dt.date) -> UpdateResult:
    """Append rows to the Data sheet (streamed), move B4 on the month sheet, return the new workbook bytes."""
    if not rows:
        raise ValueError("Nothing to append.")
    if any(not r.get("Agent") for r in rows):
        raise ValueError("Some rows have no person - choose the person for every EOD file.")
    zin = zipfile.ZipFile(io.BytesIO(master))
    parts = _sheet_parts(zin)
    if config.DATA_SHEET not in parts:
        raise ValueError("No 'Data' sheet found - wrong master file?")
    data_part = parts[config.DATA_SHEET]
    month_sheet = find_month_sheet(parts, report_date)
    if month_sheet is None:
        raise ValueError(f"The master has no month sheet for {report_date:%B %Y}. Create it first (copy last "
                         f"month's sheet and rename it, e.g. {report_date.strftime('%b')}'{report_date.year}), "
                         "then run again.")
    label = f"{report_date.strftime('%b')}'{report_date:%y}"        # the Month column reads Dec'26

    # ---- pass 1
    end_off, before = _find_end_of_rows(zin, data_part)
    matches = list(re.finditer(rb'<row r="(\d+)"([^>]*)>(.*?)</row>', before, flags=re.S))
    if len(matches) < 5:
        raise ValueError("Could not read the last rows of the Data sheet.")
    last_row = int(matches[-1].group(1))
    new_last = last_row + len(rows)
    row_attrs = re.sub(r'\s*spans="[^"]*"', "", matches[-1].group(2).decode())
    styles = _learn_styles(matches[-400:][1:])

    add = []
    for n, row in enumerate(rows, start=1):
        r = last_row + n
        cells = []
        for ci, (kind, v) in enumerate(build_cells(row, label, report_date)):
            col = col_letter(ci)
            ref, st = f"{col}{r}", _style_for(styles, col, kind)
            if kind == "s" and v not in (None, ""):
                cells.append(_inline(ref, st, v))
            elif kind in ("n", "d") and v is not None:
                cells.append(_num(ref, st, v))
        add.append(f'<row r="{r}"{row_attrs}>{"".join(cells)}</row>')
    new_rows = "".join(add).encode("utf8")

    # ---- small parts
    serial = to_serial(report_date)
    mpart = parts[month_sheet]
    mxml = zin.read(mpart)
    cell = config.MONTH_SHEET_DATE_CELL.encode()
    pat = re.compile(rb'(<c r="%s"[^>]*>)<v>[\d.]+</v>(</c>)' % cell)
    if not pat.search(mxml):
        raise ValueError(f"Cell {config.MONTH_SHEET_DATE_CELL} on '{month_sheet}' is not a plain date value as expected.")
    replace = {mpart: pat.sub(lambda m: m.group(1) + b"<v>%d</v>" % serial + m.group(2), mxml, count=1)}
    wxml = zin.read("xl/workbook.xml")
    if b"fullCalcOnLoad" not in wxml:
        if re.search(rb"<calcPr", wxml):
            wxml = re.sub(rb"<calcPr([^>]*?)/>", rb'<calcPr\1 fullCalcOnLoad="1"/>', wxml, count=1)
        else:
            wxml = wxml.replace(b"</workbook>", b'<calcPr fullCalcOnLoad="1"/></workbook>')
    replace["xl/workbook.xml"] = wxml
    for info in zin.infolist():
        if re.match(r"xl/pivotCache/pivotCacheDefinition\d+\.xml$", info.filename):
            pc = zin.read(info.filename)
            if b"refreshOnLoad" not in pc:
                replace[info.filename] = pc.replace(b"<pivotCacheDefinition ", b'<pivotCacheDefinition refreshOnLoad="1" ', 1)

    # ---- pass 2: write the package; the Data sheet is copied through in chunks, rows go in at end_off
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED, compresslevel=4) as zout:
        for info in zin.infolist():
            zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
            zi.compress_type = zipfile.ZIP_DEFLATED
            zi.external_attr = info.external_attr
            if info.filename != data_part:
                zout.writestr(zi, replace.get(info.filename) or zin.read(info.filename))
                continue
            with zout.open(zi, "w", force_zip64=True) as dst:
                pos, first = 0, True
                for chunk in _iter_chunks(zin, data_part):
                    if first:
                        chunk = re.sub(rb'<dimension ref="A1:([A-Z]+)\d+"/>',
                                       lambda m: b'<dimension ref="A1:' + m.group(1) + str(new_last).encode() + b'"/>',
                                       chunk, count=1)
                        first = False
                    # the dimension edit changes the first chunk's length, so offsets are tracked on the ORIGINAL bytes
                    orig_len = len(chunk) - (len(str(new_last)) - len(str(last_row))) if pos == 0 else len(chunk)
                    if pos <= end_off < pos + orig_len:
                        k = end_off - pos + (len(chunk) - orig_len)
                        dst.write(chunk[:k] + new_rows + chunk[k:])
                    else:
                        dst.write(chunk)
                    pos += orig_len
    return UpdateResult(buf.getvalue(), len(rows), last_row + 1, new_last, month_sheet, report_date)


def output_filename(original: str, report_date: dt.date) -> str:
    """..._Specialist__E-Commerce_Specialist_9-Dec-2026.xlsx -> same name with the new date."""
    stamp = f"{report_date.day}-{report_date.strftime('%b')}-{report_date.year}"
    if re.search(r"\d{1,2}-[A-Za-z]{3}-\d{4}", original):
        name = re.sub(r"\d{1,2}-[A-Za-z]{3}-\d{4}", stamp, original)
    else:
        name = f"{original.rsplit('.', 1)[0]}_{stamp}.xlsx"
    return re.sub(r"__\d+_(?=\.xlsx$)", "", name)
