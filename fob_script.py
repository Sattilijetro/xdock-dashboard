"""
WW FOB Update Script builder (TN3270 On-Order Maintenance, CSMOOM1 -> CSMOOM3).

Turns a spreadsheet of POs (.xlsx / .xls / .csv) into the WW macro script that, for every PO,
opens On-Order Maintenance type E, keys the new FOB charge with code W, keys the date,
sets Re-Transmit EDI PO to N and saves.

The keystrokes copy the approved template EXACTLY. Only three lines change per PO:
PO number, FOB amount and date. Do not "improve" the keystrokes - an earlier version that
dropped the date steps broke the script. Some "key tab" lines end with a trailing space on purpose.
"""
from __future__ import annotations

import csv
import io
import re
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

import openpyxl

# ---------------------------------------------------------------------------
# Template (do not edit)
# ---------------------------------------------------------------------------
TABS = ("key tab\nkey tab\nkey tab\nkey tab \nkey tab\nkey tab \nkey tab \nkey tab \n"
        "key tab \nkey tab \nkey tab \nkey tab \nkey tab \nkey tab \nkey tab\n")


def block(po: str, amt: int, date_str: str) -> str:
    return (f"\ntype {po}\nkey tab\ntype e\nkey enter\nwait 1000\n"
            + TABS
            + f"type {amt:05d}\ntype w\n"
            + "key CursorUp\n" * 7
            + f"type {date_str}\n"
            + "key CursorDown\nkey CursorDown\nkey tab\nwait 500\ntype N\n"
            + "wait 1000\nkey enter\nwait 1500\n\n")


# First PO block of the user's approved ww_script.txt, used to verify every generated block.
_REFERENCE_BLOCK = block("120-25675", 350, "10/07/26")
_VARIABLE_LINES = (1, 21, 30)   # 0-based line indexes of PO / FOB / date inside a block

EXCEL_EPOCH = datetime(1899, 12, 30)
PO_RE = re.compile(r"^\d{3}-\d{5}$")


# ---------------------------------------------------------------------------
# Data classes
# ---------------------------------------------------------------------------
@dataclass
class Row:
    po: str
    fob_raw: object
    amt: int | None          # rounded whole dollars, None if blank/invalid
    file_date: date | None
    sheet: str
    excel_row: int
    po_raw: object = None
    fob_value: Decimal | None = None


@dataclass
class Result:
    rows: list = field(default_factory=list)        # final rows in script order (dicts)
    notes: list = field(default_factory=list)       # info messages
    warnings: list = field(default_factory=list)    # things the user should look at
    errors: list = field(default_factory=list)      # blocking problems
    conflicts: list = field(default_factory=list)   # duplicate POs with different values (dicts)
    duplicates_removed: int = 0
    has_file_dates: bool = False
    script: str = ""


# ---------------------------------------------------------------------------
# Reading
# ---------------------------------------------------------------------------
def _norm(v) -> str:
    return re.sub(r"[^a-z0-9#]", "", str(v or "").strip().lower())


def _is_po_header(v) -> bool:
    n = _norm(v)
    return n in {"po", "po#", "pono", "ponumber", "ponum", "purchaseorder", "purchaseorder#"} or \
        (n.startswith("po") and len(n) <= 8 and not n.startswith("pos") and "date" not in n)


def _parse_date(v):
    """Return a date or None. Handles datetime, date, Excel serials and common strings."""
    if v is None or (isinstance(v, str) and not v.strip()):
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        if 30000 < float(v) < 80000:        # plausible Excel serial (1982-2119)
            return (EXCEL_EPOCH + timedelta(days=int(float(v)))).date()
        return None
    s = str(v).strip()
    if re.fullmatch(r"\d{5}(\.0+)?", s):
        return _parse_date(float(s))
    for fmt in ("%m/%d/%y", "%m/%d/%Y", "%Y-%m-%d", "%Y-%m-%d %H:%M:%S", "%m-%d-%Y", "%m-%d-%y", "%d-%b-%Y", "%d-%b-%y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def _read_tables(file, filename: str) -> dict:
    """Return {sheet_name: [row tuples]} for every sheet."""
    name = filename.lower()
    data = file.read() if hasattr(file, "read") else Path(file).read_bytes()
    if name.endswith(".csv"):
        text = data.decode("utf-8-sig", errors="replace")
        return {"CSV": [tuple(r) for r in csv.reader(io.StringIO(text))]}
    if name.endswith(".xls"):
        import pandas as pd
        sheets = pd.read_excel(io.BytesIO(data), sheet_name=None, header=None)
        return {k: [tuple(None if (isinstance(x, float) and x != x) else x for x in r)
                    for r in df.itertuples(index=False)] for k, df in sheets.items()}
    wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True, read_only=True)
    out = {ws.title: [tuple(r) for r in ws.iter_rows(values_only=True)] for ws in wb.worksheets}
    wb.close()
    return out


def _locate_columns(rows):
    """Find header row and the PO / FOB / date column indexes."""
    for hi, r in enumerate(rows[:15]):
        po_c = next((i for i, v in enumerate(r) if _is_po_header(v)), None)
        if po_c is None:
            continue
        fob_cols = [i for i, v in enumerate(r) if "fob" in _norm(v)]
        if not fob_cols:
            continue
        pref = [i for i in fob_cols if any(k in _norm(r[i]) for k in ("updated", "new", "revised", "corrected"))]
        fob_c = pref[0] if pref else fob_cols[0]
        # date column: a header with "date", preferring pickup / release, else an unlabeled column of dates
        date_cols = [i for i, v in enumerate(r) if "date" in _norm(v).replace("updated", "")]
        pref_d = [i for i in date_cols if any(k in _norm(r[i]) for k in ("pickup", "release", "pu"))]
        date_c = pref_d[0] if pref_d else (date_cols[0] if date_cols else None)
        if date_c is None:
            body = rows[hi + 1:]
            for i in range(max((len(x) for x in rows), default=0)):
                if i in (po_c, fob_c) or (i < len(r) and _norm(r[i])):
                    continue
                vals = [x[i] for x in body if i < len(x) and x[i] not in (None, "")]
                if vals and sum(_parse_date(v) is not None for v in vals) >= max(1, len(vals) * 0.8):
                    date_c = i
                    break
        return hi, po_c, fob_c, date_c
    return None


def _clean_po(v):
    if v is None:
        return None
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    s = str(v).strip()
    if not s:
        return None
    digits = re.sub(r"\D", "", s)
    if PO_RE.match(s):
        return s
    if len(digits) == 8 and re.fullmatch(r"[\d\s-]+", s):
        return f"{digits[:3]}-{digits[3:]}"
    return s  # invalid - reported later


def _to_decimal(v):
    if v is None or (isinstance(v, str) and not v.strip()):
        return None
    try:
        return Decimal(str(v).replace("$", "").replace(",", "").strip())
    except InvalidOperation:
        return None


def read_rows(file, filename: str):
    """Read every sheet; return (rows, notes, errors, has_file_dates)."""
    tables = _read_tables(file, filename)
    notes, errors, per_sheet = [], [], {}
    for sheet, rows in tables.items():
        loc = _locate_columns(rows)
        if loc is None:
            if any(any(c not in (None, "") for c in r) for r in rows):
                notes.append(f"Sheet '{sheet}' skipped: no PO + FOB header found.")
            continue
        hi, po_c, fob_c, date_c = loc
        parsed = []
        for ri, r in enumerate(rows[hi + 1:], start=hi + 2):
            get = lambda c: r[c] if c is not None and c < len(r) else None
            po_raw = get(po_c)
            po = _clean_po(po_raw)
            if po is None:
                continue
            fob_raw = get(fob_c)
            dec = _to_decimal(fob_raw)
            amt = int(dec.quantize(Decimal("1"), rounding=ROUND_HALF_UP)) if dec is not None else None
            parsed.append(Row(po=po, po_raw=po_raw, fob_raw=fob_raw, fob_value=dec, amt=amt,
                              file_date=_parse_date(get(date_c)), sheet=sheet, excel_row=ri))
        if parsed:
            per_sheet[sheet] = (parsed, date_c is not None)

    if not per_sheet:
        errors.append("No PO / FOB data found. The file needs a PO column and a FOB column (e.g. 'PO', 'FOB', 'FOB Chrg', 'Updated FOB').")
        return [], notes, errors, False

    names = list(per_sheet)
    first_keys = {(x.po, x.amt, x.file_date) for x in per_sheet[names[0]][0]}
    first_keys_nodate = {(x.po, x.amt) for x in per_sheet[names[0]][0]}
    rows, has_dates = list(per_sheet[names[0]][0]), per_sheet[names[0]][1]
    for nm in names[1:]:
        srows, sdates = per_sheet[nm]
        repeats = all(((x.po, x.amt, x.file_date) in first_keys) if x.file_date
                      else ((x.po, x.amt) in first_keys_nodate) for x in srows)
        if repeats:
            notes.append(f"Sheet '{nm}' only repeats rows from '{names[0]}', so only '{names[0]}' was used.")
            continue
        notes.append(f"Rows from sheet '{nm}' were included too.")
        rows.extend(srows)
        has_dates = has_dates or sdates
    return rows, notes, errors, has_dates


# ---------------------------------------------------------------------------
# Cleaning + building
# ---------------------------------------------------------------------------
def build(file, filename: str, default_date: date, use_file_dates: bool = True,
          past_to_today: bool = False, today: date | None = None, pct=0) -> Result:
    """pct: percentage added to every FOB before rounding (20 -> 200 becomes 240). 0 = no change."""
    today = today or date.today()
    res = Result()
    rows, res.notes, res.errors, res.has_file_dates = read_rows(file, filename)
    if res.errors:
        return res

    # PO format
    bad = [r for r in rows if not PO_RE.match(r.po)]
    for r in bad:
        res.errors.append(f"PO '{r.po_raw}' (sheet '{r.sheet}', row {r.excel_row}) is not in XXX-XXXXX format.")
    rows = [r for r in rows if PO_RE.match(r.po)]

    # FOB values that are present but not numbers
    for r in rows:
        if r.amt is None and r.fob_raw not in (None, "") and str(r.fob_raw).strip():
            res.errors.append(f"PO {r.po}: FOB value '{r.fob_raw}' is not a number.")
    if res.errors:
        return res

    # Percentage uplift (applied before rounding)
    pct = Decimal(str(pct or 0))
    for r in rows:
        r.adj_value = r.fob_value
        if pct and r.fob_value is not None:
            r.adj_value = r.fob_value * (1 + pct / 100)
            r.amt = int(r.adj_value.quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    if pct:
        res.notes.append(f"Added {pct.normalize():f}% to every FOB before rounding (e.g. 200 -> "
                         f"{int((Decimal(200) * (1 + pct / 100)).quantize(Decimal('1'), rounding=ROUND_HALF_UP))}).")

    # Resolve date per row
    for r in rows:
        r.final_date = (r.file_date if (use_file_dates and r.file_date) else default_date)
        r.date_source = "file" if (use_file_dates and r.file_date) else "default"

    # Duplicates
    seen, order = {}, []
    for r in rows:
        key = r.po
        if key not in seen:
            seen[key] = [r]
            order.append(key)
        else:
            seen[key].append(r)
    unique = []
    for po in order:
        group = seen[po]
        variants = {(g.amt, g.final_date) for g in group}
        if len(variants) > 1:
            res.conflicts.append({
                "PO": po,
                "Rows": ", ".join(f"{g.sheet}!{g.excel_row}: FOB {g.fob_raw} / {g.final_date:%m/%d/%y}" for g in group),
            })
            continue
        res.duplicates_removed += len(group) - 1
        unique.append(group[0])
    if res.conflicts:
        res.errors.append(f"{len(res.conflicts)} PO(s) appear more than once with different FOB or date. "
                          "Fix the file (keep the correct row) and upload it again.")
        return res

    # Past dates
    past = [r for r in unique if r.final_date < today]
    if past:
        if past_to_today:
            for r in past:
                r.final_date, r.date_source = today, "today (was past)"
            res.notes.append(f"{len(past)} past date(s) changed to today ({today:%m/%d/%y}).")
        else:
            res.warnings.append(f"{len(past)} PO(s) have a date in the past ({', '.join(sorted({f'{r.final_date:%m/%d/%y}' for r in past}))}). "
                                "Past dates are the most likely reason a run stalls - tick 'Change past dates to today' to fix.")

    # Zero / blank FOB -> end of script
    zero = [r for r in unique if not r.amt]
    if zero:
        res.warnings.append(f"FOB is 0 or blank for {', '.join(r.po for r in zero)} - moved to the END of the script "
                            "so the rest finish if it fails.")
    ordered = [r for r in unique if r.amt] + zero

    # Large rounding on small FOBs
    for r in ordered:
        v = r.adj_value
        if v is not None and r.amt is not None:
            diff = abs(v - r.amt)
            if v != 0 and diff >= Decimal("0.25") and diff / abs(v) >= Decimal("0.05"):
                res.warnings.append(f"PO {r.po}: FOB {v.normalize():f} rounds to {r.amt} ({float(diff / abs(v)):.0%} change).")
        if r.amt is not None and r.amt > 99999:
            res.errors.append(f"PO {r.po}: FOB {r.amt} is more than 5 digits and cannot be keyed.")

    # Build script
    parts = []
    for r in ordered:
        amt = r.amt or 0
        parts.append(block(r.po, amt, r.final_date.strftime("%m/%d/%y")))
        row = {"PO": r.po, "FOB (file)": "" if r.fob_raw is None else str(r.fob_raw)}
        if pct:
            row[f"FOB + {pct.normalize():f}%"] = "" if r.adj_value is None else f"{r.adj_value:.2f}"
        res.rows.append({**row, "FOB keyed": f"{amt:05d}", "Date": r.final_date.strftime("%m/%d/%y"),
                         "Date source": r.date_source, "Sheet / Row": f"{r.sheet}!{r.excel_row}"})
    res.script = "".join(parts)
    if res.errors:
        res.script = ""
        return res

    # Verify
    problems = verify(res.script, [x["PO"] for x in res.rows])
    if problems:
        res.errors.extend(problems)
        res.script = ""
    return res


def verify(script: str, pos: list) -> list:
    """Check block count and that every block matches the template except the PO / FOB / date lines."""
    problems = []
    lines = script.split("\n")
    if sum(1 for l in lines if l == "type e") != len(pos):
        problems.append("Verification failed: block count does not match number of POs.")
    n = _REFERENCE_BLOCK.count("\n")
    ref = _REFERENCE_BLOCK.split("\n")[:n]
    if len(lines) != n * len(pos) + 1:
        problems.append("Verification failed: script length does not match number of POs.")
        return problems
    for k, po in enumerate(pos):
        chunk = lines[k * n:(k + 1) * n]
        if any(chunk[j] != ref[j] for j in range(n) if j not in _VARIABLE_LINES):
            problems.append(f"Verification failed: block for {po} does not match the template.")
            break
        if chunk[1] != f"type {po}" or not re.fullmatch(r"type \d{5}", chunk[21]) \
                or not re.fullmatch(r"type \d{2}/\d{2}/\d{2}", chunk[30]):
            problems.append(f"Verification failed: PO / FOB / date line wrong in block {k + 1} ({po}).")
            break
    try:
        script.encode("ascii")
    except UnicodeEncodeError:
        problems.append("Verification failed: script contains non-ASCII characters.")
    return problems


def script_bytes(script: str) -> bytes:
    """Plain ASCII with LF line endings."""
    return script.replace("\r\n", "\n").encode("ascii")


def vendor_from_filename(filename: str) -> str:
    stem = Path(filename).stem
    stem = re.sub(r"(?i)\b(fob|update|updates|pos?|list)\b", "", stem)
    stem = re.sub(r"[^A-Za-z0-9]+", "_", stem).strip("_")
    return stem or "Vendor"
