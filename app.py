import io
import re
import urllib.request
from datetime import date

import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.pagebreak import Break


# ---------------------------------------------------------------
# Period label helpers
# ---------------------------------------------------------------
def default_period_text(today=None):
    """Return '1 Mon - D Mon YYYY' for the current month up to today."""
    today = today or date.today()
    first = today.replace(day=1)
    return f"1 {first:%b} - {today.day} {today:%b %Y}"


def period_from_dates(date_strings):
    """
    Build a period label from a list/Series of 'dd/mm/yyyy' strings.
    Falls back to default_period_text() if no valid dates.
    """
    ds = pd.to_datetime(pd.Series(date_strings), format="%d/%m/%Y", errors="coerce").dropna()
    if ds.empty:
        return default_period_text()
    lo, hi = ds.min(), ds.max()
    if (lo.year, lo.month) == (hi.year, hi.month):
        return f"{lo.day} {lo:%b} - {hi.day} {hi:%b %Y}"
    return f"{lo.day} {lo:%b %Y} - {hi.day} {hi:%b %Y}"


DEFAULT_PERIOD = default_period_text()


def update_period_from_data():
    """
    Callback that runs BEFORE the script re-executes (fires on Generate click).
    It parses the raw source file and writes the derived period into
    st.session_state so the next rerun picks it up.
    """
    raw_bytes = st.session_state.get("raw_bytes")
    source_name = st.session_state.get("source_name", "file.xls")
    if not raw_bytes:
        return
    try:
        df = load_source(raw_bytes, source_name)
    except Exception:
        return
    if df.empty or "BillDate" not in df.columns:
        return
    data_period = period_from_dates(df["BillDate"])
    if data_period and data_period != st.session_state.get("period_text_input"):
        try:
            st.session_state["period_text_input"] = data_period
        except Exception:
            pass


# Tuned for A4 portrait with 0.4" top/bottom margins.
ROWS_PER_PAGE  = 49
BLOCK_OVERHEAD = 5
XL_THRESHOLD   = 20

# ---------- statement styling ----------
FONT_TITLE   = Font(name="Calibri", size=14, bold=True)
FONT_REF     = Font(name="Calibri", size=12, bold=True)
FONT_PERIOD  = Font(name="Calibri", size=10, italic=True)
FONT_HEADER  = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
FONT_BODY    = Font(name="Calibri", size=10)
FONT_BODY_SM = Font(name="Calibri", size=8)
FONT_TOTAL   = Font(name="Calibri", size=10, bold=True)
FONT_THANKS  = Font(name="Calibri", size=9, italic=True)
FONT_NEG     = Font(name="Calibri", size=10, bold=True, color="C00000")

FILL_HEADER  = PatternFill("solid", fgColor="305496")
FILL_TOTAL   = PatternFill("solid", fgColor="D9E1F2")
FILL_REF     = PatternFill("solid", fgColor="FCE4D6")

THIN   = Side(style="thin", color="B0B0B0")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT   = Alignment(horizontal="left",   vertical="center", wrap_text=True)
RIGHT  = Alignment(horizontal="right",  vertical="center")

HEADERS    = ["S.No", "Date", "Patient Name", "Investigation Done",
              "Investigation Charge", "Ambulance", "Discount",
              "Percent Cut", "Rate"]
# Widened column 4 and 5 to prevent text clipping
COL_WIDTHS = [6, 12, 20, 34, 14, 11, 10, 11, 10]
LONG_TEST_CHARS = 25

# ---------- referrer normalization ----------
_SPACE_RE = re.compile(r"\s+")
_PUNCT_RE = re.compile(r"[.,]+$")


def normalize_referrer(name):
    s = str(name).strip()
    s = _SPACE_RE.sub(" ", s)
    s = _PUNCT_RE.sub("", s)
    return s.upper()


def is_html_bytes(b):
    head = b[:1024].lstrip().lower()
    return head.startswith(b"<") or b"<html" in head or b"<table" in head


def clean_money(v):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = re.sub(r"[^\d.\-]", "", str(v))
    try:
        return float(s) if s not in ("", "-", ".") else 0.0
    except ValueError:
        return 0.0


def parse_date(v):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    try:
        return pd.to_datetime(v, dayfirst=True)
    except Exception:
        return None


def compute_rate(cut, disc, amb):
    """
    Signed commission for display:
        Rate = Percent Cut − Discount
    May be NEGATIVE (when Discount > Percent Cut).
    Negative rates are shown on the statement but are NOT deducted
    from totals — see effective_rate().
    """
    return cut - disc


def effective_rate(rate):
    """Rate used for all totals: negatives are treated as zero."""
    try:
        return rate if rate > 0 else 0.0
    except Exception:
        return 0.0


def effective_series(series):
    """Vectorised effective_rate over a pandas Series."""
    return series.clip(lower=0)


# ------------------------------------------------------------------
# Single-column dump parser
# ------------------------------------------------------------------
_REFNO_RE   = re.compile(r"^[A-Z]{2,6}\d{4,8}$")
_MOBILE_RE  = re.compile(r"^\d{10}$")
_AMB_RE     = re.compile(r"^\d{1,4}(?:\.\d{1,2})?$")
_AGE_RE     = re.compile(r"^(?:\d+\s*Years?(?:\s+\d+\s*Months?)?|\d+\s*Months?)$",
                         re.IGNORECASE)
_DATE_RE    = re.compile(r"^\d{1,2}/\d{1,2}/\d{2,4}$")
_MONEY_RE   = re.compile(r"^₹?-?\d+(?:\.\d+)?$")
_PROFIT_RE  = re.compile(r"^₹(-?\d+(?:\.\d+)?)$")

# Test-name prefixes used to find the ReferBy/TestName boundary in the
# glued string. Extend this list if new test names appear.
TEST_PREFIXES = (
    "USG ", "X-RAY ", "X RAY ", "TVS", "FOETAL ", "LEVEL ", "SCROTUM",
    "HIP/", "OBST", "PERIPHERAL ", "11 TO 14 ", "FOLLICULAR ",
)


def _split_dump_row(text):
    """
    Split one glued row from Dr_CommissionReport.xls into canonical fields.
    Layout: RefNo|PatientName|Mobile|Ambulance|Age|BillDate|ReferBy|TestName|
            PatientRate|DiscPercent|CutRate|Profit
    Returns a dict or None.
    """
    s = str(text).strip()
    if not s:
        return None

    m = re.match(r"^([A-Z]{2,6}\d{4,8})(.*)$", s)
    if not m:
        return None
    refno, rest = m.group(1), m.group(2)

    date_match = re.search(r"\b(\d{1,2}/\d{1,2}/\d{2,4})\b", rest)
    if not date_match:
        return None
    billdate = date_match.group(1)
    left_of_date  = rest[:date_match.start()]
    right_of_date = rest[date_match.end():]

    # Age: "N Years [M Months]" / "N Months"
    age = ""
    age_match = re.search(
        r"(\d+\s*Years?(?:\s+\d+\s*Months?)?|\d+\s*Months?)\s*$",
        left_of_date, re.IGNORECASE,
    )
    if age_match:
        age = age_match.group(1).strip()
        left_of_date = left_of_date[:age_match.start()]

    # Ambulance: small number glued before age
    amb = "0"
    amb_match = re.search(r"(\d{1,4}(?:\.\d{1,2})?)\s*$", left_of_date)
    if amb_match:
        amb = amb_match.group(1)
        left_of_date = left_of_date[:amb_match.start()]

    # Mobile: exactly 10 digits
    mobile = ""
    mob_match = re.search(r"(\d{10})\s*$", left_of_date)
    if mob_match:
        mobile = mob_match.group(1)
        left_of_date = left_of_date[:mob_match.start()]

    patient_name = left_of_date.strip()
    if not patient_name:
        return None

    # Profit: ₹-prefixed at end
    pm = re.search(r"₹(-?\d+(?:\.\d+)?)\s*$", right_of_date)
    if not pm:
        return None
    profit = pm.group(1)
    right_of_date = right_of_date[:pm.start()]

    # Trailing three numbers: CutRate, DiscPercent, PatientRate
    nums = re.findall(r"(\d+(?:\.\d+)?)", right_of_date)
    if len(nums) < 3:
        return None
    cut, disc, patrate = nums[-1], nums[-2], nums[-3]

    tail = right_of_date
    for _ in range(3):
        tm = re.search(r"(\d+(?:\.\d+)?)\s*$", tail)
        tail = tail[:tm.start()]
    ref_and_test = tail.strip()

    return {
        "RefNo":       refno,
        "PatientName": patient_name,
        "Mobile":      mobile,
        "Ambulance":   amb,
        "Age":         age,
        "BillDate":    billdate,
        "ReferBy":     ref_and_test,
        "TestName":    "",
        "PatientRate": patrate,
        "DiscPercent": disc,
        "CutRate":     cut,
        "Profit":      profit,
    }


def _resolve_referrer_and_test(ref_and_test, known_referrers):
    """Split glued 'ReferByTestName' using longest known-referrer prefix."""
    s = ref_and_test.strip()
    if not known_referrers:
        return s, ""
    best = ""
    for r in known_referrers:
        if s.upper().startswith(r.upper()) and len(r) > len(best):
            best = r
    if best:
        test = s[len(best):].strip(" .-")
        return best, test
    return s, ""


def _parse_single_column_dump(df, filename="file.xls"):
    """Handle sheets where the whole row is one string in column A."""
    col = df.columns[0]
    rows = df[col].astype(str).tolist()

    parsed = []
    for raw in rows:
        row = _split_dump_row(raw)
        if row is not None:
            parsed.append(row)

    if not parsed:
        raise ValueError(
            "Could not parse the single-column dump file. Expected field order: "
            "RefNo|PatientName|Mobile|Ambulance|Age|BillDate|ReferBy|TestName|"
            "PatientRate|DiscPercent|CutRate|Profit."
        )

    out = pd.DataFrame(parsed)

    # Build referrer vocabulary: for each row, strip the test-name prefix
    # from the glued ref_and_test string.
    known = set()
    for s in out["ReferBy"]:
        s = s.strip()
        upper = s.upper()
        cut_at = len(s)
        for p in TEST_PREFIXES:
            idx = upper.find(p)
            if 0 < idx < cut_at:
                cut_at = idx
        candidate = s[:cut_at].strip(" .-,")
        if candidate:
            known.add(candidate)

    resolved = out["ReferBy"].apply(lambda s: _resolve_referrer_and_test(s, known))
    out["ReferBy"]  = [r for r, _ in resolved]
    out["TestName"] = [t for _, t in resolved]

    out["BillDate"] = pd.to_datetime(out["BillDate"], dayfirst=True, errors="coerce")
    out["BillDate"] = out["BillDate"].dt.strftime("%d/%m/%Y")

    for extra in ["Mobile", "Age", "Profit"]:
        if extra in out.columns:
            out = out.drop(columns=[extra])

    return out


# ------------------------------------------------------------------
# Source loader
# ------------------------------------------------------------------
def _score_sheet(df):
    """Return how many of the required canonical columns this sheet has."""
    cols = [str(c).strip() for c in df.columns]
    aliases = {
        "PatientName": ["PatientName", "Patient Name"],
        "BillDate":    ["BillDate", "Bill Date", "Date"],
        "ReferBy":     ["ReferBy", "Refer By", "Referrer"],
        "TestName":    ["TestName", "Test Name", "Investigation"],
        "PatientRate": ["PatientRate", "Patient Rate", "Charge", "Investigation Charge"],
        "DiscPercent": ["DiscPercent", "Disc", "Discount"],
        "CutRate":     ["CutRate", "PercentCut", "Percent Cut"],
        "Ambulance":   ["Ambulance", "Ambulance Charge", "Amb", "AMB",
                        "Ambulance<br>", "Ambulance\n", "Ambulance "],
    }
    score = 0
    for opts in aliases.values():
        if any(o in cols for o in opts):
            score += 1
    return score


def load_source(raw_bytes, filename="file.xls"):
    if isinstance(raw_bytes, str):
        raw_bytes = raw_bytes.encode("utf-8", errors="ignore")

    if is_html_bytes(raw_bytes):
        try:
            tables = pd.read_html(io.BytesIO(raw_bytes))
        except Exception as e:
            raise ValueError(f"Could not parse HTML table: {e}")
        if not tables:
            raise ValueError("No <table> found in the HTML file.")
        df = max(tables, key=lambda t: t.shape[0] * t.shape[1])
    else:
        engine = "xlrd" if filename.lower().endswith(".xls") else "openpyxl"
        try:
            xls = pd.ExcelFile(io.BytesIO(raw_bytes), engine=engine)
        except Exception:
            alt = "openpyxl" if engine == "xlrd" else "xlrd"
            xls = pd.ExcelFile(io.BytesIO(raw_bytes), engine=alt)

        best_df, best_score, best_name = None, -1, None
        for sheet in xls.sheet_names:
            try:
                candidate = xls.parse(sheet)
            except Exception:
                continue
            s = _score_sheet(candidate)
            if s > best_score:
                best_df, best_score, best_name = candidate, s, sheet

        if best_df is None:
            raise ValueError(
                "Could not find a data sheet in this workbook.\n"
                "If you uploaded the *output* report, upload the flat "
                "*source* file instead."
            )
        df = best_df

    df.columns = [str(c).strip() for c in df.columns]

    # Single glued column → use the dedicated dump parser.
    if len(df.columns) == 1:
        df = _parse_single_column_dump(df, filename)
    else:
        aliases = {
            "RefNo":       ["RefNo", "Ref No", "Reference"],
            "PatientName": ["PatientName", "Patient Name"],
            "BillDate":    ["BillDate", "Bill Date", "Date"],
            "ReferBy":     ["ReferBy", "Refer By", "Referrer"],
            "TestName":    ["TestName", "Test Name", "Investigation"],
            "PatientRate": ["PatientRate", "Patient Rate", "Charge",
                            "Investigation Charge"],
            "DiscPercent": ["DiscPercent", "Disc", "Discount"],
            "CutRate":     ["CutRate", "PercentCut", "Percent Cut"],
            "Ambulance":   ["Ambulance", "Ambulance Charge", "Amb", "AMB",
                            "Ambulance<br>", "Ambulance\n", "Ambulance "],
        }
        rename = {}
        for canonical, options in aliases.items():
            for opt in options:
                if opt in df.columns and opt != canonical:
                    rename[opt] = canonical
                    break
        if rename:
            df = df.rename(columns=rename)

    required = ["PatientName", "BillDate", "ReferBy", "TestName",
                "PatientRate", "DiscPercent", "CutRate", "Ambulance"]
    missing = [c for c in required if c not in df.columns]
    if missing:
        raise ValueError(
            f"Missing columns: {missing}\nFound: {list(df.columns)}\n\n"
            "If you uploaded the *output* report, please upload the flat "
            "*source* file instead (the original Dr_CommissionReport export)."
        )

    # Capture the original Rate column before dropping it, so we can audit it.
    if "Rate" in df.columns:
        df["_orig_file_rate"] = df["Rate"].apply(clean_money)

    for c in ["Rate", "Profit"]:
        if c in df.columns:
            df = df.drop(columns=[c])

    referby_str = df["ReferBy"].astype(str).str.strip().str.upper()
    df = df[~referby_str.isin(["TOTAL", "GRAND TOTAL", "SUM", ""])]

    if "RefNo" in df.columns:
        refno_str = df["RefNo"].astype(str).str.strip()
        df = df[~refno_str.isin(["", "nan", "TOTAL"])]

    df["ReferBy"] = df["ReferBy"].astype(str).apply(normalize_referrer)

    for c in ["PatientRate", "DiscPercent", "CutRate", "Ambulance"]:
        df[c] = df[c].apply(clean_money)

    df["PatientName"] = df["PatientName"].astype(str).str.strip()
    df["TestName"]    = df["TestName"].astype(str).str.strip()

    df["_date"] = df["BillDate"].apply(parse_date)
    df = df.sort_values(by=["ReferBy", "_date"], kind="stable").reset_index(drop=True)
    df["BillDate"] = df["_date"].apply(
        lambda d: d.strftime("%d/%m/%Y") if d is not None else ""
    )
    df = df.drop(columns=["_date"])

    df = df[df["ReferBy"].notna() & (df["ReferBy"] != "") & (df["ReferBy"] != "nan")]

    # Signed Rate: may be negative (Discount > Percent Cut).
    df["Rate"] = df.apply(
        lambda r: compute_rate(r["CutRate"], r["DiscPercent"], r["Ambulance"]),
        axis=1,
    )
    # Effective Rate used for all totals: negatives → 0.
    df["EffectiveRate"] = df["Rate"].apply(effective_rate)

    return df.reset_index(drop=True)


def fetch_from_gdrive(url_or_id):
    s = url_or_id.strip()
    if not s:
        raise ValueError("Empty link.")

    fid = None
    for pat in (r"/file/d/([A-Za-z0-9_-]+)",
                r"/spreadsheets/d/([A-Za-z0-9_-]+)",
                r"[?&]id=([A-Za-z0-9_-]+)"):
        m = re.search(pat, s)
        if m:
            fid = m.group(1)
            break
    if not fid:
        fid = s

    if "docs.google.com/spreadsheets" in s or "/spreadsheets/" in s:
        export_url = f"https://docs.google.com/spreadsheets/d/{fid}/export?format=xlsx"
    else:
        export_url = f"https://drive.google.com/uc?export=download&id={fid}"

    req = urllib.request.Request(export_url,
                                 headers={"User-Agent": "Mozilla/5.0"})
    try:
        with urllib.request.urlopen(req, timeout=60) as r:
            data = r.read()
    except Exception as e:
        raise ValueError(f"Fetch failed: {e}")

    if not data or len(data) < 100:
        raise ValueError("Downloaded file is empty or too small. "
                         "Make sure the file is shared as 'Anyone with the link'.")
    return data


# ------------------------------------------------------------------
# Workbook building
# ------------------------------------------------------------------
def pack_referrers(ref_groups):
    sheets = []
    small, medium, large, xl = [], [], [], []

    for name, g in ref_groups:
        n = len(g)
        if n >= XL_THRESHOLD:
            xl.append((name, g))
        elif n >= 10:
            large.append((name, g))
        elif n >= 3:
            medium.append((name, g))
        else:
            small.append((name, g))

    for i, (name, g) in enumerate(xl, 1):
        sheets.append((f"XL{i}", [(name, g)]))

    def fill(bucket, cap, prefix):
        out, cur, used = [], [], 0
        for name, g in bucket:
            need = BLOCK_OVERHEAD + len(g)
            if used + need > cap and cur:
                out.append(cur)
                cur, used = [], 0
            cur.append((name, g))
            used += need
        if cur:
            out.append(cur)
        for i, grp in enumerate(out, 1):
            sheets.append((f"{prefix}{i}", grp))

    fill(large,  ROWS_PER_PAGE, "L")
    fill(medium, ROWS_PER_PAGE, "M")
    fill(small,  ROWS_PER_PAGE, "P")
    return sheets


def write_index(ws, ref_groups, sheet_map, period_text, serial_map):
    FONT_IDX_TITLE  = Font(name="Calibri", size=16, bold=True)
    FONT_IDX_HEADER = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    FONT_IDX_BODY   = Font(name="Calibri", size=11)
    FONT_IDX_TOTAL  = Font(name="Calibri", size=11, bold=True)
    FONT_IDX_LINK   = Font(name="Calibri", size=11, color="0563C1", underline="single")

    IDX_HEADERS = ["S.No", "Referrer", "Lines", "Rate (₹)",
                   "S/A", "F/NF", "D/ND", "ONLINE", "Go"]

    ws["A1"] = f"Commission Report Index — {period_text}"
    ws["A1"].font = FONT_IDX_TITLE
    ws.merge_cells("A1:Q1")
    ws.row_dimensions[1].height = 24

    table_starts = [1, 11]

    block_widths = [6, 28, 8, 12, 6, 8, 8, 10, 5]
    col_widths = {}
    for start in table_starts:
        for off, w in enumerate(block_widths):
            col_widths[start + off] = w
    col_widths[10] = 2
    for c, w in col_widths.items():
        ws.column_dimensions[get_column_letter(c)].width = w

    n = len(ref_groups)
    per_col = (n + 1) // 2
    columns = [ref_groups[0:per_col],
               ref_groups[per_col:2*per_col]]

    header_row = 2
    start_row  = 3

    grand_total = 0.0
    grand_items = 0

    for start_col, group in zip(table_starts, columns):
        for i, h in enumerate(IDX_HEADERS):
            c = ws.cell(row=header_row, column=start_col + i, value=h)
            c.font = FONT_IDX_HEADER
            c.fill = FILL_HEADER
            c.alignment = CENTER
            c.border = BORDER
        ws.row_dimensions[header_row].height = 17

        r = start_row
        for name, g in group:
            sn, fr = sheet_map[name]
            serial = serial_map.get(name, "")

            # Effective total (negatives treated as zero)
            eff_total = float(g["EffectiveRate"].sum())

            c = ws.cell(row=r, column=start_col, value=serial)
            c.font = FONT_IDX_BODY; c.border = BORDER; c.alignment = CENTER

            c = ws.cell(row=r, column=start_col + 1, value=name)
            c.font = FONT_IDX_BODY; c.border = BORDER; c.alignment = LEFT

            c = ws.cell(row=r, column=start_col + 2, value=len(g))
            c.font = FONT_IDX_BODY; c.border = BORDER; c.alignment = CENTER

            c = ws.cell(row=r, column=start_col + 3, value=eff_total)
            c.font = FONT_IDX_BODY; c.border = BORDER; c.alignment = RIGHT
            c.number_format = "#,##0"

            for i in range(4, 8):
                c = ws.cell(row=r, column=start_col + i, value=None)
                c.font = FONT_IDX_BODY; c.border = BORDER; c.alignment = CENTER

            link = ws.cell(row=r, column=start_col + 8, value="►")
            link.hyperlink = f"#'{sn}'!A{fr}"
            link.font = FONT_IDX_LINK; link.border = BORDER; link.alignment = CENTER

            ws.row_dimensions[r].height = 14
            grand_total += eff_total
            grand_items += len(g)
            r += 1

        c = ws.cell(row=r, column=start_col, value="")
        c.fill = FILL_TOTAL; c.border = BORDER

        c = ws.cell(row=r, column=start_col + 1, value="SUBTOTAL")
        c.font = FONT_IDX_TOTAL; c.fill = FILL_TOTAL
        c.border = BORDER; c.alignment = LEFT

        c = ws.cell(row=r, column=start_col + 2,
                    value=sum(len(g) for _, g in group))
        c.font = FONT_IDX_TOTAL; c.fill = FILL_TOTAL
        c.border = BORDER; c.alignment = CENTER

        c = ws.cell(row=r, column=start_col + 3,
                    value=sum(float(g["EffectiveRate"].sum()) for _, g in group))
        c.font = FONT_IDX_TOTAL; c.fill = FILL_TOTAL
        c.border = BORDER; c.alignment = RIGHT
        c.number_format = "#,##0"

        for i in range(4, 9):
            c = ws.cell(row=r, column=start_col + i)
            c.fill = FILL_TOTAL; c.border = BORDER

    last_row = start_row + per_col + 1
    ws.cell(row=last_row + 1, column=1, value="GRAND TOTAL")
    ws.cell(row=last_row + 1, column=2, value=grand_items)
    c = ws.cell(row=last_row + 1, column=3, value=grand_total)
    c.number_format = "#,##0"
    for j in range(1, 10):
        cc = ws.cell(row=last_row + 1, column=j)
        cc.font = FONT_IDX_TOTAL
        cc.fill = FILL_TOTAL
        cc.border = BORDER
        cc.alignment = CENTER if j in (3, 5, 6, 7, 8, 9) else (LEFT if j in (1, 2) else RIGHT)
    ws.row_dimensions[last_row + 1].height = 17

    ws.freeze_panes = "A3"

    ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = 0.35
    ws.page_margins.right = 0.35
    ws.page_margins.top = 0.4
    ws.page_margins.bottom = 0.4
    ws.print_options.horizontalCentered = True
    ws.print_area = f"A1:R{last_row + 1}"


def write_block(ws, start_row, referrer, df, period_text, serial=""):
    r = start_row

    ws.cell(row=r, column=1, value=referrer)
    ws.cell(row=r, column=1).font = FONT_REF
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws.cell(row=r, column=7, value="Thanks & Regards")
    ws.cell(row=r, column=7).font = FONT_THANKS
    ws.cell(row=r, column=7).alignment = RIGHT
    ws.merge_cells(start_row=r, start_column=7, end_row=r, end_column=9)
    for c in range(1, 10):
        ws.cell(row=r, column=c).fill = FILL_REF
        ws.cell(row=r, column=c).border = BORDER
    ws.row_dimensions[r].height = 14
    r += 1

    period_display = f"{serial}. {period_text}" if serial != "" else period_text
    ws.cell(row=r, column=1, value=period_display)
    ws.cell(row=r, column=1).font = FONT_PERIOD
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=9)
    ws.row_dimensions[r].height = 12
    r += 1

    header_row = r
    for i, h in enumerate(HEADERS, 1):
        c = ws.cell(row=r, column=i, value=h)
        c.font = FONT_HEADER
        c.fill = FILL_HEADER
        c.alignment = CENTER
        c.border = BORDER
    ws.row_dimensions[r].height = 14
    r += 1

    for i, (_, row) in enumerate(df.iterrows(), 1):
        amb = row["Ambulance"]
        amb_disp = amb if amb else ""
        test_name = str(row["TestName"])
        test_font = FONT_BODY_SM if len(test_name) > LONG_TEST_CHARS else FONT_BODY

        rate_val = row["Rate"]  # signed value (may be negative)

        vals = [
            i,
            row["BillDate"],
            row["PatientName"],
            test_name,
            row["PatientRate"],
            amb_disp,
            row["DiscPercent"],
            row["CutRate"],
            rate_val,
        ]
        for j, v in enumerate(vals, 1):
            c = ws.cell(row=r, column=j, value=v)
            c.border = BORDER
            if j == 4:
                c.font = test_font
            elif j == 9 and isinstance(v, (int, float)) and v < 0:
                # Highlight negative commission rows in red bold
                c.font = FONT_NEG
            else:
                c.font = FONT_BODY
            c.alignment = (
                CENTER if j in (1, 2, 6)
                else RIGHT if j in (5, 7, 8, 9)
                else LEFT
            )
            if j in (5, 6, 7, 8, 9):
                c.number_format = "#,##0"
        r += 1

    # Total row uses EFFECTIVE rate (negatives treated as zero)
    ws.cell(row=r, column=1, value="Total")
    ws.cell(row=r, column=9, value=float(df["EffectiveRate"].sum()))
    for j in range(1, 10):
        c = ws.cell(row=r, column=j)
        c.font = FONT_TOTAL
        c.fill = FILL_TOTAL
        c.border = BORDER
        c.alignment = CENTER if j == 1 else RIGHT
        if j == 9:
            c.number_format = "#,##0"
    r += 1

    ws.cell(row=r, column=1, value="Thanks & Regards")
    ws.cell(row=r, column=1).font = FONT_THANKS
    r += 1

    return r, header_row


def _setup_statement_sheet(ws, single_block_sheet=False):
    for i, w in enumerate(COL_WIDTHS, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize   = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth  = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True
    ws.page_margins.left   = 0.3
    ws.page_margins.right  = 0.3
    ws.page_margins.top    = 0.4
    ws.page_margins.bottom = 0.4

    if single_block_sheet:
        ws.print_title_rows = "1:3"


def _build_workbook(chosen_groups, period_text, pack_multiple_per_page=True):
    """
    Core builder used by BOTH the full report and the filtered report.
    """
    packed = pack_referrers(chosen_groups)
    serial_map = {name: i + 1 for i, (name, _) in enumerate(chosen_groups)}

    wb = Workbook()
    wb.remove(wb.active)
    idx = wb.create_sheet("Index")
    sheet_map = {}

    for sn, group in packed:
        ws = wb.create_sheet(sn)
        _setup_statement_sheet(ws, single_block_sheet=(len(group) == 1))

        if pack_multiple_per_page:
            ws.page_setup.fitToHeight = 1
            if len(group) > 1:
                ws.print_title_rows = None

        row = 1
        for idx_in_group, (referrer, g) in enumerate(group):
            if not pack_multiple_per_page and idx_in_group > 0:
                ws.row_breaks.append(Break(id=row - 1))

            row, hr = write_block(
                ws, row, referrer, g, period_text,
                serial=serial_map.get(referrer, ""),
            )
            sheet_map[referrer] = (sn, hr - 2)

    write_index(idx, chosen_groups, sheet_map, period_text, serial_map)
    return wb


def build_workbook(df, ref_groups, packed, period_text):
    """Full combined report — uses identical packing to the filtered report."""
    return _build_workbook(ref_groups, period_text, pack_multiple_per_page=True)


def build_workbook_for_selection(df, ref_groups, period_text, selected_names=None):
    """Filtered report — identical packing to the full report."""
    if selected_names is None:
        chosen = ref_groups
    else:
        sel = set(selected_names)
        chosen = [(n, g) for n, g in ref_groups if n in sel]

    if not chosen:
        raise ValueError("No referrers selected.")

    return _build_workbook(chosen, period_text, pack_multiple_per_page=True)


def build_individual_workbook(referrer, df_one, period_text, serial=""):
    wb = Workbook()
    ws = wb.active
    safe_name = re.sub(r"[\[\]:*?/\\]", "-", str(referrer))[:31]
    ws.title = safe_name or "Statement"

    _setup_statement_sheet(ws, single_block_sheet=True)
    write_block(ws, 1, referrer, df_one, period_text, serial=serial)
    return wb


# ============================================================
#                     STREAMLIT UI
# ============================================================

st.set_page_config(page_title="Commission Report Builder",
                   page_icon="📊", layout="centered")

st.title("📊 Commission Report Builder")
st.caption("Load your flat Excel file (.xls / .xlsx / HTML-exported .xls) "
           "from an upload or a Google Drive / Sheets link.")

if "raw_bytes"   not in st.session_state: st.session_state.raw_bytes   = None
if "source_name" not in st.session_state: st.session_state.source_name = "source.xls"
if "report_buf"  not in st.session_state: st.session_state.report_buf  = None
if "summary"     not in st.session_state: st.session_state.summary     = None
if "df_cache"    not in st.session_state: st.session_state.df_cache    = None
if "selected_referrers" not in st.session_state:
    st.session_state["selected_referrers"] = set()
if "selection_buf" not in st.session_state:
    st.session_state.selection_buf = None

if "period_text_input" not in st.session_state:
    st.session_state["period_text_input"] = default_period_text()

if st.session_state.pop("_reset_period_pending", False):
    st.session_state["period_text_input"] = DEFAULT_PERIOD
    st.rerun()

st.text_input("Report period", key="period_text_input")

st.subheader("Option 1 — Upload")
uploaded = st.file_uploader("Choose your Excel file",
                            type=["xls", "xlsx", "html", "htm"],
                            key="file_uploader_widget")
if uploaded is not None:
    new_bytes = uploaded.read()
    if new_bytes != st.session_state.raw_bytes:
        st.session_state.raw_bytes   = new_bytes
        st.session_state.source_name = uploaded.name
        st.session_state.report_buf  = None
        st.session_state.df_cache    = None
        st.session_state.selection_buf = None
        st.session_state["selected_referrers"] = set()
        st.session_state["_reset_period_pending"] = True
        st.session_state.pop("_referrer_dataset_id", None)

st.subheader("Option 2 — Google Drive / Sheets link")
st.caption("Share the file as 'Anyone with the link', then paste the link here.")
drive_input = st.text_input("Drive / Sheets link or file ID", value="",
                            key="drive_link_input")

if st.button("Fetch from Drive", key="fetch_drive_btn"):
    if not drive_input.strip():
        st.error("Paste a link first.")
    else:
        with st.spinner("Downloading from Google…"):
            try:
                st.session_state.raw_bytes   = fetch_from_gdrive(drive_input)
                st.session_state.source_name = "drive_file.xls"
                st.session_state.report_buf  = None
                st.session_state.df_cache    = None
                st.session_state.selection_buf = None
                st.session_state["selected_referrers"] = set()
                st.session_state["_reset_period_pending"] = True
                st.session_state.pop("_referrer_dataset_id", None)
                st.success("File fetched successfully.")
            except Exception as e:
                st.error(f"Drive fetch failed: {e}")

if st.session_state.raw_bytes is not None:
    st.info(f"Loaded file: {st.session_state.source_name} "
            f"({len(st.session_state.raw_bytes):,} bytes)")
    if st.button("Generate Report", type="primary", key="generate_report_btn", on_click=update_period_from_data):
        with st.spinner("Building report…"):
            try:
                raw_bytes = st.session_state.raw_bytes
                df = load_source(raw_bytes, st.session_state.source_name)
            except Exception as e:
                st.error(f"Could not read file: {e}")
                st.stop()

            if df.empty:
                st.warning("No rows found after cleaning. Check your file.")
                st.stop()

            period_text = st.session_state.get("period_text_input") or default_period_text()

            ref_groups = sorted(
                df.groupby("ReferBy", sort=False),
                key=lambda x: x[1]["EffectiveRate"].sum(),
                reverse=True,
            )
            packed = pack_referrers(ref_groups)

            packed_names = {n for _, group in packed for n, _ in group}
            expected = {n for n, _ in ref_groups}
            if packed_names != expected:
                st.error("Internal error: some referrers were dropped during packing.")
                st.stop()

            wb = build_workbook(df, ref_groups, packed, period_text)
            buf = io.BytesIO()
            wb.save(buf)
            buf.seek(0)

            computed_total = float(df["EffectiveRate"].sum())
            signed_total = float(df["Rate"].sum())
            neg_count = int((df["Rate"] < 0).sum())

            # Anomaly detection: flag rows where the source Rate matches
            # neither the new rule (no ambulance deduction) nor the legacy
            # rule (ambulance deducted when exactly 100).
            anomalies = []
            if "_orig_file_rate" in df.columns:
                df_audit = df.copy()

                amb_comp = df_audit["Ambulance"].apply(
                    lambda a: 100.0 if a == 100 else 0.0
                )
                legacy_rate = (
                    df_audit["CutRate"] - df_audit["DiscPercent"] - amb_comp
                ).clip(lower=0)
                new_rate = df_audit["Rate"]
                orig = df_audit["_orig_file_rate"]

                diff_new = (orig - new_rate).abs() > 0.01
                diff_legacy = (orig - legacy_rate).abs() > 0.01
                diff_mask = diff_new & diff_legacy

                if diff_mask.any():
                    anomaly_df = df_audit[diff_mask].copy()
                    anomaly_df = anomaly_df.rename(columns={
                        "_orig_file_rate": "File_Rate",
                        "Rate": "App_Rate",
                        "ReferBy": "Referrer"
                    })
                    anomalies = anomaly_df[
                        ["Referrer", "BillDate", "PatientName", "TestName",
                         "CutRate", "DiscPercent", "File_Rate", "App_Rate"]
                    ].to_dict("records")

                df = df.drop(columns=["_orig_file_rate"])

            st.session_state.report_buf = buf.getvalue()
            st.session_state.df_cache   = df
            st.session_state.selection_buf = None
            st.session_state["selected_referrers"] = set()
            st.session_state.summary = {
                "rows": int(len(df)),
                "referrers": int(df["ReferBy"].nunique()),
                "total_rate": computed_total,
                "signed_total": signed_total,
                "neg_count": neg_count,
                "period": period_text,
                "anomalies": anomalies,
                "top": [
                    (n, len(g), float(g["EffectiveRate"].sum()))
                    for n, g in ref_groups[:15]
                ],
            }
            st.session_state.pop("_referrer_dataset_id", None)

if st.session_state.report_buf is not None:
    s = st.session_state.summary
    st.success(f"✅ Loaded **{s['rows']}** rows across **{s['referrers']}** referrers "
               f"— period **{s.get('period', st.session_state.get('period_text_input', ''))}**.")
    st.metric("Computed total Rate (₹) — negatives treated as zero", f"{s['total_rate']:,.0f}")

    if s.get("neg_count", 0) > 0:
        st.warning(
            f"⚠️ **{s['neg_count']}** line item(s) have a negative commission "
            f"(Discount > Percent Cut). They are shown as negative values on "
            f"the statement, but they are **not deducted** from the totals. "
            f"Signed sum (for reference only) = ₹{s['signed_total']:,.0f}."
        )

    if s.get("anomalies"):
        st.error(f"⚠️ **Calculation Anomaly Detected!** The app found "
                 f"**{len(s['anomalies'])}** rows where the source file's "
                 f"Rate does not match the expected commission (it matches "
                 f"neither the old nor the new ambulance rule).")
        with st.expander("🔍 View Anomaly Rows", expanded=True):
            st.dataframe(pd.DataFrame(s["anomalies"]),
                         use_container_width=True, hide_index=True)

    st.download_button(
        label="⬇️ Download combined report (.xlsx) — all referrers",
        data=st.session_state.report_buf,
        file_name="Commission_Report_Output.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="download_combined_report",
    )

    with st.expander("Preview referrers (top 15 by total Rate)"):
        preview = pd.DataFrame({
            "Referrer": [r for r, _, _ in s["top"]],
            "Line Items": [n for _, n, _ in s["top"]],
            "Total Rate (₹)": [f"{t:,.0f}" for _, _, t in s["top"]],
        })
        st.dataframe(preview, hide_index=True, use_container_width=True)

# ---------------- tick-box referrer selection → filtered print workbook ----------------
if st.session_state.df_cache is not None:
    st.divider()
    st.subheader("🖨️ Build a print-ready report for selected referrers")
    st.caption(
        "Tick the referrers you want in the printed output. A new workbook is "
        "built containing ONLY those referrers. Excel will automatically fit "
        "up to 8 single-line statements (or fewer larger ones) on a single page."
    )

    df_all = st.session_state.df_cache
    all_referrers = sorted(df_all["ReferBy"].unique().tolist())

    sel_query = st.text_input(
        "Filter referrer list (optional)",
        key="sel_filter_query",
    ).strip().upper()

    visible = [r for r in all_referrers if sel_query in r] if sel_query else all_referrers

    col_a, col_b = st.columns(2)
    with col_a:
        if st.button("Select all visible", key="sel_all_btn"):
            st.session_state["selected_referrers"].update(visible)
            st.rerun()
    with col_b:
        if st.button("Clear all selection", key="sel_clear_btn"):
            st.session_state["selected_referrers"] = set()
            st.session_state.selection_buf = None
            st.rerun()

    ref_stats = (
        df_all.groupby("ReferBy")
              .agg(Lines=("EffectiveRate", "size"),
                   Total=("EffectiveRate", "sum"))
              .reset_index()
    )
    stats_map = {
        row["ReferBy"]: (int(row["Lines"]), float(row["Total"]))
        for _, row in ref_stats.iterrows()
    }

    st.write(f"**Select referrers** ({len(visible)} shown, "
             f"{len(st.session_state['selected_referrers'])} ticked)")
    with st.container(height=320):
        for r in visible:
            n_lines, total = stats_map.get(r, (0, 0.0))
            checked = r in st.session_state["selected_referrers"]
            label = f"{r}  —  {n_lines} lines, ₹{total:,.0f}"
            if st.checkbox(label, value=checked, key=f"sel_cb_{r}"):
                st.session_state["selected_referrers"].add(r)
            else:
                st.session_state["selected_referrers"].discard(r)

    selected = [r for r in all_referrers if r in st.session_state["selected_referrers"]]

    if not selected:
        st.info("Tick at least one referrer to build a filtered report.")
    else:
        sel_total = sum(stats_map[r][1] for r in selected if r in stats_map)
        st.success(
            f"✅ **{len(selected)}** referrer(s) selected — "
            f"combined Rate **₹{sel_total:,.0f}**."
        )

        if st.button("Build filtered report", type="primary", key="build_filtered_btn"):
            with st.spinner("Building filtered workbook…"):
                try:
                    ref_groups_all = sorted(
                        df_all.groupby("ReferBy", sort=False),
                        key=lambda x: x[1]["EffectiveRate"].sum(),
                        reverse=True,
                    )
                    period_text = (
                        st.session_state.get("period_text_input")
                        or default_period_text()
                    )
                    wb_sel = build_workbook_for_selection(
                        df_all, ref_groups_all, period_text,
                        selected_names=selected,
                    )
                    buf_sel = io.BytesIO()
                    wb_sel.save(buf_sel)
                    buf_sel.seek(0)
                    st.session_state.selection_buf = buf_sel.getvalue()
                    st.session_state["_selection_names"] = selected
                except Exception as e:
                    st.error(f"Could not build filtered report: {e}")

        if st.session_state.selection_buf is not None:
            st.download_button(
                label="⬇️ Download filtered report (.xlsx) — selected referrers only",
                data=st.session_state.selection_buf,
                file_name="Commission_Report_Selected.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="download_filtered_report",
            )

# ---------------- individual referrer download ----------------
if st.session_state.df_cache is not None:
    st.divider()
    st.subheader("Individual Referrer Statement")
    st.caption("Pick a referrer to download a single-sheet XLSX containing only "
               "that referrer's statement, in the same layout as the combined report.")

    df = st.session_state.df_cache
    referrer_list = sorted(df["ReferBy"].unique().tolist())

    if not referrer_list:
        st.warning("No referrers available in the loaded data.")
    else:
        dataset_id = (
            st.session_state.get("source_name", ""),
            int(len(df)),
        )

        if st.session_state.get("_referrer_dataset_id") != dataset_id:
            st.session_state.pop("referrer_pick", None)
            st.session_state.pop("referrer_search_query", None)
            st.session_state["_referrer_dataset_id"] = dataset_id

        query = st.text_input(
            "Search referrer (optional)",
            key="referrer_search_query",
        ).strip().upper()

        filtered = [r for r in referrer_list if query in r] if query else referrer_list

        if not filtered:
            st.warning("No referrer matches your search.")
        else:
            current = st.session_state.get("referrer_pick")
            idx = filtered.index(current) if current in filtered else 0

            selected_ref = st.selectbox(
                "Select referrer",
                options=filtered,
                index=idx,
                key="referrer_pick",
            )

            if selected_ref:
                df_one = df[df["ReferBy"] == selected_ref].reset_index(drop=True)

                if df_one.empty:
                    st.warning(f"No rows found for {selected_ref}.")
                else:
                    amb_rows  = int((df_one["Ambulance"] > 0).sum())
                    amb_total = float(df_one["Ambulance"].sum())
                    neg_cnt   = int((df_one["Rate"] < 0).sum())

                    col1, col2, col3, col4 = st.columns(4)
                    with col1:
                        st.metric("Line items", f"{len(df_one):,}")
                    with col2:
                        st.metric("Total Rate (₹)",
                                  f"{df_one['EffectiveRate'].sum():,.0f}")
                    with col3:
                        st.metric("Ambulance rows", f"{amb_rows:,}")
                    with col4:
                        st.metric("Negative lines", f"{neg_cnt:,}")

                    if neg_cnt > 0:
                        st.caption(
                            f"⚠️ {neg_cnt} line(s) have negative commission "
                            f"(shown as negative, not deducted from total). "
                            f"Signed sum = ₹{df_one['Rate'].sum():,.0f}."
                        )

                    with st.expander("Preview rows"):
                        st.dataframe(
                            df_one[["BillDate", "PatientName", "TestName",
                                    "PatientRate", "Ambulance",
                                    "DiscPercent", "CutRate", "Rate"]],
                            hide_index=True,
                            use_container_width=True,
                        )

                    _sorted_all = sorted(
                        df.groupby("ReferBy", sort=False),
                        key=lambda x: x[1]["EffectiveRate"].sum(),
                        reverse=True,
                    )
                    _serial = next(
                        (i + 1 for i, (n, _) in enumerate(_sorted_all) if n == selected_ref),
                        "",
                    )
                    wb_one = build_individual_workbook(
                        selected_ref,
                        df_one,
                        period_from_dates(df["BillDate"])
                        or st.session_state.get("period_text_input", default_period_text()),
                        serial=_serial,
                    )
                    buf_one = io.BytesIO()
                    wb_one.save(buf_one)
                    buf_one.seek(0)

                    safe_fname = re.sub(r"[^A-Za-z0-9._-]", "_", selected_ref)[:60]
                    st.download_button(
                        label=f"⬇️ Download statement for {selected_ref} (.xlsx)",
                        data=buf_one.getvalue(),
                        file_name=f"{safe_fname}_Commission_Statement.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key=f"download_individual_{safe_fname}",
                    )

if st.session_state.df_cache is not None:
    st.divider()
    with st.expander("🚑 Ambulance Audit — verify what's in the source file",
                     expanded=False):
        df_amb = st.session_state.df_cache

        st.write("**Ambulance column sanity check**")
        st.write("Columns found:", list(df_amb.columns))
        st.write("Ambulance dtype:", str(df_amb["Ambulance"].dtype))
        st.write("Unique ambulance values (up to 30):",
                 sorted(df_amb["Ambulance"].unique().tolist())[:30])
        st.write("Value counts:",
                 df_amb["Ambulance"].value_counts().to_dict())

        amb_df = df_amb[df_amb["Ambulance"] > 0]
        st.write(f"**Total rows with Ambulance > 0: {len(amb_df)}**")

        if amb_df.empty:
            st.warning("No rows have a non-zero Ambulance value. "
                       "If you expect ambulance charges, the column may not "
                       "be parsing correctly — compare the columns listed above "
                       "against your source file.")
        else:
            st.write("**Referrers with at least one ambulance charge:**")
            per_ref = (
                amb_df.groupby("ReferBy")
                      .agg(Ambulance_Rows=("Ambulance", "size"),
                           Total_Ambulance=("Ambulance", "sum"))
                      .sort_values("Total_Ambulance", ascending=False)
                      .reset_index()
                      .rename(columns={"ReferBy": "Referrer"})
            )
            st.dataframe(per_ref, use_container_width=True, hide_index=True)

            st.write("**Every ambulance row in the file:**")
            show_cols = [c for c in
                         ["RefNo", "PatientName", "ReferBy", "BillDate",
                          "TestName", "Ambulance"]
                         if c in amb_df.columns]
            st.dataframe(
                amb_df[show_cols].reset_index(drop=True),
                use_container_width=True,
                hide_index=True,
            )

# ---------------- negative commission audit ----------------
if st.session_state.df_cache is not None:
    st.divider()
    with st.expander("🔻 Negative Commission Audit — rows where Discount > Percent Cut",
                     expanded=False):
        df_neg = st.session_state.df_cache
        neg_df = df_neg[df_neg["Rate"] < 0]

        st.write(f"**Total negative-commission rows: {len(neg_df)}**")
        if neg_df.empty:
            st.info("No rows have a negative commission.")
        else:
            st.write(
                "These rows are shown with a **negative Rate** on the statement "
                "and are **excluded from totals** (treated as zero when summing)."
            )
            show_cols = [c for c in
                         ["ReferBy", "BillDate", "PatientName", "TestName",
                          "PatientRate", "Ambulance", "DiscPercent",
                          "CutRate", "Rate"]
                         if c in neg_df.columns]
            st.dataframe(
                neg_df[show_cols].reset_index(drop=True),
                use_container_width=True,
                hide_index=True,
            )
            st.write(
                "**Per-referrer impact of negative rows:**"
            )
            neg_summary = (
                neg_df.groupby("ReferBy")
                       .agg(Negative_Rows=("Rate", "size"),
                            Signed_Negative_Total=("Rate", "sum"))
                       .sort_values("Signed_Negative_Total")
                       .reset_index()
                       .rename(columns={"ReferBy": "Referrer"})
            )
            st.dataframe(neg_summary, use_container_width=True, hide_index=True)

st.divider()
st.caption(
    "Rate = Percent Cut − Discount (signed; may be negative). "
    "Negative rates are displayed as-is but are **treated as zero** in all "
    "totals (statement Total, Index Rate, Grand Total, and referrer totals). "
    "Ambulance charges are shown for reference only and are NOT deducted "
    "from the referrer's commission."
)
