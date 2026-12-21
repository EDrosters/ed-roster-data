"""
refresh_roster.py

Runs in GitHub Actions on a schedule. Steps:
  1. Uses the stored refresh token to get a fresh Microsoft Graph access token
     (and stores the NEW refresh token back into GitHub Secrets, since Microsoft
     rotates them on every use).
  2. Downloads the roster Excel file from OneDrive (found by filename search,
     so it keeps working even if the file moves folders).
  3. Runs the same parsing logic we built and tested locally to produce
     roster_data.json (the Today + Tomorrow view).
  4. Extracts the ED Staffboard worksheet into ed_staffboard.json for its GitHub Pages view.
  5. Publishes the roster JSON feeds for the GitHub Pages views.

Two different things both look like "c" - keep them apart:
  * ERIC column = Excel column C (header "ERIC") on the REGISTRAR term sheets
    ("Reg T..." tabs) ONLY. y = ERIC-capable, blank = not. It is NOT "on call",
    and it is never read from the consultant tabs (find_eric_column() is only
    ever called from extract_registrar_term()).
  * The trailing "c" on CONSULTANT allocation codes (d1c, d2c, e1c ...) means
    ON CALL. It has nothing to do with ERIC or with column C.
"""

import os, re, sys, json, base64, traceback, tempfile
from io import BytesIO
from datetime import datetime, date, timedelta
from zoneinfo import ZoneInfo

import requests
import openpyxl
from openpyxl.utils import get_column_letter

# ============================================================
# CONFIG - filled in from GitHub Secrets / environment
# ============================================================
CLIENT_ID = os.environ["MS_CLIENT_ID"]
REFRESH_TOKEN = os.environ["MS_REFRESH_TOKEN"]
GH_PAT = os.environ.get("GH_PAT")                     # needed to rotate the refresh token secret
GH_REPOSITORY = os.environ.get("GITHUB_REPOSITORY")   # auto-set by Actions, e.g. "user/ed-roster-data"

ROSTER_FILENAME_SEARCH = os.environ.get("ROSTER_FILENAME", "Master Roster")

MELBOURNE_TZ = ZoneInfo("Australia/Melbourne")

def local_today():
    """Melbourne's current calendar date - NOT the server's UTC date.
    GitHub Actions runners run on UTC, and Melbourne is 10-11 hours ahead,
    so using the server's own date.today() would show yesterday's roster
    for several hours every morning."""
    return datetime.now(MELBOURNE_TZ).date()

TODAY = local_today().isoformat()
TOMORROW = (local_today() + timedelta(days=1)).isoformat()

# ============================================================
# STEP 1 - Refresh the access token (and rotate the stored secret)
# ============================================================

def get_access_token():
    resp = requests.post(
        "https://login.microsoftonline.com/consumers/oauth2/v2.0/token",
        data={
            "client_id": CLIENT_ID,
            "grant_type": "refresh_token",
            "refresh_token": REFRESH_TOKEN,
            "scope": "Files.Read offline_access",
        },
    )
    resp.raise_for_status()
    payload = resp.json()
    new_refresh_token = payload.get("refresh_token")
    if new_refresh_token and new_refresh_token != REFRESH_TOKEN:
        update_github_secret("MS_REFRESH_TOKEN", new_refresh_token)
    return payload["access_token"]


def update_github_secret(name, value):
    """Encrypts and stores a new value for a repo secret via the GitHub API."""
    if not GH_PAT or not GH_REPOSITORY:
        print("::warning::No GH_PAT set - cannot rotate refresh token. "
              "The stored MS_REFRESH_TOKEN may go stale.")
        return
    try:
        from nacl import encoding, public
    except ImportError:
        print("::warning::PyNaCl not installed - cannot rotate refresh token.")
        return

    headers = {"Authorization": f"Bearer {GH_PAT}", "Accept": "application/vnd.github+json"}
    key_resp = requests.get(
        f"https://api.github.com/repos/{GH_REPOSITORY}/actions/secrets/public-key",
        headers=headers,
    )
    key_resp.raise_for_status()
    key_data = key_resp.json()

    public_key = public.PublicKey(key_data["key"].encode("utf-8"), encoding.Base64Encoder())
    sealed_box = public.SealedBox(public_key)
    encrypted = sealed_box.encrypt(value.encode("utf-8"))
    encrypted_b64 = base64.b64encode(encrypted).decode("utf-8")

    put_resp = requests.put(
        f"https://api.github.com/repos/{GH_REPOSITORY}/actions/secrets/{name}",
        headers=headers,
        json={"encrypted_value": encrypted_b64, "key_id": key_data["key_id"]},
    )
    put_resp.raise_for_status()
    print(f"Rotated secret {name} successfully.")


# ============================================================
# STEP 2 - Download the roster file from OneDrive
# ============================================================

def download_roster(access_token):
    headers = {"Authorization": f"Bearer {access_token}"}
    search_resp = requests.get(
        f"https://graph.microsoft.com/v1.0/me/drive/root/search(q='{ROSTER_FILENAME_SEARCH}')",
        headers=headers,
    )
    search_resp.raise_for_status()
    items = search_resp.json().get("value", [])
    xlsx_items = [i for i in items if i["name"].lower().endswith(".xlsx")]
    if not xlsx_items:
        raise RuntimeError(f"No .xlsx file found matching '{ROSTER_FILENAME_SEARCH}'")
    item = xlsx_items[0]
    print(f"Found roster file: {item['name']} (id={item['id']})")

    content_resp = requests.get(
        f"https://graph.microsoft.com/v1.0/me/drive/items/{item['id']}/content",
        headers=headers,
    )
    content_resp.raise_for_status()
    return BytesIO(content_resp.content)


# ============================================================
# STEP 3 - Parsing logic (consultant / registrar / JMO / NP / AMP tabs)
# ============================================================

DATE_TAB_RE = re.compile(r"^[0-9.\-]+$")
THEME_COLORS = ['FFFFFF', '000000', 'EEECE1', '1F497D', '4F81BD', 'C0504D', '9BBB59', '8064A2', '4BACC6', 'F79646']

def apply_tint(hexcol, tint):
    r = int(hexcol[0:2], 16); g = int(hexcol[2:4], 16); b = int(hexcol[4:6], 16)
    if tint < 0:
        r *= (1 + tint); g *= (1 + tint); b *= (1 + tint)
    elif tint > 0:
        r = r + (255 - r) * tint
        g = g + (255 - g) * tint
        b = b + (255 - b) * tint
    return '%02X%02X%02X' % (round(max(0, min(255, r))), round(max(0, min(255, g))), round(max(0, min(255, b))))

def soften(hexcol, amount=0.55):
    r = int(hexcol[0:2], 16); g = int(hexcol[2:4], 16); b = int(hexcol[4:6], 16)
    r = r + (255 - r) * amount
    g = g + (255 - g) * amount
    b = b + (255 - b) * amount
    return '%02X%02X%02X' % (round(r), round(g), round(b))

def resolve_fill(cell):
    fill = cell.fill
    if not fill or fill.patternType != "solid":
        return None
    fg = fill.fgColor
    hexcol = None
    if fg.type == "rgb" and fg.rgb and isinstance(fg.rgb, str) and len(fg.rgb) == 8:
        if fg.rgb[:2] != "00":
            hexcol = fg.rgb[2:]
    elif fg.type == "theme":
        try:
            base = THEME_COLORS[fg.theme]
            hexcol = apply_tint(base, fg.tint or 0)
        except Exception:
            hexcol = None
    if not hexcol:
        return None
    r = int(hexcol[0:2], 16) / 255; g = int(hexcol[2:4], 16) / 255; b = int(hexcol[4:6], 16) / 255
    lum = 0.2126 * r + 0.7152 * g + 0.0722 * b
    if lum > 0.96:
        return None
    return soften(hexcol)
METRIC_LABELS = {
    "facem total", "registrars", "jmos rostered", "jmos minimum",
    "director on call", "funded", "reg sick call",
}
METRIC_KEY_MAP = {
    "facem total": "facem", "registrars": "reg",
    "jmos rostered": "jmo", "director on call": "oncall",
}
REG_TAB_RE = re.compile(r"^\s*(?:Reg(?:istrar)?\s*)?T(?:erm)?\s*(\d+)\s*(20\d{2})\b.*$", re.IGNORECASE)

def term_label_from_tab(tab_name):
    m = REG_TAB_RE.match(tab_name.strip())
    if not m:
        return None
    term_num, year = m.group(1), m.group(2)
    return f"Term {term_num}, {year}"

def norm(s):
    return re.sub(r"\s+", " ", str(s)).strip().lower()

def fmt_code(v):
    if v is None:
        return ""
    if isinstance(v, str) and v.strip() in ("", "\xa0"):
        return ""
    return str(v).strip()

def find_date_anchor(ws, max_row=6, max_col=8):
    for r in range(1, max_row):
        for c in range(2, max_col):
            v = ws.cell(row=r, column=c).value
            if isinstance(v, date):
                return r, c
    return None, None


def report_recoverable_error(label, message=None, exc=None):
    """Emit a red GitHub Actions annotation but deliberately keep processing."""
    details = []
    if message:
        details.append(str(message))
    own_file = os.path.abspath(__file__)
    if exc is not None:
        tb = traceback.extract_tb(exc.__traceback__)
        own_frames = [frame for frame in tb if os.path.abspath(frame.filename) == own_file]
        frame = own_frames[-1] if own_frames else (tb[-1] if tb else None)
        where = (f"{os.path.basename(frame.filename)} line {frame.lineno} in {frame.name}"
                 if frame else "line unknown")
        details.append(f"{type(exc).__name__}: {exc} ({where})")
    else:
        # Include the script line for recoverable diagnostics such as an invalid
        # date row, where there is no Python exception traceback to inspect.
        stack = traceback.extract_stack()[:-1]
        own_frames = [frame for frame in stack if os.path.abspath(frame.filename) == own_file]
        frame = own_frames[-1] if own_frames else None
        if frame:
            details.append(f"({os.path.basename(frame.filename)} line {frame.lineno} in {frame.name})")
    detail = "; ".join(details) or "Unspecified parsing problem."
    # Escape workflow-command control characters so cell text cannot corrupt annotations.
    detail = detail.replace("%", "%25").replace("\r", "%0D").replace("\n", "%0A")
    safe_label = str(label).replace("%", "%25").replace("\r", " ").replace("\n", " ")
    print(f"::error title=Roster refresh - {safe_label}::{detail}")

def find_last_date_col(ws, date_row, start_col, limit=270):
    last = start_col
    for c in range(start_col, limit):
        v = ws.cell(row=date_row, column=c).value
        if isinstance(v, date):
            last = c
    return last


def find_sheet(wb, wanted, required=False):
    """Find a tab tolerant of case/spacing/suffix changes (e.g. 'JMO' -> 'JMO 2026').
    If it can't be found: raise KeyError (required=True) or return None."""
    key = re.sub(r"\s+", "", wanted).lower()
    names = wb.sheetnames
    for n in names:
        if re.sub(r"\s+", "", n).lower() == key:
            return wb[n]
    for n in names:
        if re.sub(r"\s+", "", n).lower().startswith(key):
            print(f"  NOTE: tab '{wanted}' not found exactly; using '{n}'")
            return wb[n]
    for n in names:
        if key in re.sub(r"\s+", "", n).lower():
            print(f"  NOTE: tab '{wanted}' not found exactly; using '{n}'")
            return wb[n]
    print(f"  WARNING: no tab matching '{wanted}'. Tabs in workbook: {names}")
    if required:
        raise KeyError(f"Worksheet {wanted} does not exist. Tabs: {names}")
    return None


def find_amp_sheet(wb):
    """Find AMP tabs with tolerant naming; prefer the current-year tab, otherwise latest."""
    cands = []
    for n in wb.sheetnames:
        # Accept e.g. 'AMP 2026', 'AMP Roster 2026', '2026 AMP', or
        # 'AMP - Musculoskeletal Physiotherapy - 2026'.
        if not re.search(r"\bAMP\b", n, re.I):
            continue
        years = re.findall(r"(?<!\d)(20\d{2})(?!\d)", n)
        if years:
            cands.append((int(years[-1]), n))
    if not cands:
        # As a fallback, accept an unyear-numbered AMP tab only when there is
        # exactly one such candidate; ambiguity should not select a random tab.
        unyearned = [n for n in wb.sheetnames if re.search(r"\bAMP\b", n, re.I)]
        if len(unyearned) == 1:
            print(f"::warning::AMP tab {unyearned[0]!r} has no year in its name; using it as the only AMP candidate.")
            return wb[unyearned[0]]
        raise KeyError(f"No AMP tab with a year in its name found. Tabs: {wb.sheetnames}")
    this_year = local_today().year
    current = [item for item in cands if item[0] == this_year]
    year, name = current[0] if current else max(cands)
    if name != f"AMP {year}":
        print(f"  NOTE: using AMP tab '{name}' (year {year})")
    return wb[name]


def build_weekday_base(wb):
    weekday_base = {}
    data_ws = find_sheet(wb, "Data")
    if data_ws is None:
        return weekday_base
    for r in range(2, 9):
        wd = data_ws.cell(row=r, column=1).value
        day_base = data_ws.cell(row=r, column=2).value
        eve_base = data_ws.cell(row=r, column=3).value
        if wd:
            weekday_base[str(wd).strip()] = (day_base or 0) + (eve_base or 0)
    return weekday_base

def to_num(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def parse_eft(value, registrar_name="", tab_name=""):
    """Return EFT as a number. TBC/blank/non-numeric values count as 0 EFT.

    Unrecognised text is treated safely as zero and logged, rather than being
    allowed to break sorting or JSON serialization. Numeric text remains valid.
    """
    if value is None or norm(value) in ("", "tbc"):
        return 0
    number = to_num(value)
    if number is not None:
        return int(number) if number.is_integer() else number
    context = " / ".join(part for part in (tab_name, registrar_name) if part)
    print(f"::warning::{context}: unrecognised EFT value {value!r}; treating it as 0 EFT.")
    return 0

def facem_status(actual_total, weekday, weekday_base):
    base = weekday_base.get(weekday)
    if actual_total is None or base is None:
        return ""
    diff = actual_total - base
    if diff > 0:
        return "b"
    if diff == 0:
        return "g"
    if diff == -1:
        return "y"
    return "r"


def extract_consultant_tab(ws, name, weekday_base):
    # Date and tab titles can shift as the workbook evolves. Search the first
    # several rows/columns rather than binding discovery to a single fixed title/layout.
    date_row, start_col = find_date_anchor(
        ws, max_row=min(max(ws.max_row + 1, 8), 15), max_col=min(max(ws.max_column + 1, 20), 40)
    )
    if date_row is None:
        return None
    weekday_row = date_row + 1
    last_col = find_last_date_col(ws, date_row, start_col, ws.max_column + 1)

    dates, weekdays = [], []
    for c in range(start_col, last_col + 1):
        dv = ws.cell(row=date_row, column=c).value
        wv = ws.cell(row=weekday_row, column=c).value
        dates.append(dv.strftime("%Y-%m-%d") if isinstance(dv, date) else None)
        weekdays.append(str(wv).strip() if wv else "")

    r = weekday_row + 1
    metrics = {}
    while True:
        b = ws.cell(row=r, column=2).value
        if b is not None and norm(b) in METRIC_LABELS:
            values = [fmt_code(ws.cell(row=r, column=c).value) for c in range(start_col, last_col + 1)]
            metrics[str(b).strip()] = values
            r += 1
            continue
        break

    consultants = []
    current_group = None
    blank_streak = 0
    dse_rows = {}
    while r <= ws.max_row:
        a = ws.cell(row=r, column=1).value
        b = ws.cell(row=r, column=2).value
        if a not in (None, ""):
            current_group = str(a).strip()
        if b in (None, ""):
            blank_streak += 1
            if blank_streak >= 5:
                break
            r += 1
            continue
        if norm(b) in ("d", "s", "e"):
            dse_rows = {}
            for offset in range(3):
                lbl = ws.cell(row=r + offset, column=2).value
                if lbl and norm(lbl) in ("d", "s", "e"):
                    vals = [to_num(ws.cell(row=r + offset, column=c).value) for c in range(start_col, last_col + 1)]
                    dse_rows[norm(lbl)] = vals
            break
        blank_streak = 0
        try:
            codes = []
            fills = []
            for c in range(start_col, last_col + 1):
                cell = ws.cell(row=r, column=c)
                codes.append(fmt_code(cell.value))
                fills.append(resolve_fill(cell) or "")
            consultants.append({"n": str(b).strip(), "g": current_group or "", "v": "|".join(codes), "f": "|".join(fills)})
        except Exception as exc:
            report_recoverable_error(
                f"Consultant tab {name}, row {r}",
                f"Skipped staff row {r}; other staff rows will still be extracted.",
                exc=exc,
            )
            traceback.print_exc()
        r += 1

    if not consultants:
        return None

    metrics_out = {}
    for label, values in metrics.items():
        key = METRIC_KEY_MAP.get(norm(label))
        if key:
            metrics_out[key] = "|".join(values)

    facem_status_list = []
    d_vals = dse_rows.get("d", [])
    s_vals = dse_rows.get("s", [])
    e_vals = dse_rows.get("e", [])
    for i, wd in enumerate(weekdays):
        d = d_vals[i] if i < len(d_vals) else None
        s = s_vals[i] if i < len(s_vals) else None
        e = e_vals[i] if i < len(e_vals) else None
        parts = [x for x in (d, s, e) if x is not None]
        total = sum(parts) if parts else None
        facem_status_list.append(facem_status(total, wd, weekday_base) if total is not None else "")
    metrics_out["facem_status"] = "|".join(facem_status_list)

    start_date = next((d for d in dates if d), None)
    end_date = next((d for d in reversed(dates) if d), None)
    return {"t": name, "s": start_date, "e": end_date,
            "d": "|".join(d or "" for d in dates), "w": "|".join(weekdays),
            "m": metrics_out, "c": consultants}


CONSULTANT_ALLOCATION_RE = re.compile(r"^[dse][a-z0-9]*c(?:-t)?$", re.IGNORECASE)
CONSULTANT_NON_ROSTER_TAB_RE = re.compile(
    r"^(?:data|public\s*holidays?|jmo(?:\b|\s)|np(?:\b|\s)|nurse practitioner|amp(?:\b|\s)|comments?\b|"
    r"weekly allocations|my roster|registrar|reg\s*t\d)"
    , re.IGNORECASE
)


def is_consultant_allocation_tab(ws):
    """Recognize consultant/SMS roster tabs by their contents, not only their title.

    The sheet must have a date row, names in the usual column B, and at least one
    matching D/S/E on-call allocation such as D1C or E1C in the date columns.
    Known JMO/NP/AMP/registrar/support tabs are excluded to avoid misclassification.
    """
    title = ws.title.strip()
    if REG_TAB_RE.match(title) or CONSULTANT_NON_ROSTER_TAB_RE.match(title):
        return False
    date_row, start_col = find_date_anchor(
        ws, max_row=min(max(ws.max_row + 1, 8), 15), max_col=min(max(ws.max_column + 1, 20), 40)
    )
    if date_row is None:
        return False
    last_col = find_last_date_col(ws, date_row, start_col, ws.max_column + 1)
    if last_col <= start_col:
        return False

    matches = 0
    for r in range(date_row + 2, min(ws.max_row, date_row + 120) + 1):
        person_name = fmt_code(ws.cell(row=r, column=2).value)
        if not person_name or person_name.strip().lower() in {"role/name", "role/code", "week"}:
            continue
        if is_legend_row(person_name) or norm(person_name) in METRIC_LABELS or norm(person_name) in {"d", "s", "e"}:
            continue
        for c in range(start_col, last_col + 1):
            code = fmt_code(ws.cell(row=r, column=c).value).lower()
            if CONSULTANT_ALLOCATION_RE.fullmatch(code):
                matches += 1
                break
        if matches >= 1:
            return True
    return False


def extract_all_consultants(wb):
    weekday_base = build_weekday_base(wb)
    tab_names = []
    for name in wb.sheetnames:
        ws = wb[name]
        if DATE_TAB_RE.match(name.strip()) or is_consultant_allocation_tab(ws):
            tab_names.append(name)
    if not tab_names:
        raise RuntimeError(
            "No consultant/SMS roster tabs were identified. Expected date-named tabs or tabs "
            "with a date row, staff names, and allocation codes such as D1C/E1C."
        )

    periods = []
    skipped = []
    for name in tab_names:
        try:
            result = extract_consultant_tab(wb[name], name, weekday_base)
            if result is None:
                skipped.append(name)
                report_recoverable_error(
                    f"Consultant tab {name}",
                    "Skipped this tab because no valid date row was found; other consultant tabs will still be published."
                )
                continue
            periods.append(result)
            if not DATE_TAB_RE.match(name.strip()):
                print(f"  Consultant/SMS tab accepted by content: {name!r}")
        except Exception as exc:
            skipped.append(name)
            report_recoverable_error(
                f"Consultant tab {name}",
                "Skipped this tab; other consultant tabs will still be published.",
                exc=exc,
            )
            traceback.print_exc()
            continue

    periods.sort(key=lambda p: p["s"] or "")
    if not periods:
        raise RuntimeError(
            "No consultant periods were extracted"
            + (f" (skipped tabs: {', '.join(skipped)})" if skipped else "")
            + "; refusing to publish an empty consultant feed."
        )
    if skipped:
        print(f"::warning title=Roster refresh - partial consultant feed::Published {len(periods)} valid consultant period(s); skipped: {', '.join(skipped)}.")
    return periods

# ERIC (registrar term sheets only; not consultants, and not "on call").
def eric_flag(value):
    """Excel ERIC cell -> "y" if ERIC-capable, "" otherwise.
    y (any case, or "yes") = ERIC-capable; blank or anything else = not."""
    return "y" if fmt_code(value).lower() in ("y", "yes") else ""


ERIC_HEADER_RE = re.compile(r"^\s*eric\b", re.IGNORECASE)


def find_eric_column(ws, date_row, start_col):
    """Returns (column_number, how_found); column_number is None if not found.
    Only ever called for REGISTRAR term sheets - consultant tabs have no ERIC column."""
    header_cols = []
    for c in range(1, ws.max_column + 1):
        for r in range(1, date_row + 1):
            v = ws.cell(row=r, column=c).value
            if isinstance(v, str) and ERIC_HEADER_RE.match(v):
                header_cols.append(c)
                break
    if 3 in header_cols:
        return 3, "column C"
    if header_cols:
        return header_cols[0], f"header search, column {get_column_letter(header_cols[0])}"
    # No header anywhere: only trust column C if it visibly holds y values.
    for r in range(date_row + 1, ws.max_row + 1):
        a = ws.cell(row=r, column=1).value
        if a is not None and str(a).strip().upper() == "TOTAL":
            break
        if eric_flag(ws.cell(row=r, column=3).value):
            return 3, "column C, no ERIC header"
    return None, "not found"


def extract_registrar_term(ws, tab_name):
    date_row, start_col = find_date_anchor(ws, 6, 8)
    if date_row is None:
        return None
    last_col = find_last_date_col(ws, date_row, start_col, 260)
    dates, weekdays = [], []
    for c in range(start_col, last_col + 1):
        dv = ws.cell(row=date_row, column=c).value
        dates.append(dv.strftime("%Y-%m-%d") if isinstance(dv, date) else None)
        weekdays.append(dv.strftime("%a") if isinstance(dv, date) else "")

    eric_col, eric_how = find_eric_column(ws, date_row, start_col)
    if eric_col is None:
        print(f"::warning::{tab_name}: no ERIC column found (looked for a column headed ERIC, then column C).")
    elif eric_how != "column C":
        print(f"  {tab_name}: ERIC column located via {eric_how}")

    r = date_row + 1
    registrars = []
    while r <= ws.max_row:
        a = ws.cell(row=r, column=1).value
        if a is not None and str(a).strip().upper() == "TOTAL":
            break
        if a in (None, ""):
            r += 1
            continue
        name = str(a).strip()
        try:
            eft = parse_eft(ws.cell(row=r, column=2).value, registrar_name=name, tab_name=tab_name)
            eric = fmt_code(ws.cell(row=r, column=eric_col).value) if eric_col else ""
            codes = [fmt_code(ws.cell(row=r, column=c).value) for c in range(start_col, last_col + 1)]
            registrars.append({"n": name, "eft": eft, "eric": eric, "v": "|".join(codes)})
        except Exception as exc:
            report_recoverable_error(
                f"Registrar tab {tab_name}, row {r}",
                f"Skipped registrar row {r}; other registrar rows will still be extracted.",
                exc=exc,
            )
            traceback.print_exc()
        r += 1

    if not registrars:
        return None

    registrars.sort(key=lambda x: (-(to_num(x["eft"]) or 0), x["n"]))

    if eric_col:
        # Log exactly what was read from the ERIC column, so a low count can be explained from the log.
        yes_names = [x["n"] for x in registrars if eric_flag(x["eric"])]
        blank_n = sum(1 for x in registrars if not x["eric"])
        other = [(x["n"], x["eric"]) for x in registrars if x["eric"] and not eric_flag(x["eric"])]
        print(f"  {tab_name}: ERIC column {get_column_letter(eric_col)}: {len(yes_names)} marked y, "
              f"{blank_n} blank, {len(other)} other, of {len(registrars)} registrars")
        if yes_names:
            print("    marked y: " + ", ".join(yes_names))
        if other:
            print(f"::warning::{tab_name}: ERIC cells that are neither y nor blank (counted as NOT capable): "
                  + ", ".join(f"{n}='{v}'" for n, v in other))
        merged = [str(rng) for rng in ws.merged_cells.ranges
                  if rng.min_col <= eric_col <= rng.max_col and rng.max_row > date_row]
        if merged:
            print(f"::warning::{tab_name}: merged cells in the ERIC column ({', '.join(merged[:5])}). "
                  "Only the top cell of a merged block holds a value, so the other rows read as blank.")

    start_date = next((d for d in dates if d), None)
    end_date = next((d for d in reversed(dates) if d), None)
    return {"t": tab_name, "s": start_date, "e": end_date,
            "d": "|".join(d or "" for d in dates), "w": "|".join(weekdays), "c": registrars,
            "eric_col": get_column_letter(eric_col) if eric_col else None}


def extract_all_registrars(wb):
    periods = []
    matching_tabs = [(name, term_label_from_tab(name)) for name in wb.sheetnames]
    matching_tabs = [(name, label) for name, label in matching_tabs if label]
    matching_tabs.sort(key=lambda x: tuple(map(int, REG_TAB_RE.match(x[0].strip()).groups())))
    if not matching_tabs:
        raise RuntimeError(
            "No registrar term tabs were found. Accepted examples include 'Reg T3 2026', "
            "'Registrar Term 3 2026', or 'T3 2026'."
        )

    skipped = []
    for tab, label in matching_tabs:
        try:
            result = extract_registrar_term(wb[tab], tab)
            if result is None:
                skipped.append(tab)
                report_recoverable_error(
                    f"Registrar tab {tab}",
                    "Skipped this term because no valid date row was found; other registrar terms will still be published."
                )
                continue
            result["t"] = label
            periods.append(result)
        except Exception as exc:
            skipped.append(tab)
            report_recoverable_error(
                f"Registrar tab {tab}",
                "Skipped this term; other registrar terms will still be published.",
                exc=exc,
            )
            traceback.print_exc()
            continue

    periods.sort(key=lambda p: p["s"] or "")
    if not periods:
        raise RuntimeError(
            "No registrar terms were extracted"
            + (f" (skipped tabs: {', '.join(skipped)})" if skipped else "")
            + "; refusing to publish an empty registrar feed."
        )
    if skipped:
        print(f"::warning title=Roster refresh - partial registrar feed::Published {len(periods)} valid registrar term(s); skipped: {', '.join(skipped)}.")
    return periods

def build_date_col_map(ws, date_row, col_start=2, col_end=200):
    """Some sheets repeat the same calendar date in more than one column
    (a duplicate/leftover week block). The first occurrence consistently
    holds the real data and later duplicates are blank, so keep the first
    one found rather than letting a later duplicate silently overwrite it."""
    m = {}
    for c in range(col_start, col_end):
        v = ws.cell(row=date_row, column=c).value
        if isinstance(v, date):
            key = v.strftime("%Y-%m-%d")
            if key not in m:
                m[key] = c
    return m

def is_legend_row(name):
    """Some sheets embed a code legend/reference table below the real staff
    list (e.g. 'Role/Code', 'DO1 (SSU 1-12)', 'D = 0800 - 1630'). These aren't
    real people - stop scanning as soon as one is hit."""
    low = name.strip().lower()
    if low == "role/code":
        return True
    if " = " in name:
        return True
    return False

HEADER_LABELS = {"role/name", "role/code", "week"}

def find_name_start_row(ws, date_row, name_col=1, max_scan=20):
    """Scans downward from just below the date row for the first real
    staff name in name_col, instead of a hardcoded row number. This keeps
    working if rows are inserted or removed above the list (previously,
    a hardcoded row_start meant the first name in the list could fall
    outside the scanned range entirely and be silently dropped)."""
    for r in range(date_row + 1, date_row + 1 + max_scan):
        v = fmt_code(ws.cell(row=r, column=name_col).value)
        if not v:
            continue
        if v.strip().lower() in HEADER_LABELS or is_legend_row(v):
            continue
        return r
    return date_row + 1  # fallback, shouldn't normally be hit
  
def extract_name_rows(ws, date_col_map, name_col, row_start, row_end):
    """Extract each staff row independently, skipping/reporting a malformed row."""
    people = {}
    for r in range(row_start, row_end):
        try:
            name = fmt_code(ws.cell(row=r, column=name_col).value)
            if not name:
                continue
            if is_legend_row(name):
                break
            codes = {}
            for date_str, col in date_col_map.items():
                code = fmt_code(ws.cell(row=r, column=col).value)
                if code and code != "0":
                    codes[date_str] = code
            people[name] = codes
        except Exception as exc:
            report_recoverable_error(
                f"{ws.title} row {r}",
                f"Skipped staff row {r}; other rows will still be extracted.",
                exc=exc,
            )
            traceback.print_exc()
            continue
    return people

def extract_jmo(wb):
    """Extract JMO allocations. A missing/empty layout is an optional-feed failure."""
    ws_jmo = find_sheet(wb, "JMO", required=True)
    jmo_dates = build_date_col_map(ws_jmo, 2, 2, 260)
    if not jmo_dates:
        raise RuntimeError(f"JMO tab {ws_jmo.title!r} has no date columns on row 2.")
    jmo_start = find_name_start_row(ws_jmo, date_row=2)
    jmo_people = extract_name_rows(ws_jmo, jmo_dates, 1, jmo_start, 545)
    if not jmo_people:
        raise RuntimeError(f"No JMO names were extracted from tab {ws_jmo.title!r}.")
    return jmo_people


def find_single_date_row(ws, min_dates=7):
    """Find the one calendar-date row on a sheet such as NP, where the row
    number may change. Uses the same discovery principle as the AMP extractor:
    scan rows for a run of actual Excel date values rather than assuming row 1.
    Returns (row_number, {date_string: column_number}) or (None, {})."""
    candidates = []
    for r in range(1, ws.max_row + 1):
        row_dates = []
        for c in range(2, ws.max_column + 1):
            value = ws.cell(row=r, column=c).value
            if isinstance(value, date):
                row_dates.append((c, value))
        if len(row_dates) >= min_dates:
            candidates.append((r, row_dates))

    if not candidates:
        return None, {}

    # NP has a single date line. If other rows contain stray date-like values,
    # prefer the row containing the most dates; for a tie, use the first row.
    row_number, cells = min(candidates, key=lambda item: (-len(item[1]), item[0]))
    date_columns = {}
    for col, value in cells:
        key = value.strftime("%Y-%m-%d")
        if key not in date_columns:
            date_columns[key] = col
    return row_number, date_columns


def extract_np(wb):
    """Extract Nurse Practitioner allocations. A missing/empty layout is an optional-feed failure."""
    ws_np = find_sheet(wb, "NP", required=True)
    date_row, np_dates = find_single_date_row(ws_np)
    if date_row is None or not np_dates:
        raise RuntimeError(
            f"NP tab {ws_np.title!r} has no row containing at least 7 Excel dates; "
            "refusing to replace the existing NP-dependent feeds."
        )
    print(f"  NP date line found on row {date_row} ({len(np_dates)} dates)")
    np_start = find_name_start_row(ws_np, date_row=date_row)
    np_people = extract_name_rows(ws_np, np_dates, 1, np_start, ws_np.max_row + 1)
    if not np_people:
        raise RuntimeError(f"No NP names were extracted from tab {ws_np.title!r} below date row {date_row}.")
    return np_people


def extract_jmo_np(wb, amp_people):
    """Compatibility wrapper retained for any callers using the combined helper."""
    return extract_jmo(wb), extract_np(wb), amp_people

# ============================================================
# STEP 4 - Shift/zone/role template (hard-coded; matches the
# original "Weekly Allocations" tab layout as of the last time
# it existed - update here if position slots ever change)
# ============================================================

TEMPLATE = [{'shift': 'Day', 'zone': None, 'role': 'FACEM on call', 'time': '0430-0800'}, {'shift': 'Day', 'zone': 'EPIC', 'role': 'Consultant (D1)', 'time': '0800-1730'}, {'shift': 'Day', 'zone': 'Purple', 'role': 'Consultant (D2)', 'time': '0800-1730'}, {'shift': 'Day', 'zone': 'Purple', 'role': 'Consultant (D6)', 'time': '0800-1730'}, {'shift': 'Day', 'zone': 'Purple', 'role': 'Consultant (Dx)', 'time': '0800-1730'}, {'shift': 'Day', 'zone': 'Purple', 'role': 'Registrar (D1)', 'time': '0800-1730'}, {'shift': 'Day', 'zone': 'Purple', 'role': 'Registrar (D5)', 'time': '0800-1730'}, {'shift': 'Day', 'zone': 'Purple', 'role': 'JMO (DA1)', 'time': '0800-1730'}, {'shift': 'Day', 'zone': 'Purple', 'role': 'JMO (DA4)', 'time': '0800-1730'}, {'shift': 'Day', 'zone': 'Green', 'role': 'Consultant (D3)', 'time': '0800-1730'}, {'shift': 'Day', 'zone': 'Green', 'role': 'Consultant (D7)', 'time': '0800-1730'}, {'shift': 'Day', 'zone': 'Green', 'role': 'Consultant (D9)', 'time': '0800-1730'}, {'shift': 'Day', 'zone': 'Green', 'role': 'Registrar (D2)', 'time': '0800-1730'}, {'shift': 'Day', 'zone': 'Green', 'role': 'Registrar (D6)', 'time': '0800-1730'}, {'shift': 'Day', 'zone': 'Green', 'role': 'JMO (DA2)', 'time': '0800-1730'}, {'shift': 'Day', 'zone': 'Green', 'role': 'JMO (DA5)', 'time': '0800-1730'}, {'shift': 'Day', 'zone': 'Green', 'role': 'JMO (DA6)', 'time': '0800-1730'}, {'shift': 'Day', 'zone': 'Fast Track', 'role': 'Consultant (D4)', 'time': '0800-1730'}, {'shift': 'Day', 'zone': 'Fast Track', 'role': 'Consultant (Dy)', 'time': '0800-1730'}, {'shift': 'Day', 'zone': 'Fast Track', 'role': 'Registrar (D3)', 'time': '0800-1730'}, {'shift': 'Day', 'zone': 'Fast Track', 'role': 'Nurse Prac', 'time': '0800-1630'}, {'shift': 'Day', 'zone': 'Fast Track', 'role': 'Adv Musc Physio', 'time': '0930-1800'}, {'shift': 'Day', 'zone': 'Fast Track', 'role': 'JMO (DA3)', 'time': '0800-1730'}, {'shift': 'Day', 'zone': 'SSU/HUB', 'role': 'Consultant (D5)', 'time': '0800-1730'}, {'shift': 'Day', 'zone': 'SSU/HUB', 'role': 'Consultant (DZ)', 'time': '0800-1730'}, {'shift': 'Day', 'zone': 'SSU/HUB', 'role': 'OM Registrar (D4)', 'time': '0800-1730'}, {'shift': 'Day', 'zone': 'SSU/HUB', 'role': 'SSU JMO (DO1)', 'time': '0800-1730'}, {'shift': 'Day', 'zone': 'SSU/HUB', 'role': 'SSU JMO (DO2)', 'time': '0800-1730'}, {'shift': 'Day', 'zone': 'SSU/HUB', 'role': 'SSU JMO (DO5)', 'time': '0800-1730'}, {'shift': 'Day', 'zone': 'SSU/HUB', 'role': 'HUB JMO (DO3)', 'time': '0800-1730'}, {'shift': 'Day', 'zone': 'Rapid Stay', 'role': 'JMO (DO4)', 'time': '0800-1730'}, {'shift': 'Swing', 'zone': 'Purple', 'role': 'Consultant (S6)', 'time': '1100-2030'}, {'shift': 'Swing', 'zone': 'Purple', 'role': 'Registrar (S2)', 'time': '1100-2030'}, {'shift': 'Swing', 'zone': 'Purple', 'role': 'Registrar (S5)', 'time': '1100-2030'}, {'shift': 'Swing', 'zone': 'Purple', 'role': 'Registrar (S6)', 'time': '1100-2030'}, {'shift': 'Swing', 'zone': 'Green', 'role': 'Consultant (S7)', 'time': '1100-2030'}, {'shift': 'Swing', 'zone': 'Green', 'role': 'Registrar (S3)', 'time': '1100-2030'}, {'shift': 'Swing', 'zone': 'Green', 'role': 'Registrar (S4)', 'time': '1100-2030'}, {'shift': 'Swing', 'zone': 'Green', 'role': 'Registrar (S1)', 'time': '1100-2031'}, {'shift': 'Swing', 'zone': 'Fast Track', 'role': 'Adv Musc Physio', 'time': '1030-1730'}, {'shift': 'Swing', 'zone': 'Fast Track', 'role': 'Nurse Prac', 'time': '1000-1830'}, {'shift': 'Eve', 'zone': 'EPIC', 'role': 'Consultant (E1)', 'time': '1530-0100'}, {'shift': 'Eve', 'zone': 'Purple', 'role': 'Consultant (E2)', 'time': '1430-2400'}, {'shift': 'Eve', 'zone': 'Purple', 'role': 'Consultant (E7)', 'time': '1430-2400'}, {'shift': 'Eve', 'zone': 'Purple', 'role': 'Registrar (E1)', 'time': '1430-2400'}, {'shift': 'Eve', 'zone': 'Purple', 'role': 'Registrar (E5)', 'time': '1430-2400'}, {'shift': 'Eve', 'zone': 'Purple', 'role': 'Registrar (E7)', 'time': '1430-2400'}, {'shift': 'Eve', 'zone': 'Purple', 'role': 'Registrar (E9)', 'time': '1430-2400'}, {'shift': 'Eve', 'zone': 'Purple', 'role': 'Registrar (E01)', 'time': '1430-2400'}, {'shift': 'Eve', 'zone': 'Purple', 'role': 'JMO (EA1)', 'time': '1430-2400'}, {'shift': 'Eve', 'zone': 'Purple', 'role': 'JMO (EA4)', 'time': '1430-2200'}, {'shift': 'Eve', 'zone': 'Green', 'role': 'Consultant (E3)', 'time': '1430-2400'}, {'shift': 'Eve', 'zone': 'Green', 'role': 'Consultant (E6)', 'time': '1430-2400'}, {'shift': 'Eve', 'zone': 'Green', 'role': 'Consultant (E9)', 'time': '1430-2400'}, {'shift': 'Eve', 'zone': 'Green', 'role': 'Registrar (E2)', 'time': '1430-2400'}, {'shift': 'Eve', 'zone': 'Green', 'role': 'Registrar (E4)', 'time': '1430-2400'}, {'shift': 'Eve', 'zone': 'Green', 'role': 'Registrar (E8)', 'time': '1430-2400'}, {'shift': 'Eve', 'zone': 'Green', 'role': 'Registrar (Ez)', 'time': '1430-2400'}, {'shift': 'Eve', 'zone': 'Green', 'role': 'Registrar (E02)', 'time': '1430-2400'}, {'shift': 'Eve', 'zone': 'Green', 'role': 'JMO (EA2)', 'time': '1430-2400'}, {'shift': 'Eve', 'zone': 'Green', 'role': 'JMO (EA5)', 'time': '1430-2400'}, {'shift': 'Eve', 'zone': 'Green', 'role': 'JMO (EA6)', 'time': '1430-2400'}, {'shift': 'Eve', 'zone': 'Fast Track', 'role': 'Consultant (E4)', 'time': '1430-2400'}, {'shift': 'Eve', 'zone': 'Fast Track', 'role': 'Registrar (E6)', 'time': '1430-2400'}, {'shift': 'Eve', 'zone': 'Fast Track', 'role': 'Registrar (E3)', 'time': '1430-2400'}, {'shift': 'Eve', 'zone': 'Fast Track', 'role': 'Nurse Prac', 'time': '1400-2230'}, {'shift': 'Eve', 'zone': 'Fast Track', 'role': 'Adv Musc Physio', 'time': '1400-2200'}, {'shift': 'Eve', 'zone': 'Fast Track', 'role': 'JMO (EA3)', 'time': '1430-2400'}, {'shift': 'Eve', 'zone': 'SSU/HUB', 'role': 'Consultant (E5)', 'time': '1430-2400'}, {'shift': 'Eve', 'zone': 'SSU/HUB', 'role': 'SSU JMO (EO1)', 'time': '1430-2400'}, {'shift': 'Eve', 'zone': 'SSU/HUB', 'role': 'SSU JMO (EO2)', 'time': '1430-2400'}, {'shift': 'Eve', 'zone': 'SSU/HUB', 'role': 'HUB JMO (EO3)', 'time': '1430-2400'}, {'shift': 'Eve', 'zone': 'Rapid Stay', 'role': 'JMO (EO4)', 'time': '1430-2400'}, {'shift': 'Night', 'zone': None, 'role': 'FACEM on call', 'time': '0100-0430'}, {'shift': 'Night', 'zone': 'ERIC', 'role': 'Registrar (N1)', 'time': '2300-0830'}, {'shift': 'Night', 'zone': 'Purple', 'role': 'Registrar (N2)', 'time': '2300-0830'}, {'shift': 'Night', 'zone': 'Purple', 'role': 'Registrar (N6)', 'time': '2300-0830'}, {'shift': 'Night', 'zone': 'Purple', 'role': 'JMO (NA3)', 'time': '2300-0830'}, {'shift': 'Night', 'zone': 'Green', 'role': 'Registrar (N3)', 'time': '2300-0830'}, {'shift': 'Night', 'zone': 'Green', 'role': 'Registrar (N7)', 'time': '2300-0830'}, {'shift': 'Night', 'zone': 'Green', 'role': 'JMO (NA1)', 'time': '2300-0830'}, {'shift': 'Night', 'zone': 'Fast Track', 'role': 'Registrar (N5)', 'time': '2300-0830'}, {'shift': 'Night', 'zone': 'Fast Track', 'role': 'JMO (NA2)', 'time': '2300-0830'}, {'shift': 'Night', 'zone': 'SSU/HUB', 'role': 'Registrar (N4)', 'time': '2300-0830'}, {'shift': 'Night', 'zone': 'SSU/HUB', 'role': 'JMO (NO1)', 'time': '2300-0830'}, {'shift': 'Night', 'zone': 'SSU/HUB', 'role': 'JMO (NO2)', 'time': '2300-0830'}, {'shift': 'Night', 'zone': 'Rapid Stay', 'role': 'JMO (NO3)', 'time': '2300-0830'}]


# ============================================================
# STEP 5 - Lookup functions (same logic as get_today_from_source.py)
# ============================================================

VALID_CONSULTANT_CODES = set()
VALID_REGISTRAR_CODES = set()
for _row in TEMPLATE:
    _m = re.match(r"^(.*?)\s*\(([^)]+)\)\s*$", _row["role"])
    if _m:
        _prefix, _code = _m.group(1).strip().lower(), _m.group(2).strip().lower()
        if _prefix == "consultant":
            VALID_CONSULTANT_CODES.add(_code)
        elif _prefix in ("registrar", "om registrar"):
            VALID_REGISTRAR_CODES.add(_code)

NON_ZONE_CODES = {"x", "l", "8", "rt", "cl", "sl", "bl", "el"}

def is_non_zone_code(stripped_lower):
    """Codes that are recognized but never belong in a clinical zone
    (leave, training, admin day, etc.) - these should NOT be flagged
    as 'unallocated' even though they don't match a template slot."""
    return stripped_lower in NON_ZONE_CODES or stripped_lower.startswith("pl")

def code_period(stripped_lower):
    m = re.match(r"^([dsen])", stripped_lower)
    return {"d": "Day", "s": "Swing", "e": "Eve", "n": "Night"}.get(m.group(1)) if m else None

def strip_suffix(code):
    # A trailing "c" is the ON-CALL marker on consultant codes (d1c, e1c): it is
    # removed here to get the base allocation. Unrelated to the ERIC column.
    c = code.strip()
    if c.lower().endswith("-t"):
        c = c[:-2]
    if c and c[-1].lower() in ("a", "c", "p") and len(c) > 1:
        c = c[:-1]
    return c

def strip_registrar_suffix(code):
    """Remove registrar-only trailing markers without changing consultant/JMO matching."""
    c = strip_suffix(code)
    if c and c[-1].lower() in ("o", "s") and len(c) > 1:
        c = c[:-1]
    return c

NAME_SUFFIX_RE = re.compile(r"^(.*?)\s*(\([^)]*\))\s*$")

def reverse_registrar_name(n):
    n = n.strip()
    m = NAME_SUFFIX_RE.match(n)
    suffix, core = "", n
    if m:
        core = m.group(1).strip()
        suffix = " " + m.group(2)
    parts = core.split()
    if len(parts) == 2:
        return parts[1] + " " + parts[0] + suffix
    if len(parts) <= 1:
        return core + suffix
    return parts[-1] + " " + " ".join(parts[:-1]) + suffix

ROLE_RE = re.compile(r"^(.*?)\s*\(([^)]+)\)\s*$")

def classify_role(role_label):
    m = ROLE_RE.match(role_label)
    if not m:
        return None, None
    prefix, code = m.group(1).strip(), m.group(2).strip()
    low = prefix.lower()
    if low == "consultant":
        return "consultant", code.lower()
    if low in ("registrar", "om registrar"):
        return "registrar", code
    if "jmo" in low:
        return "jmo", code
    return None, None


from types import SimpleNamespace

def make_lookups(consultant_periods, registrar_periods, jmo_people, np_people, amp_people):
    initials_map = {}
    for p in consultant_periods:
        for c in p["c"]:
            parts = c["n"].split()
            if len(parts) >= 2:
                initials_map.setdefault((parts[0][0] + parts[-1][0]).upper(), c["n"])

    def consultant_period_for(dt):
        for p in consultant_periods:
            if p["c"] and p["d"]:
                dates = p["d"].split("|")
                if dt in dates:
                    return p, dates.index(dt)
        return None, None

    def registrar_period_for(dt):
        for p in registrar_periods:
            dates = p["d"].split("|")
            if dt in dates:
                return p, dates.index(dt)
        return None, None

    def consultant_lookup(dt, code):
        p, idx = consultant_period_for(dt)
        if p is None:
            return ""
        target = code.lower()
        for c in p["c"]:
            codes = c["v"].split("|")
            if idx < len(codes) and strip_suffix(codes[idx]).lower() == target:
                return c["n"]
        return ""

    def registrar_lookup(dt, code):
        p, idx = registrar_period_for(dt)
        if p is None:
            return ""
        target = code.lower()
        for c in p["c"]:
            codes = c["v"].split("|")
            if idx < len(codes) and strip_registrar_suffix(codes[idx]).lower() == target:
                return c["n"]
        return ""

    def jmo_lookup(dt, code):
        target = code.lower()
        for name, codes in jmo_people.items():
            raw = codes.get(dt, "")
            if raw and strip_suffix(raw).lower() == target:
                core = raw.strip().lower()
                if core.endswith("-t"):
                    core = core[:-2]
                has_p = core.endswith("p")
                return ("~" + name) if has_p else name
        return ""

    def npamp_lookup(dt, shift_name, people_dict):
        letter = {"Day": "d", "Swing": "s", "Eve": "e", "Night": "n"}.get(shift_name, "")
        matches = [name for name, codes in people_dict.items()
                   if codes.get(dt, "").strip().lower() == letter]
        return ", ".join(matches)

    def facem_oncall_lookup(dt, which):
        # On call = a consultant code that starts with d/e and ends in "c" (d1c, e1c ...).
        p, idx = consultant_period_for(dt)
        if p is None:
            return ""
        prefix = "d" if which == "day" else "e"
        for c in p["c"]:
            codes = c["v"].split("|")
            if idx >= len(codes):
                continue
            code = codes[idx].lower()
            if code.startswith(prefix) and code.endswith("c") and len(code) > 2:
                return c["n"]
        return ""

    def director_oncall_lookup(dt):
        p, idx = consultant_period_for(dt)
        if p is None or "oncall" not in p["m"]:
            return ""
        vals = p["m"]["oncall"].split("|")
        if idx >= len(vals):
            return ""
        initials = vals[idx].strip()
        return initials_map.get(initials, initials)

    def next_day(dt):
        return (date.fromisoformat(dt) + timedelta(days=1)).isoformat()

    def find_unallocated(dt):
        """Returns {'Consultants': [names], 'Registrars': [names]} for anyone
        with a real shift code that day that doesn't match any known template
        position (and isn't a recognized non-zone status like leave/training)."""
        result = {"Consultants": {}, "Registrars": {}}
        p, idx = consultant_period_for(dt)
        if p is not None:
            for c in p["c"]:
                codes = c["v"].split("|")
                if idx >= len(codes):
                    continue
                raw = codes[idx]
                if not raw:
                    continue
                stripped = strip_suffix(raw).lower()
                if is_non_zone_code(stripped):
                    continue
                if stripped in VALID_CONSULTANT_CODES:
                    continue
                period = code_period(stripped)
                if period:
                    result["Consultants"].setdefault(period, []).append(c["n"])

        p, idx = registrar_period_for(dt)
        if p is not None:
            for c in p["c"]:
                codes = c["v"].split("|")
                if idx >= len(codes):
                    continue
                raw = codes[idx]
                if not raw:
                    continue
                stripped = strip_registrar_suffix(raw).lower()
                if is_non_zone_code(stripped):
                    continue
                if stripped in VALID_REGISTRAR_CODES:
                    continue
                period = code_period(stripped)
                if period:
                    result["Registrars"].setdefault(period, []).append(c["n"])
        return result

    return SimpleNamespace(
        consultant_lookup=consultant_lookup,
        registrar_lookup=registrar_lookup,
        jmo_lookup=jmo_lookup,
        npamp_lookup=npamp_lookup,
        facem_oncall_lookup=facem_oncall_lookup,
        director_oncall_lookup=director_oncall_lookup,
        find_unallocated=find_unallocated,
        next_day=next_day,
    )


def build_today_data(consultant_periods, registrar_periods, jmo_people, np_people, amp_people, comments=None):
    comments = comments or {}
    L = make_lookups(consultant_periods, registrar_periods, jmo_people, np_people, amp_people)
    consultant_lookup = L.consultant_lookup
    registrar_lookup = L.registrar_lookup
    jmo_lookup = L.jmo_lookup
    npamp_lookup = L.npamp_lookup
    facem_oncall_lookup = L.facem_oncall_lookup
    director_oncall_lookup = L.director_oncall_lookup
    next_day = L.next_day

    def build_day(dt):
        oncall = director_oncall_lookup(dt)
        shifts = []
        shift_index = {}
        pending_day_facem_note = None

        for meta in TEMPLATE:
            shift_name = meta["shift"]
            if shift_name not in shift_index:
                shift_index[shift_name] = {"name": shift_name, "top_notes": [], "zones": [], "zone_index": {}}
                shifts.append(shift_index[shift_name])
            entry = shift_index[shift_name]

            if meta["role"] == "FACEM on call" and meta["zone"] is None:
                which = "day" if meta["time"] == "0430-0800" else "night"
                if which == "night":
                    name = facem_oncall_lookup(dt, which)
                    if name:
                        entry["top_notes"].append(["FACEM on Call, " + meta["time"], name])
                else:
                    # This note is grouped under "Night" (which spans into the
                    # following morning), so the 0430-0800 slot belongs to
                    # whoever is on call for the FOLLOWING day, not this one.
                    name = facem_oncall_lookup(next_day(dt), which)
                    if name:
                        pending_day_facem_note = ["FACEM on Call, " + meta["time"], name]
                continue

            role_label = meta["role"]
            role_type, code = classify_role(role_label)

            if role_label == "Nurse Prac":
                value, generic_role = npamp_lookup(dt, shift_name, np_people), "Nurse Prac"
            elif role_label == "Adv Musc Physio":
                value, generic_role = npamp_lookup(dt, shift_name, amp_people), "Adv Musc Physio"
            elif role_type == "consultant":
                value, generic_role = consultant_lookup(dt, code), "Consultants"
            elif role_type == "registrar":
                value, generic_role = registrar_lookup(dt, code), "Registrars"
            elif role_type == "jmo":
                value, generic_role = jmo_lookup(dt, code), "JMO"
            else:
                value, generic_role = "", role_label

            if not value:
                continue

            zone_name = meta["zone"] or "Other"
            if zone_name not in entry["zone_index"]:
                entry["zone_index"][zone_name] = {"zone": zone_name, "roles": [], "role_lookup": {}}
                entry["zones"].append(entry["zone_index"][zone_name])
            zone = entry["zone_index"][zone_name]

            if generic_role not in zone["role_lookup"]:
                role_entry = {"role": generic_role, "names": []}
                zone["role_lookup"][generic_role] = role_entry
                zone["roles"].append(role_entry)
            for nm in [x.strip() for x in value.split(",") if x.strip()]:
                if nm not in zone["role_lookup"][generic_role]["names"]:
                    zone["role_lookup"][generic_role]["names"].append(nm)

        unallocated = L.find_unallocated(dt)
        for role_key, generic_role in (("Consultants", "Consultants"), ("Registrars", "Registrars")):
            for shift_name, names in unallocated[role_key].items():
                if shift_name not in shift_index:
                    shift_index[shift_name] = {"name": shift_name, "top_notes": [], "zones": [], "zone_index": {}}
                    shifts.append(shift_index[shift_name])
                entry = shift_index[shift_name]
                if "Unallocated" not in entry["zone_index"]:
                    entry["zone_index"]["Unallocated"] = {"zone": "Unallocated", "roles": [], "role_lookup": {}}
                    entry["zones"].append(entry["zone_index"]["Unallocated"])
                zone = entry["zone_index"]["Unallocated"]
                if generic_role not in zone["role_lookup"]:
                    role_entry = {"role": generic_role, "names": []}
                    zone["role_lookup"][generic_role] = role_entry
                    zone["roles"].append(role_entry)
                for nm in names:
                    if nm not in zone["role_lookup"][generic_role]["names"]:
                        zone["role_lookup"][generic_role]["names"].append(nm)

        if pending_day_facem_note and "Night" in shift_index:
            shift_index["Night"]["top_notes"].append(pending_day_facem_note)

        for s in shifts:
            del s["zone_index"]
            for z in s["zones"]:
                del z["role_lookup"]
            remaining_zones = []
            for z in s["zones"]:
                if z["zone"].strip().lower() in ("epic", "eric"):
                    names = [n for role in z["roles"] for n in role["names"]]
                    if names:
                        s["top_notes"].append(["EPIC", ", ".join(names)])
                    continue
                remaining_zones.append(z)
            s["zones"] = [z for z in remaining_zones if z["roles"]]

        date_obj = date.fromisoformat(dt)
        return {"date": date_obj.strftime("%A %d %B"), "oncall": oncall,
                "comment": comments.get(dt, ""), "shifts": shifts}

    return {"panel1": build_day(TODAY), "panel2": build_day(TOMORROW)}


def build_my_roster_data(consultant_periods, registrar_periods):
    consultants = {}
    for p in consultant_periods:
        dates = p["d"].split("|")
        for c in p["c"]:
            codes = c["v"].split("|")
            bucket = consultants.setdefault(c["n"], {})
            for d, code in zip(dates, codes):
                if code and d:
                    bucket[d] = code

    registrars = {}
    registrar_eric = {}
    for p in registrar_periods:
        # Only terms where the ERIC column was found, and where at least one
        # registrar has a "y", count: a term with nobody marked means the
        # column hasn't been filled in yet (e.g. a future term), so it must not
        # turn everyone's blank into "not ERIC-capable".
        eric_filled_in = bool(p.get("eric_col")) and any(eric_flag(c.get("eric", "")) for c in p["c"])
        dates = p["d"].split("|")
        for c in p["c"]:
            codes = c["v"].split("|")
            bucket = registrars.setdefault(c["n"], {})
            for d, code in zip(dates, codes):
                if code and d:
                    bucket[d] = code
            if eric_filled_in:
                # registrar_periods are chronological: the latest filled-in term
                # wins, and a blank there means not ERIC-capable.
                new_flag = eric_flag(c.get("eric", ""))
                if registrar_eric.get(c["n"]) == "y" and new_flag == "":
                    print(f"  ERIC: {c['n']} was y in an earlier term but is blank in {p['t']}, so counted as NOT capable")
                registrar_eric[c["n"]] = new_flag

    window_start = (local_today() - timedelta(days=30)).isoformat()

    # Only the term containing today decides whether ERIC data counts as missing.
    # If today is between terms, use the next term to start, else the latest one.
    # If the ERIC column can't be found on it, ERIC cover is unknown, so no ERIC
    # keys are written at all (the swap page then switches night swaps off).
    today_str = local_today().isoformat()
    dated = [p for p in registrar_periods if p.get("s") and p.get("e")]
    deciding = [p for p in dated if p["s"] <= today_str <= p["e"]]
    if not deciding and dated:
        upcoming = sorted((p for p in dated if p["s"] > today_str), key=lambda p: p["s"])
        deciding = [upcoming[0]] if upcoming else [max(dated, key=lambda p: p["e"])]
    missing_tabs = [p["t"] for p in deciding if not p.get("eric_col")]
    eric_known = not missing_tabs

    def pack(name_dict, role):
        out = []
        for name, shifts in sorted(name_dict.items()):
            items = sorted((d, c) for d, c in shifts.items() if d >= window_start)
            if not items:
                continue
            has_real_shift = any(c.strip().lower() != "x" for _, c in items)
            if not has_real_shift:
                continue
            record = {
                "n": name, "r": role,
                "d": "|".join(d for d, _ in items),
                "v": "|".join(c for _, c in items),
            }
            # ERIC applies to registrars only: consultant records never get an ERIC key.
            if role == "R" and eric_known:
                flag = registrar_eric.get(name, "")
                record["ERIC"] = flag   # read by the Find a Swap page
                # `c` below is the registrar-sheet ERIC column C copied across for older
                # readers. It is NOT the on-call "c" suffix used on consultant codes.
                record["c"] = flag
            out.append(record)
        return out

    result = pack(consultants, "C") + pack(registrars, "R")

    if missing_tabs:
        print("::error::ERIC column NOT FOUND on the current term (" + ", ".join(missing_tabs) +
              "). Registrar records are written without ERIC data, so registrar "
              "night swaps will be switched off on the swap page until a column "
              "headed ERIC (normally column C) is back on that sheet.")
    else:
        n_eric = sum(1 for rec in result if rec.get("ERIC") == "y")
        print(f"  {n_eric} ERIC-capable registrars flagged (ERIC column = 'y')")
        if n_eric == 0:
            print("::warning::The ERIC column was found but no registrar is marked 'y', "
                  "so every registrar night swap will fail the 2-ERIC-capable rule.")

        # Check the data against the "at least 2 ERIC-capable registrars per night" rule.
        horizon = (local_today() + timedelta(days=14)).isoformat()
        nights = {}
        for rec in result:
            if rec["r"] != "R":
                continue
            for d, code in zip(rec["d"].split("|"), rec["v"].split("|")):
                if today_str <= d <= horizon and code_period(strip_suffix(code).lower()) == "Night":
                    nights.setdefault(d, []).append((rec["n"], rec.get("ERIC") == "y"))
        low = [(d, [n for n, ok in lst if ok], len(lst)) for d, lst in sorted(nights.items())
               if sum(1 for _, ok in lst if ok) < 2]
        print(f"  Night cover, next 14 days: {len(nights)} nights rostered, "
              f"{len(low)} with fewer than 2 ERIC-capable registrars")
        for d, capable, total in low[:7]:
            print(f"    {d}: {total} registrar(s) on nights, ERIC-capable: {', '.join(capable) or 'none'}")
        unflagged = sorted({n for lst in nights.values() for n, ok in lst if not ok})
        if unflagged:
            print("  Registrars on nights who are NOT marked ERIC (check column C if any should be): "
                  + ", ".join(unflagged))
    return result


def build_weekly_data(consultant_periods, registrar_periods, jmo_people, np_people, amp_people, n_weeks=8):
    L = make_lookups(consultant_periods, registrar_periods, jmo_people, np_people, amp_people)

    def build_week(dates):
        oncall = [L.director_oncall_lookup(d) for d in dates]

        shifts = []
        shift_index = {}
        for meta in TEMPLATE:
            shift_name = meta["shift"]
            if shift_name not in shift_index:
                shift_index[shift_name] = {"name": shift_name, "notes": [], "zones": [], "zone_index": {}}
                shifts.append(shift_index[shift_name])
            entry = shift_index[shift_name]

            if meta["role"] == "FACEM on call" and meta["zone"] is None:
                which = "day" if meta["time"] == "0430-0800" else "night"
                values = [L.facem_oncall_lookup(d, which) for d in dates]
                if any(values):
                    entry["notes"].append({"label": "FACEM on Call, " + meta["time"], "values": values})
                continue

            role_label = meta["role"]
            role_type, code = classify_role(role_label)

            if role_label == "Nurse Prac":
                values = [L.npamp_lookup(d, shift_name, np_people) for d in dates]
            elif role_label == "Adv Musc Physio":
                values = [L.npamp_lookup(d, shift_name, amp_people) for d in dates]
            elif role_type == "consultant":
                values = [L.consultant_lookup(d, code) for d in dates]
            elif role_type == "registrar":
                values = [L.registrar_lookup(d, code) for d in dates]
            elif role_type == "jmo":
                values = [L.jmo_lookup(d, code) for d in dates]
            else:
                values = ["" for _ in dates]

            if not any(values):
                continue

            zone_name = meta["zone"] or "Other"
            if zone_name not in entry["zone_index"]:
                entry["zone_index"][zone_name] = {"zone": zone_name, "roles": []}
                entry["zones"].append(entry["zone_index"][zone_name])
            entry["zone_index"][zone_name]["roles"].append({"role": role_label, "values": values})

        for s in shifts:
            del s["zone_index"]

        unallocated_per_day = [L.find_unallocated(d) for d in dates]
        for role_key, generic_role in (("Consultants", "Consultants"), ("Registrars", "Registrars")):
            all_shift_names = set()
            for day_result in unallocated_per_day:
                all_shift_names.update(day_result[role_key].keys())
            for shift_name in all_shift_names:
                values = [", ".join(day_result[role_key].get(shift_name, [])) for day_result in unallocated_per_day]
                if not any(values):
                    continue
                if shift_name not in shift_index:
                    shift_index[shift_name] = {"name": shift_name, "notes": [], "zones": [], "zone_index": {}}
                    shifts.append(shift_index[shift_name])
                entry = shift_index[shift_name]
                unalloc_zone = next((z for z in entry["zones"] if z["zone"] == "Unallocated"), None)
                if unalloc_zone is None:
                    unalloc_zone = {"zone": "Unallocated", "roles": []}
                    entry["zones"].append(unalloc_zone)
                unalloc_zone["roles"].append({"role": generic_role, "values": values})

        for s in shifts:
            s.pop("zone_index", None)

        return {"d": "|".join(dates), "oncall": "|".join(oncall), "shifts": shifts}

    today = local_today()
    monday_start = today - timedelta(days=today.weekday())

    weeks = []
    for i in range(n_weeks):
        week_start = monday_start + timedelta(days=7 * i)
        week_dates = [(week_start + timedelta(days=j)).isoformat() for j in range(7)]
        weeks.append(build_week(week_dates))
    return weeks


AMP_YEAR_RE = re.compile(r"(20\d\d)")

def find_amp_date_rows(ws, min_dates=7):
    """Finds every row of the AMP sheet that holds a run of dates (one per
    half-year block), wherever it sits - instead of hard-coding row numbers.
    Returns [(row, [(column, datetime), ...]), ...] in sheet order."""
    found = []
    for r in range(1, ws.max_row + 1):
        cells = []
        for c in range(2, ws.max_column + 1):
            v = ws.cell(row=r, column=c).value
            if isinstance(v, date):
                cells.append((c, v))
        if len(cells) >= min_dates:
            found.append((r, cells))
    return found


def extract_amp2026(wb):
    ws = find_amp_sheet(wb)
    date_rows = find_amp_date_rows(ws)
    date_row_numbers = {r for r, _ in date_rows}

    def year_label_for(date_row):
        """The sheet's dates can carry a stale year, so the year comes from the
        block's label (e.g. "AMP 2026"): the nearest cell in column A in the
        3 rows above the dates, or in the date row's own column A."""
        for r in range(date_row, max(date_row - 4, 0), -1):
            m = AMP_YEAR_RE.search(fmt_code(ws.cell(row=r, column=1).value))
            if m:
                return int(m.group(1)), r
        return None, None

    def extract_block(date_row, raw_dates):
        target_year, label_row = year_label_for(date_row)
        if target_year is None:
            # No label found: use the dates as written rather than dropping the block.
            target_year = raw_dates[0][1].year
            print(f"::warning::AMP 2026: no year label (e.g. 'AMP 2026') found near the dates on row {date_row}; "
                  f"using the dates exactly as written ({target_year}).")

        # self-correcting: figure out the offset from whatever year is actually
        # in the sheet right now, rather than hard-coding a fixed correction -
        # so this keeps working even if the stale dates get fixed later.
        raw_year = raw_dates[0][1].year
        offset = target_year - raw_year

        # Map the date row once, not once per person. A real 29 February is
        # retained when the destination year is a leap year. If the workbook's
        # template contains 29 February but its AMP year label is non-leap,
        # that target date is impossible: warn and omit just that date rather
        # than crashing the run or silently inventing 28 February / 1 March.
        corrected_dates = []
        for c, dv in raw_dates:
            corrected_year = dv.year + offset
            try:
                corrected = dv.replace(year=corrected_year)
            except ValueError:
                if dv.month == 2 and dv.day == 29:
                    print(
                        f"::warning::AMP row {date_row}: source date {dv.strftime('%Y-%m-%d')} "
                        f"cannot be represented in target year {corrected_year} (not a leap year); "
                        "that impossible date will be omitted."
                    )
                    corrected = None
                else:
                    raise
            corrected_dates.append((c, corrected))

        people = {}
        blank_streak = 0
        r = date_row + 1
        while r <= ws.max_row:
            if r in date_row_numbers:
                break                       # the next block starts here
            try:
                name = fmt_code(ws.cell(row=r, column=1).value)
                if not name:
                    blank_streak += 1
                    if blank_streak >= 3:
                        break                   # end of this block's name list
                    r += 1
                    continue
                if AMP_YEAR_RE.search(name) or is_legend_row(name):
                    break                       # a title / legend row, not a person
                blank_streak = 0
                codes = {}
                for c, corrected in corrected_dates:
                    if corrected is None:
                        continue
                    code = fmt_code(ws.cell(row=r, column=c).value)
                    if code and code != "0":
                        codes[corrected.strftime("%Y-%m-%d")] = code
                people.setdefault(name, {}).update(codes)
            except Exception as exc:
                report_recoverable_error(
                    f"AMP tab row {r}",
                    f"Skipped AMP staff row {r}; other AMP rows and blocks will still be extracted.",
                    exc=exc,
                )
                traceback.print_exc()
            r += 1
        first, last = raw_dates[0][1], raw_dates[-1][1]
        print(f"  AMP block: dates on row {date_row} ({len(raw_dates)} days, "
              f"{first.strftime('%d %b')} to {last.strftime('%d %b')}, year {target_year}), {len(people)} AMPs")
        return people

    amp2026 = {}
    skipped_blocks = []
    for date_row, raw_dates in date_rows:
        try:
            block_people = extract_block(date_row, raw_dates)
            for name, codes in block_people.items():
                amp2026.setdefault(name, {}).update(codes)
        except Exception as exc:
            skipped_blocks.append(date_row)
            report_recoverable_error(
                f"AMP block on row {date_row}",
                "Skipped this date block; other AMP date blocks will still be published.",
                exc=exc,
            )
            traceback.print_exc()
            continue
    if not date_rows:
        raise RuntimeError(f"AMP tab {ws.title!r} has no row of dates; refusing to replace the existing AMP feeds.")
    if skipped_blocks:
        print(f"::warning title=Roster refresh - partial AMP feed::Published valid AMP blocks; skipped date row(s): {', '.join(map(str, skipped_blocks))}.")
    if not any(codes for codes in amp2026.values()):
        raise RuntimeError(f"No AMP allocations were extracted from tab {ws.title!r}; refusing to replace the existing AMP feeds.")
    return amp2026


def build_amp_roster_data(amp2026_people):
    all_dates = sorted({d for codes in amp2026_people.values() for d in codes})
    if not all_dates:
        return []
    year = int(all_dates[0][:4])

    months = []
    for m in range(1, 13):
        _, days_in_month = __import__("calendar").monthrange(year, m)
        month_dates = [date(year, m, d).isoformat() for d in range(1, days_in_month + 1)]
        people = []
        for name in sorted(amp2026_people.keys()):
            codes = amp2026_people[name]
            values = [codes.get(d, "") for d in month_dates]
            if any(values):
                people.append({"n": name, "v": "|".join(values)})
        months.append({
            "label": date(year, m, 1).strftime("%B %Y"),
            "d": "|".join(month_dates),
            "c": people,
        })
    return months


def extract_comments(wb):
    # Use the same tolerant lookup as JMO/NP so harmless renames such as
    # "Comments 2026" do not break the feed. Comments are optional: if there is no such
    # tab, publish with no comments and say so. A tab that exists but cannot be read is
    # still a failure (roster_data.json then keeps its previous version).
    ws = find_sheet(wb, "Comments")
    if ws is None:
        print("::warning title=Roster refresh - no Comments tab::No Comments tab was found, "
              "so the Today/Tomorrow view is published without comments.")
        return {}
    comments = {}
    for r in range(2, ws.max_row + 1):
        try:
            dv = ws.cell(row=r, column=1).value
            comment = fmt_code(ws.cell(row=r, column=3).value)
            if isinstance(dv, date) and comment:
                comments[dv.strftime("%Y-%m-%d")] = comment
            elif comment and dv not in (None, ""):
                report_recoverable_error(
                    f"Comments row {r}",
                    f"Skipped comment row {r}: column A is not a valid Excel date ({dv!r})."
                )
        except Exception as exc:
            report_recoverable_error(
                f"Comments row {r}", f"Skipped comment row {r}; other comments will still be extracted.", exc=exc
            )
            traceback.print_exc()
    return comments


# ============================================================
# ED STAFFBOARD TAB -> ed_staffboard.json
# ============================================================

STAFFBOARD_SHIFT_TITLE_RE = re.compile(
    r"\b(DAY|EVENING|EVE|SWING|NIGHT)\s+SHIFT\b", re.IGNORECASE
)
STAFFBOARD_DMY_RE = re.compile(r"(?<!\d)(\d{1,2})[/-](\d{1,2})[/-](20\d{2})(?!\d)")
STAFFBOARD_ISO_RE = re.compile(r"(?<!\d)(20\d{2})-(\d{1,2})-(\d{1,2})(?!\d)")
STAFFBOARD_TIME_RE = re.compile(r"(?<!\d)(\d{3,4})\s*[-–]\s*(\d{3,4})(?!\d)")


def staffboard_cell_text(value, number_format=None):
    """Convert worksheet values to clean display text, respecting zero-padded Excel formats."""
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.strftime("%d/%m/%Y")
    if isinstance(value, date):
        return value.strftime("%d/%m/%Y")
    if isinstance(value, bool):
        return "Yes" if value else "No"
    if isinstance(value, int):
        if number_format and re.fullmatch(r"0+", str(number_format).split(";")[0]):
            return str(value).zfill(len(str(number_format).split(";")[0]))
        return str(value)
    if isinstance(value, float):
        if value.is_integer():
            number = str(int(value))
            if number_format and re.fullmatch(r"0+", str(number_format).split(";")[0]):
                number = number.zfill(len(str(number_format).split(";")[0]))
            return number
        return str(value).rstrip("0").rstrip(".")
    return str(value).replace("\xa0", " ").strip()


def staffboard_parse_date(value):
    """Read an Excel date or common Australian date strings used in shift headings."""
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text_value = staffboard_cell_text(value)
    if not text_value:
        return None

    match = STAFFBOARD_DMY_RE.search(text_value)
    if match:
        day_num, month_num, year_num = map(int, match.groups())
        try:
            return date(year_num, month_num, day_num)
        except ValueError:
            return None

    match = STAFFBOARD_ISO_RE.search(text_value)
    if match:
        year_num, month_num, day_num = map(int, match.groups())
        try:
            return date(year_num, month_num, day_num)
        except ValueError:
            return None

    for fmt in (
        "%A, %B %d, %Y", "%A, %B %d %Y", "%B %d, %Y", "%B %d %Y",
        "%A, %d %B %Y", "%d %B %Y", "%a, %d %b %Y", "%d %b %Y",
    ):
        try:
            return datetime.strptime(text_value, fmt).date()
        except ValueError:
            pass
    return None


def staffboard_shift_key(value):
    text_value = staffboard_cell_text(value)
    match = STAFFBOARD_SHIFT_TITLE_RE.search(text_value)
    if not match:
        return None
    label = match.group(1).strip().lower()
    return "evening" if label in ("evening", "eve") else label


def staffboard_find_nearby_date(ws, row_number, column_number):
    """Find a date heading close above a shift title if the shift title omits its date."""
    candidates = []
    first_row = max(1, row_number - 8)
    first_col = max(1, column_number - 3)
    last_col = min(ws.max_column, column_number + 7)
    for r in range(first_row, row_number + 1):
        for c in range(first_col, last_col + 1):
            value = ws.cell(row=r, column=c).value
            parsed = staffboard_parse_date(value)
            if parsed:
                candidates.append((r, c, parsed))
    if not candidates:
        # Some day banners span a wider merged range than the shift tables.
        for r in range(first_row, row_number + 1):
            for c in range(1, ws.max_column + 1):
                parsed = staffboard_parse_date(ws.cell(row=r, column=c).value)
                if parsed:
                    candidates.append((r, c, parsed))
    if not candidates:
        return None
    candidates.sort(key=lambda item: (item[0], -abs(item[1] - column_number)))
    return candidates[-1][2]


def staffboard_find_table_header(ws, title_row, title_col):
    """Locate the Role / Name / DECT-Pager headings in the same panel as a shift title.

    Search all nearby candidate header rows and select the closest horizontal
    panel. The previous implementation returned the first row containing any
    Role/Name headings, which could select the neighbouring panel when the
    two lower shift panels shared a header row.
    """
    candidates = []
    max_search_row = min(ws.max_row, title_row + 12)
    for r in range(title_row + 1, max_search_row + 1):
        role_cols, name_cols, pager_cols, zone_cols = [], [], [], []
        for c in range(1, ws.max_column + 1):
            value = staffboard_cell_text(ws.cell(row=r, column=c).value)
            compact = re.sub(r"[^a-z0-9]+", "", value.lower())
            if compact in ("role", "roles"):
                role_cols.append(c)
            elif compact in ("name", "staffname"):
                name_cols.append(c)
            elif "dect" in compact or "pager" in compact:
                pager_cols.append(c)
            elif compact == "zone":
                zone_cols.append(c)

        for role_col in role_cols:
            later_names = [c for c in name_cols if c > role_col]
            if not later_names:
                continue
            name_col = min(later_names, key=lambda c: c - role_col)
            later_pagers = [c for c in pager_cols if c > name_col]
            pager_col = min(later_pagers, key=lambda c: c - name_col) if later_pagers else name_col + 1
            explicit_zones = [c for c in zone_cols if c < role_col]
            zone_col = max(explicit_zones) if explicit_zones else role_col - 1
            if zone_col < 1:
                zone_col = role_col

            # A panel's Role/Name columns should be close to its title anchor.
            # Prefer a complete header (including pager), then the nearest panel,
            # and finally the nearest row below the title.
            horizontal_distance = min(
                abs(title_col - zone_col),
                abs(title_col - role_col),
                abs(title_col - name_col),
            )
            if horizontal_distance > 10:
                continue
            score = (
                horizontal_distance * 100
                + (0 if later_pagers else 20)
                + (r - title_row)
            )
            candidates.append((score, r, zone_col, role_col, name_col, pager_col))

    if not candidates:
        return None

    _, r, zone_col, role_col, name_col, pager_col = min(candidates)
    return {
        "row": r,
        "zone_col": zone_col,
        "role_col": role_col,
        "name_col": name_col,
        "pager_col": pager_col,
        "start_col": min(zone_col, role_col, name_col, pager_col),
        "end_col": max(zone_col, role_col, name_col, pager_col),
    }


def staffboard_time_between_rows(ws, title_row, header_row, start_col, end_col):
    for r in range(title_row + 1, header_row):
        for c in range(start_col, end_col + 1):
            value = staffboard_cell_text(ws.cell(row=r, column=c).value)
            match = STAFFBOARD_TIME_RE.search(value)
            if match:
                return f"{match.group(1)}-{match.group(2)}"
    return ""


def staffboard_extract_shift_rows(ws, shift_info, all_shift_headers):
    header = staffboard_find_table_header(ws, shift_info["row"], shift_info["col"])
    if header is None:
        raise RuntimeError(
            f"Could not find the Role / Name / DECT-Pager header for "
            f"{shift_info['title']} on row {shift_info['row']}."
        )

    # The next shift title in the same left/right panel marks the end of this table.
    # Allow a one-column offset because merged headings can begin just outside the grid.
    next_header_rows = [
        h["row"] for h in all_shift_headers
        if h["row"] > header["row"]
        and header["start_col"] - 2 <= h["col"] <= header["end_col"] + 2
    ]
    block_end = min(next_header_rows) if next_header_rows else ws.max_row + 1

    # The comments box sits below the lower-left panel; it is not part of the shift table.
    for r in range(header["row"] + 1, block_end):
        found_comments_label = any(
            staffboard_cell_text(ws.cell(row=r, column=c).value).strip().lower().startswith("comments")
            for c in range(max(1, header["start_col"] - 1), min(ws.max_column, header["end_col"] + 1) + 1)
        )
        if found_comments_label:
            block_end = r
            break

    time_text = staffboard_time_between_rows(
        ws, shift_info["row"], header["row"], header["start_col"], header["end_col"]
    )

    sections = []
    section_lookup = {}
    current_zone = ""
    for r in range(header["row"] + 1, block_end):
        try:
            zone_cell = ws.cell(row=r, column=header["zone_col"])
            role_cell = ws.cell(row=r, column=header["role_col"])
            name_cell = ws.cell(row=r, column=header["name_col"])
            pager_cell = ws.cell(row=r, column=header["pager_col"])
            zone_text = staffboard_cell_text(zone_cell.value, zone_cell.number_format)
            role_text = staffboard_cell_text(role_cell.value, role_cell.number_format)
            name_text = staffboard_cell_text(name_cell.value, name_cell.number_format)
            pager_text = staffboard_cell_text(pager_cell.value, pager_cell.number_format)

            if zone_text:
                current_zone = zone_text
            if not any((role_text, name_text, pager_text)):
                continue

            section_name = current_zone or "Other"
            if section_name not in section_lookup:
                section = {"name": section_name, "entries": []}
                section_lookup[section_name] = section
                sections.append(section)
            section_lookup[section_name]["entries"].append({
                "role": role_text,
                "name": name_text,
                "pager": pager_text,
            })
        except Exception as exc:
            report_recoverable_error(
                f"ED Staffboard row {r}",
                f"Skipped malformed entry row {r}; other staffboard entries will still be extracted.",
                exc=exc,
            )
            traceback.print_exc()

    return {
        "key": shift_info["key"],
        "title": shift_info["title"],
        "time": time_text,
        "sections": sections,
    }


def staffboard_extract_comments(ws, shift_headers):
    comments_by_date = {}
    for row in range(1, ws.max_row + 1):
        for col in range(1, ws.max_column + 1):
            raw = staffboard_cell_text(ws.cell(row=row, column=col).value)
            if not raw.lower().startswith("comments"):
                continue

            previous_headers = [h for h in shift_headers if h["row"] <= row and h.get("date")]
            if not previous_headers:
                continue
            nearest = max(previous_headers, key=lambda h: h["row"])
            date_key = nearest["date"].isoformat()
            pieces = []
            if ":" in raw:
                inline_text = raw.split(":", 1)[1].strip()
                if inline_text:
                    pieces.append(inline_text)

            next_date_header_rows = [
                h["row"] for h in shift_headers
                if h["row"] > row and h.get("date") != nearest["date"]
            ]
            stop_row = min(next_date_header_rows) if next_date_header_rows else min(ws.max_row + 1, row + 5)
            for r in range(row + 1, min(stop_row, row + 6)):
                for c in range(1, ws.max_column + 1):
                    value = staffboard_cell_text(ws.cell(row=r, column=c).value)
                    if value and not value.lower().startswith("comments"):
                        pieces.append(value)
            comment = "\n".join(dict.fromkeys(pieces)).strip()
            if comment:
                prior = comments_by_date.get(date_key, "")
                comments_by_date[date_key] = "\n".join(x for x in (prior, comment) if x)
    return comments_by_date


def extract_ed_staffboard(wb):
    """Extract the live Today / Tomorrow layout from the ED Staffboard worksheet."""
    ws = find_sheet(wb, "ED Staffboard", required=True)
    shift_headers = []

    for row in ws.iter_rows():
        for cell in row:
            key = staffboard_shift_key(cell.value)
            if not key:
                continue
            raw_title = staffboard_cell_text(cell.value)
            parsed_date = staffboard_parse_date(cell.value)
            if parsed_date is None:
                parsed_date = staffboard_find_nearby_date(ws, cell.row, cell.column)
            if parsed_date is None:
                raise RuntimeError(
                    f"Could not identify the date for {raw_title!r} at "
                    f"{cell.coordinate} on tab {ws.title!r}."
                )
            display_title = {
                "day": "Day Shift", "evening": "Evening Shift",
                "swing": "Swing Shift", "night": "Night Shift",
            }[key]
            shift_headers.append({
                "row": cell.row,
                "col": cell.column,
                "key": key,
                "date": parsed_date,
                "title": display_title,
                "raw_title": raw_title,
            })

    if not shift_headers:
        raise RuntimeError(
            f"No Day / Evening / Swing / Night Shift headings were found on tab {ws.title!r}."
        )

    # Avoid duplicate detections from cells that repeat a heading in the same panel.
    unique_headers = {}
    for item in shift_headers:
        unique_headers[(item["row"], item["col"], item["key"], item["date"])] = item
    shift_headers = sorted(unique_headers.values(), key=lambda h: (h["row"], h["col"]))

    days_by_date = {}
    for item in shift_headers:
        date_key = item["date"].isoformat()
        day = days_by_date.setdefault(date_key, {
            "date": date_key,
            "label": f"{item['date']:%A}, {item['date'].day} {item['date']:%B %Y}",
            "comments": "",
            "shifts": [],
        })
        try:
            day["shifts"].append(staffboard_extract_shift_rows(ws, item, shift_headers))
        except Exception as exc:
            # This is an optional page. A structural problem should preserve the
            # previous JSON rather than silently publish a partial staffboard.
            raise RuntimeError(
                f"Unable to extract {item['title']} for {date_key}: {exc}"
            ) from exc

    # The Staffboard Comments box is intentionally not published. Its nearby
    # cells can contain roster entries from the adjacent panel, so scanning
    # below the label can incorrectly copy staff names into the comments field.
    for day in days_by_date.values():
        day["comments"] = ""

    ordered_days = [days_by_date[key] for key in sorted(days_by_date)]
    if not ordered_days:
        raise RuntimeError(f"No dated shifts were extracted from ED Staffboard tab {ws.title!r}.")

    if len(ordered_days) > 2:
        print(
            f"::warning title=Roster refresh - ED Staffboard has extra dates::"
            f"Found {len(ordered_days)} dates; publishing the first two in date order."
        )
        ordered_days = ordered_days[:2]
    elif len(ordered_days) == 1:
        print(
            "::warning title=Roster refresh - ED Staffboard only has one date::"
            "Only one dated staffboard panel was found; publishing that date."
        )

    expected_shifts = {"day", "evening", "swing", "night"}
    for day in ordered_days:
        present = {shift["key"] for shift in day["shifts"]}
        missing = expected_shifts - present
        if missing:
            print(
                f"::warning title=Roster refresh - ED Staffboard incomplete day::"
                f"{day['date']} is missing shift panel(s): {', '.join(sorted(missing))}."
            )
        day["shifts"].sort(key=lambda shift: ("day", "evening", "swing", "night").index(shift["key"]))

    return {
        "updated_at": datetime.now(MELBOURNE_TZ).strftime("%Y-%m-%d %H:%M %Z"),
        "days": ordered_days,
    }


# ============================================================
# MAIN
# ============================================================

def run_step(label, func, critical=False):
    """Run a named step and emit a GitHub Actions error annotation on failure.

    Annotations are shown in the run's summary at the top. Critical failures
    are re-raised; optional-page failures return (False, None) so dependent
    output files can be left untouched while the core swap feed still updates.
    """
    try:
        return True, func()
    except Exception as e:
        tb = traceback.extract_tb(e.__traceback__)
        # Prefer a line in this script over a line inside an imported library.
        own_file = os.path.abspath(__file__)
        own_frames = [frame for frame in tb if os.path.abspath(frame.filename) == own_file]
        frame = own_frames[-1] if own_frames else (tb[-1] if tb else None)
        where = (f"{os.path.basename(frame.filename)} line {frame.lineno} in {frame.name}"
                 if frame else "line unknown")
        message = f"{label}: {type(e).__name__}: {e} ({where})"
        # Escape workflow-command control characters so arbitrary exception
        # messages cannot corrupt the GitHub Actions annotation.
        message = message.replace("%", "%25").replace("\r", "%0D").replace("\n", "%0A")
        print(f"::error title=Roster refresh - {label} failed::{message}")
        traceback.print_exc()
        if critical:
            raise
        return False, None


def stage_json(path, obj, **kwargs):
    """Serialize to a temporary file in the destination directory.

    Nothing published is overwritten until all core output files have been
    serialized successfully. os.replace() then publishes each file atomically.
    """
    directory = os.path.dirname(os.path.abspath(path))
    basename = os.path.basename(path)
    fd, temp_path = tempfile.mkstemp(prefix=f".{basename}.", suffix=".tmp", dir=directory)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as stream:
            json.dump(obj, stream, **kwargs)
            stream.flush()
            os.fsync(stream.fileno())
        return temp_path
    except Exception:
        try:
            os.unlink(temp_path)
        except OSError:
            pass
        raise


def main():
    # All core-feed steps are critical and occur before any published JSON is
    # replaced. If a core step fails, the old files remain intact.
    print("Fetching access token...")
    _, access_token = run_step("Fetch Microsoft access token", get_access_token, critical=True)

    print("Downloading roster workbook...")
    _, file_bytes = run_step("Download roster workbook", lambda: download_roster(access_token), critical=True)

    print("Loading roster workbook...")
    _, wb = run_step("Load roster workbook", lambda: openpyxl.load_workbook(file_bytes, data_only=True), critical=True)

    print("Workbook tabs for this run:")
    for tab_name in wb.sheetnames:
        print(f"  - {tab_name}")

    # CORE FEED: a failure reading consultant/registrar tabs or building
    # my_roster.json stops the run before any output files are published.
    print("Extracting consultant periods...")
    _, consultant_periods = run_step(
        "Extract consultant tabs", lambda: extract_all_consultants(wb), critical=True
    )
    print(f"  {len(consultant_periods)} periods found")

    print("Extracting registrar terms...")
    _, registrar_periods = run_step(
        "Extract registrar tabs", lambda: extract_all_registrars(wb), critical=True
    )
    print(f"  {len(registrar_periods)} terms found")

    print("Building My Roster (per-person) view...")
    _, my_roster_data = run_step(
        "Build my_roster.json",
        lambda: build_my_roster_data(consultant_periods, registrar_periods),
        critical=True,
    )
    print(f"  {len(my_roster_data)} people with recent/upcoming shifts")

    # Other-page feeds are optional: failures get a red annotation, preserve
    # all output files that depend on that source, and don't block my_roster.json.
    print("Extracting AMP tab...")
    ok_amp, amp2026_people = run_step("Extract AMP tab", lambda: extract_amp2026(wb))
    if ok_amp:
        print(f"  {len(amp2026_people)} AMPs")

    print("Extracting JMO tab...")
    ok_jmo, jmo_people = run_step("Extract JMO tab", lambda: extract_jmo(wb))
    if ok_jmo:
        print(f"  {len(jmo_people)} JMOs")

    print("Extracting NP tab...")
    ok_np, np_people = run_step("Extract NP tab", lambda: extract_np(wb))
    if ok_np:
        print(f"  {len(np_people)} NPs")

    print("Extracting Comments tab...")
    ok_comments, comments = run_step("Extract Comments tab", lambda: extract_comments(wb))
    if ok_comments:
        print(f"  {len(comments)} dated comments found")

    print("Extracting ED Staffboard tab...")
    ok_staffboard, staffboard_data = run_step(
        "Extract ED Staffboard tab", lambda: extract_ed_staffboard(wb)
    )
    if ok_staffboard:
        print(f"  {len(staffboard_data.get('days', []))} dates in ED Staffboard")

    data = weekly_data = amp_roster_data = None

    # roster_data.json depends on every optional source, including Comments.
    if ok_jmo and ok_np and ok_amp and ok_comments:
        print("Building today/tomorrow view...")
        _, data = run_step(
            "Build roster_data.json",
            lambda: build_today_data(
                consultant_periods, registrar_periods, jmo_people, np_people,
                amp2026_people, comments,
            ),
        )
    else:
        missing = [name for ok, name in (
            (ok_jmo, "JMO"), (ok_np, "NP"), (ok_amp, "AMP"), (ok_comments, "Comments")
        ) if not ok]
        print(f"  Keeping previous roster_data.json because these source steps failed: {', '.join(missing)}")

    # Weekly Allocations depends on AMP, JMO and NP, but not Comments.
    if ok_jmo and ok_np and ok_amp:
        print("Building Weekly Allocations view...")
        _, weekly_data = run_step(
            "Build weekly_allocations.json",
            lambda: build_weekly_data(
                consultant_periods, registrar_periods, jmo_people, np_people, amp2026_people
            ),
        )
        if weekly_data is not None:
            print(f"  {len(weekly_data)} weeks")
    else:
        missing = [name for ok, name in ((ok_jmo, "JMO"), (ok_np, "NP"), (ok_amp, "AMP")) if not ok]
        print(f"  Keeping previous weekly_allocations.json because these source steps failed: {', '.join(missing)}")

    # The AMP roster page depends only on the AMP source.
    if ok_amp:
        print("Building amp_roster.json...")
        _, amp_roster_data = run_step(
            "Build amp_roster.json", lambda: build_amp_roster_data(amp2026_people)
        )
    else:
        print("  Keeping previous amp_roster.json because AMP extraction failed")

    outputs = [
        ("consultant_roster.json", consultant_periods, {"separators": (",", ":")}, True),
        ("registrar_roster.json", registrar_periods, {"separators": (",", ":")}, True),
        ("my_roster.json", my_roster_data, {"separators": (",", ":")}, True),
        ("roster_data.json", data, {"indent": 2}, False),
        ("weekly_allocations.json", weekly_data, {"separators": (",", ":")}, False),
        ("amp_roster.json", amp_roster_data, {"separators": (",", ":")}, False),
        ("ed_staffboard.json", staffboard_data if ok_staffboard else None, {"indent": 2}, False),
    ]

    # Stage all JSON first. A staging/serialization error on any core file is
    # critical and therefore happens before *any* published file is replaced.
    staged, kept, written = [], [], []
    try:
        for path, obj, kwargs, is_core in outputs:
            if obj is None:
                kept.append(path)
                continue
            ok, temp_path = run_step(
                f"Prepare {path}", lambda p=path, o=obj, k=kwargs: stage_json(p, o, **k),
                critical=is_core,
            )
            if ok:
                staged.append((path, temp_path, is_core))
            else:
                kept.append(path)

        # Publish core outputs first, then optional-page outputs. Each individual
        # replacement is atomic; optional publish failures leave the old file in place.
        for path, temp_path, is_core in staged:
            ok, _ = run_step(
                f"Publish {path}", lambda t=temp_path, p=path: os.replace(t, p),
                critical=is_core,
            )
            if ok:
                written.append(path)
            else:
                kept.append(path)
    finally:
        for _, temp_path, _ in staged:
            try:
                if os.path.exists(temp_path):
                    os.unlink(temp_path)
            except OSError:
                pass

    if kept:
        print(f"::warning title=Roster refresh - some files were not updated::Kept the previous version of: {', '.join(kept)}. "
              "See the red error annotations above for the reason.")
    print(f"Done. Wrote {len(written)} of {len(outputs)} data files: {', '.join(written) or 'none'}.")


if __name__ == "__main__":
    main()
