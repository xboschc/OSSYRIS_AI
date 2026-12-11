"""Shared functions of the OSSYRIS parameters questionnaire.

Shared by several VS Code projects. Each project has its own KoboToolbox folder (KTB),
holding the master workbook OSSYRIS*_2_dataextraction_*_v??.xlsx and, in
versions/SR_parameters_data/, the CSV copy, the draft of unsaved edits and the backups.
The project in use is given by OSSYRIS_PROJECT, or by current_project.txt (written by
OSSYRIS_parameters_server.ps1 when the questionnaire is opened from a project).

Reference data: sheet 'OSSYRIS' (first sheet) of the master workbook, one row per parameter.
Columns are found by their header name, in any order (REQUIRED ones must exist; Sections_AI
is optional and never shown). ID is a three-digit number (001, 002...).
Access: 'editable', 'read-only' (shown but locked) or 'hidden' (not shown in the questionnaire);
in the workbook it is a formula (read-only when the Value cell is a formula) or typed by hand.
Formula (not a sheet column) is added when reading: the formula of the Value cell, if any.
It is created once from sheet 'OSSYRIS_0' (Setup/create_OSSYRIS_sheet.py, Setup/ossyris_setup.py).
Reading uses openpyxl (read-only); every write goes THROUGH EXCEL (COM), so the workbook
(data validations, formulas, everything else) stays intact.
OSSYRIS_parameters.csv is an automatic copy of the sheet, rewritten after every save.
"""
import os
import re
import shutil
import warnings
from io import BytesIO
from contextlib import contextmanager
from datetime import datetime
from pathlib import Path

import openpyxl
import pandas as pd

HERE = Path(__file__).resolve().parent              # shared code folder (Python/01_SR_Parameters_LocalWebApp)
CURRENT = HERE / "current_project.txt"               # KTB folder of the last project opened
DATA_SUBDIR = Path("versions") / "SR_parameters_data"
SHEET = "OSSYRIS"
SOURCE_SHEET = "OSSYRIS_0"
COLUMNS = ["ID", "Section", "Parameter", "Value", "Sections_AI", "Type", "Options",
           "Access", "Comment", "Last_modified"]                 # layout of a new sheet
REQUIRED = [c for c in COLUMNS if c != "Sections_AI"]
NEVER_SHOWN = ["Sections_AI"]
TYPES = ["text", "longtext", "number", "select"]
ACCESS = ["editable", "read-only", "hidden"]


def stamp():
    return datetime.now().strftime("%Y%m%d_%H%M")


def fmt(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


def project_dir(project=None):
    """KTB folder of the project: argument, else OSSYRIS_PROJECT, else current_project.txt."""
    if not project and os.environ.get("OSSYRIS_WORKBOOK"):
        return Path(os.environ["OSSYRIS_WORKBOOK"]).resolve().parent
    project = project or os.environ.get("OSSYRIS_PROJECT")
    if not project and CURRENT.exists():
        project = CURRENT.read_text(encoding="utf-8-sig").strip()
    if not project:
        raise FileNotFoundError("No project given: open the questionnaire from a VS Code "
                                "project (SR parameters button) or set OSSYRIS_PROJECT.")
    return Path(project).resolve()


def find_workbook(project=None):
    """Master workbook in the top level of the project's KTB folder (newest
    OSSYRIS*_v??.xlsx that is not *_AI_v??.xlsx; the versions folder is not searched).
    Can be overridden with the environment variable OSSYRIS_WORKBOOK."""
    if os.environ.get("OSSYRIS_WORKBOOK"):
        return Path(os.environ["OSSYRIS_WORKBOOK"]).resolve()
    folder = project_dir(project)
    cands = [p for p in folder.glob("OSSYRIS*_v[0-9][0-9].xlsx")
             if not re.search(r"_AI_v\d{2}\.xlsx$", p.name) and not p.name.startswith("~$")]
    if not cands:
        raise FileNotFoundError(f"No OSSYRIS_*_v??.xlsx workbook found in {folder}")
    return max(cands, key=lambda p: p.name)


def data_dir(xlsx):
    """<KTB folder>/versions/SR_parameters_data of the workbook (created if needed)."""
    d = Path(xlsx).resolve().parent / DATA_SUBDIR
    d.mkdir(parents=True, exist_ok=True)
    return d


def csv_path(xlsx):
    return data_dir(xlsx) / "OSSYRIS_parameters.csv"


def draft_path(xlsx):
    return data_dir(xlsx) / "OSSYRIS_parameters_draft.json"


def backups_dir(xlsx):
    return data_dir(xlsx) / "OSSYRIS_parameters_backups"


# ------------------------------------------------------------------ reading
def _sheet_rows(data, values):
    with warnings.catch_warnings():          # openpyxl warns about Excel-only dropdowns (x14)
        warnings.simplefilter("ignore")
        wb = openpyxl.load_workbook(BytesIO(data), read_only=True, data_only=values)
        try:
            if SHEET not in wb.sheetnames:
                raise KeyError(f"Sheet '{SHEET}' not found; "
                               "create it with Setup/create_OSSYRIS_sheet.py")
            return [list(r) for r in wb[SHEET].iter_rows(values_only=True)]
        finally:
            wb.close()


def header_map(header):
    """{column name: 0-based position} from the header row; checks the required columns."""
    pos = {fmt(h).strip(): i for i, h in enumerate(header) if fmt(h).strip()}
    missing = [c for c in REQUIRED if c not in pos]
    if missing:
        raise ValueError(f"Sheet '{SHEET}' lacks column(s): {', '.join(missing)}")
    return pos


def read_params(xlsx):
    """The parameters table of sheet OSSYRIS as a DataFrame of strings (cached values of
    formulas, as last calculated by Excel), plus column Formula (formula of the Value cell)."""
    # read from memory: never keeps the workbook file open (Excel must be able to save it)
    data = Path(xlsx).read_bytes()
    rows, raw = _sheet_rows(data, True), _sheet_rows(data, False)
    pos = header_map(rows[0])
    cols = sorted(REQUIRED + [c for c in NEVER_SHOWN if c in pos], key=pos.get)  # sheet order
    recs = []
    for r, f in zip(rows[1:], raw[1:]):
        if not r or r[pos["ID"]] in (None, ""):
            continue
        rec = {c: fmt(r[pos[c]] if pos[c] < len(r) else None) for c in cols}
        fv = f[pos["Value"]] if pos["Value"] < len(f) else None
        rec["Formula"] = fv if isinstance(fv, str) and fv.startswith("=") else ""
        recs.append(rec)
    df = pd.DataFrame(recs, columns=cols + ["Formula"])
    a = df.Access.str.strip().str.lower()
    df["Access"] = a.where(a.isin(ACCESS), "editable")
    return df


def export_csv(df, xlsx):
    df.drop(columns="Formula", errors="ignore").to_csv(csv_path(xlsx), index=False,
                                                        encoding="utf-8-sig")


def backup_workbook(xlsx):
    folder = backups_dir(xlsx)
    folder.mkdir(exist_ok=True)
    dst = folder / f"{Path(xlsx).stem}_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    shutil.copy2(xlsx, dst)
    return dst


# ------------------------------------------------------------------ Excel (COM)
@contextmanager
def excel_workbook(xlsx, save=True):
    """Open the workbook through Excel. If it is already open in a running Excel, that
    copy is used (and saved); otherwise a hidden Excel opens, saves and closes it."""
    import pythoncom
    import pywintypes
    import win32com.client as win32

    xlsx = os.path.normcase(str(Path(xlsx).resolve()))
    pythoncom.CoInitialize()
    app = wb = None
    own_app = own_wb = False
    try:
        try:
            app = win32.GetActiveObject("Excel.Application")
            for w in app.Workbooks:
                if os.path.normcase(w.FullName) == xlsx:
                    wb = w
                    break
        except pywintypes.com_error:
            app = None
        if wb is None:
            app = win32.DispatchEx("Excel.Application")
            own_app = True
            app.Visible = False
            app.DisplayAlerts = False
            app.ScreenUpdating = False
            wb = app.Workbooks.Open(xlsx, 0, False)      # UpdateLinks=0, ReadOnly=False
            own_wb = True
            if wb.ReadOnly:
                raise PermissionError("The workbook is locked (open in another Excel "
                                      "window/user, or being synced). Close it and retry.")
        # Manual calculation while writing: the workbook has volatile formulas (NOW, CELL)
        # and thousands of dependants, so automatic mode recalculates after every cell.
        prev_calc = app.Calculation
        app.Calculation = -4135                          # xlCalculationManual
        try:
            yield wb
        finally:
            app.Calculation = prev_calc                  # restores mode, recalculates once
        if save:
            wb.Save()
    finally:
        try:
            if own_wb and wb is not None:
                wb.Close(False)
        finally:
            if own_app and app is not None:
                app.Quit()
            wb = app = None
            pythoncom.CoUninitialize()


def _set_value(cell, value, kind):
    """Write one Value cell: numbers as numbers, everything else as literal text
    (text format, so '=…', '00123' or '1/2' are not converted by Excel)."""
    if kind == "number" and value.strip():
        num = float(value)
        cell.NumberFormat = "General"
        cell.Value = int(num) if num.is_integer() else num
    else:
        cell.NumberFormat = "@"
        cell.Value = value


def _set_validation(cell, kind, options):
    """Excel dropdown on a Value cell for 'select' parameters."""
    try:
        cell.Validation.Delete()
    except Exception:
        pass
    opts = [o.strip() for o in str(options).split("|") if o.strip()]
    if kind == "select" and opts:
        intl = cell.Application.International              # COM returns all settings
        sep = intl[4] if isinstance(intl, tuple) else ","  # index 5 = xlListSeparator
        cell.Validation.Add(3, 1, 1, sep.join(opts))       # xlValidateList, Stop, Between
        cell.Validation.IgnoreBlank = True
        cell.Validation.InCellDropdown = True


def _col_map(ws):
    """{column name: column letter} from the header row of the sheet (through Excel)."""
    last = ws.Cells(1, ws.Columns.Count).End(-4159).Column     # xlToLeft
    names = ws.Range(ws.Cells(1, 1), ws.Cells(1, last)).Value[0]
    pos = header_map(names)
    from openpyxl.utils import get_column_letter
    return {c: get_column_letter(i + 1) for c, i in pos.items()}


def _row_map(ws):
    last = ws.Cells(ws.Rows.Count, 1).End(-4162).Row       # xlUp
    ids = ws.Range(f"A1:A{last}").Value
    return {fmt(r[0]): i + 1 for i, r in enumerate(ids) if r[0] not in (None, "")}


def write_values(xlsx, changes, types):
    """changes: {ID: new value}; types: {ID: Type}. Also stamps Last_modified."""
    ts = stamp()
    with excel_workbook(xlsx) as wb:
        ws = wb.Worksheets(SHEET)
        rows = _row_map(ws)
        missing = [i for i in changes if i not in rows]
        if missing:
            raise KeyError("IDs not found in sheet OSSYRIS: " + ", ".join(missing))
        col = _col_map(ws)
        for pid, value in changes.items():
            r = rows[pid]
            _set_value(ws.Range(f"{col['Value']}{r}"), value, types.get(pid, "text"))
            c = ws.Range(f"{col['Last_modified']}{r}")
            c.NumberFormat = "@"
            c.Value = ts


STRUCTURE = ["Section", "Parameter", "Type", "Options", "Comment"]   # Access: workbook formula


def write_structure(xlsx, df_new, revalidate=()):
    """Writes Section/Parameter/Type/Options/Comment of the rows in df_new. The Excel dropdown
    of the Value cell is rebuilt only for IDs in revalidate (Type or Options changed), so
    dropdowns defined in Excel (e.g. linked to sheet 'choices') are otherwise kept."""
    with excel_workbook(xlsx) as wb:
        ws = wb.Worksheets(SHEET)
        rows, col = _row_map(ws), _col_map(ws)
        for rec in df_new.itertuples(index=False):
            r = rows.get(rec.ID)
            if r is None:
                continue
            for name in STRUCTURE:
                c = ws.Range(f"{col[name]}{r}")
                c.NumberFormat = "@"
                c.Value = getattr(rec, name)
            if rec.ID in revalidate:
                _set_validation(ws.Range(f"{col['Value']}{r}"), rec.Type, rec.Options)


# ------------------------------------------------------------------ reviewers
# Reviewers = the KoboToolbox pulldata file <KTB folder>/Media/<project>_0a_Management.csv,
# where <project> is the KTB folder name without its leading two digits and '_'
# (20_OSSYRIS_AI -> OSSYRIS_AI_0a_Management.csv). Its columns are taken from the file itself.
REV_LABELS = {"SQN_REL_start": "Relevance start", "SQN_REL_end": "Relevance end",
              "SQN_INC_start": "Inclusion start", "SQN_INC_end": "Inclusion end",
              "SQN_DATA_start": "Data extraction start", "SQN_DATA_end": "Data extraction end",
              "Type": "Access"}                     # labels shown instead of the CSV field names
SQN_COLS = [c for c in REV_LABELS if c.startswith("SQN_")]
SQN_PAIRS = [("SQN_REL_start", "SQN_REL_end"), ("SQN_INC_start", "SQN_INC_end"),
             ("SQN_DATA_start", "SQN_DATA_end")]
TEAMS = ["A", "B", "Coordination"]
ROLES = ["Reviewer", "Coordinator"]
SHOWN = ["shown", "hidden"]
CHOICES = {"Team": TEAMS, "Role": ROLES, "Type": SHOWN}       # dropdown columns
EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")


def reviewer_columns(file_columns):
    """Columns of the reviewers table: those of the file, plus Email (after Name) if missing."""
    cols = list(file_columns)
    if "Email" not in cols:
        cols.insert(cols.index("Name") + 1 if "Name" in cols else len(cols), "Email")
    return cols


def management_csv(project=None):
    """<KTB folder>/Media/<project name without 'NN_'>_0a_Management.csv"""
    folder = project_dir(project)
    return folder / "Media" / f"{re.sub(r'^[0-9]{2}_', '', folder.name)}_0a_Management.csv"


def read_reviewers(path):
    """The management CSV as a DataFrame of strings, columns as in the file."""
    return pd.read_csv(path, dtype=str, keep_default_na=False, encoding="utf-8-sig")


def check_reviewers(df):
    """List of problems (empty = valid)."""
    problems = []
    if "User" in df.columns:
        users = df.User.str.strip()
        if (users == "").any():
            problems.append("User missing in row(s) "
                            + ", ".join(str(i + 1) for i in df.index[users == ""]))
        dup = sorted(set(users[users.duplicated() & (users != "")]))
        if dup:
            problems.append("User repeated: " + ", ".join(dup))
    for i, r in df.reset_index(drop=True).iterrows():
        who = r.get("User") or r.get("Name") or f"row {i + 1}"
        for col, allowed in CHOICES.items():
            if col in df.columns and r[col] and r[col] not in allowed:
                problems.append(f"{who}: {REV_LABELS.get(col, col)} must be {' / '.join(allowed)}")
        if "Email" in df.columns and r["Email"] and not EMAIL_RE.match(r["Email"]):
            problems.append(f"{who}: invalid email '{r['Email']}'")
        for a, b in SQN_PAIRS:
            if a not in df.columns or b not in df.columns:
                continue
            vals = []
            for c in (a, b):
                v = str(r[c]).strip()
                if v and not v.isdigit():
                    problems.append(f"{who}: {REV_LABELS[c]} must be a whole number")
                vals.append(int(v) if v.isdigit() else None)
            if None not in vals and vals[0] > vals[1]:
                problems.append(f"{who}: {REV_LABELS[a]} is after {REV_LABELS[b]}")
    return problems


def write_reviewers(path, df):
    """Rewrites the management CSV in its own format (no BOM, CRLF, columns in file order),
    after a dated copy in the backups folder of the project's workbook."""
    path = Path(path)
    import csv
    backup = backups_dir(find_workbook(path.parent.parent))
    backup.mkdir(parents=True, exist_ok=True)
    if path.exists():
        shutil.copy2(path, backup / f"{path.stem}_{datetime.now():%Y%m%d_%H%M%S}{path.suffix}")
    tmp = path.with_suffix(".tmp")
    with open(tmp, "w", encoding="utf-8", newline="") as f:
        w = csv.writer(f, lineterminator="\r\n")
        w.writerow(df.columns)
        w.writerows(df.astype(str).values.tolist())
    os.replace(tmp, path)
