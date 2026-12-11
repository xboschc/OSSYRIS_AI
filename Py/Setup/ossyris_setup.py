"""Set-up code of the OSSYRIS parameters questionnaire (not needed to run it day to day).

Builds the parameters table from the layout of sheet 'OSSYRIS_0', creates sheet 'OSSYRIS'
(first sheet) through Excel, and one-time upgrades of an existing sheet: IDs renumbered
001, 002... and dropdowns of colour names (hidden sheet OSSYRIS_lists, name 'Colours').
Used by Setup/create_OSSYRIS_sheet.py and by the app's "Create sheet" button (shown only
when a workbook has no sheet OSSYRIS yet).
"""
import re
import sys
import warnings
import zipfile
from io import BytesIO
from pathlib import Path

import openpyxl
import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))     # the app folder
from ossyris_params import (COLUMNS, SHEET, SOURCE_SHEET, excel_workbook, fmt,  # noqa: E402
                            _col_map, _row_map, _set_validation, _set_value)

VALUE_COLS = ["D", "E", "F"]                         # value cells of the source sheet
WIDTHS = [6, 24, 42, 48, 16, 10, 34, 11, 42, 15]      # in the order of COLUMNS


# ------------------------------------------------------------------ building from OSSYRIS_0
def _expand_sqref(sqref):
    from openpyxl.utils import get_column_letter, range_boundaries
    cells = []
    for part in sqref.split():
        c1, r1, c2, r2 = range_boundaries(part)
        cells += [f"{get_column_letter(c)}{r}" for c in range(c1, c2 + 1)
                  for r in range(r1, r2 + 1)]
    return cells


def _list_values(formula, wb_values, sheet_name):
    if formula.startswith('"'):
        return [x.strip() for x in formula.strip('"').split(",") if x.strip()]
    ref = formula.lstrip("=")
    sheet, rng = (ref.rsplit("!", 1) if "!" in ref else (sheet_name, ref))
    sheet = sheet.strip("'")
    if sheet not in wb_values.sheetnames:
        return []
    vals = []
    for row in wb_values[sheet][rng.replace("$", "")]:
        for c in (row if isinstance(row, tuple) else (row,)):
            if c.value not in (None, ""):
                vals.append(fmt(c.value))
    return list(dict.fromkeys(vals))


def _read_validations(xlsx, wb_values, sheet_name):
    """Data-validation rules of a sheet, including the x14 rules openpyxl drops."""
    with zipfile.ZipFile(BytesIO(Path(xlsx).read_bytes())) as z:
        parts = {n: z.read(n) for n in z.namelist() if n.endswith(".xml") or n.endswith(".rels")}
    wbx = parts["xl/workbook.xml"].decode("utf-8")
    rels = parts["xl/_rels/workbook.xml.rels"].decode("utf-8")
    rid = re.search(r'<sheet\b[^>]*name="%s"[^>]*r:id="([^"]+)"' % re.escape(sheet_name),
                    wbx).group(1)
    rel = re.search(r'<Relationship\b[^>]*Id="%s"[^>]*>' % rid, rels).group(0)
    target = re.search(r'Target="([^"]+)"', rel).group(1).lstrip("/")
    xml = parts[target if target.startswith("xl/") else "xl/" + target].decode("utf-8")
    rules = {}
    for m in re.finditer(r"<(x14:)?dataValidation\b([^>]*)>(.*?)</(?:x14:)?dataValidation>",
                         xml, re.S):
        attrs, body = m.group(2), m.group(3)
        kind = (re.search(r'\btype="(\w+)"', attrs) or [None, "any"])[1]
        sq = re.search(r'\bsqref="([^"]+)"', attrs) or re.search(r"<xm:sqref>(.*?)</xm:sqref>", body)
        f1 = re.search(r"<(?:x14:)?formula1>(?:<xm:f>)?(.*?)(?:</xm:f>)?</(?:x14:)?formula1>", body, re.S)
        if not sq or kind != "list" or not f1:
            continue
        f1 = f1.group(1).replace("&quot;", '"').replace("&amp;", "&")
        for cell in _expand_sqref(sq.group(1)):
            rules[cell] = _list_values(f1, wb_values, sheet_name)
    return rules


def _guess_type(v):
    if isinstance(v, bool):
        return "text"
    if isinstance(v, (int, float)):
        return "number"
    s = "" if v is None else str(v)
    return "longtext" if len(s) > 80 or "\n" in s else "text"


def build_from_source(xlsx, sheet_name=SOURCE_SHEET):
    """Parameters table built from the layout of sheet OSSYRIS_0 (labels in C,
    values in D/E/F, comments in G, sections in B, until [END] in column A).
    IDs are numbered 001, 002...; Access is set by a formula when the sheet is created."""
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        data = Path(xlsx).read_bytes()
        wv_book = openpyxl.load_workbook(BytesIO(data), data_only=True)
        wf = openpyxl.load_workbook(BytesIO(data))[sheet_name]
    wv = wv_book[sheet_name]
    rows, section, headers = [], "", {}
    for r in range(1, wf.max_row + 1):
        if str(wf[f"A{r}"].value or "").strip().upper() == "[END]":
            break
        b = wf[f"B{r}"].value
        if b not in (None, ""):
            section = str(b).strip()
        label = str(wf[f"C{r}"].value or "").strip() or (str(b).strip() if b else "")
        if label == "Sections":
            headers = {c: fmt(wf[f"{c}{r}"].value) for c in VALUE_COLS}
        g = wf[f"G{r}"].value
        comment = fmt(wv[f"G{r}"].value if isinstance(g, str) and g.startswith("=") else g)
        for col in VALUE_COLS:
            raw = wf[f"{col}{r}"].value
            if raw in (None, ""):
                continue
            is_formula = isinstance(raw, str) and raw.startswith("=")
            val = wv[f"{col}{r}"].value if is_formula else raw
            if label == "Section" and headers.get(col):
                name = f"Section row {r} [{headers[col]}]"
            else:
                name = label if col == "D" else f"{label} [{col}]"
            rows.append({"Source": f"{col}{r}", "Section": section, "Parameter": name,
                         "Value": fmt(val), "Sections_AI": "", "Type": _guess_type(val),
                         "Options": "", "Access": "", "Comment": comment if col == "D" else "",
                         "Last_modified": ""})
    df = pd.DataFrame(rows)
    for cell, opts in _read_validations(xlsx, wv_book, sheet_name).items():
        i = df.index[df.Source == cell]
        if len(i) and opts:
            df.loc[i, ["Type", "Options"]] = ["select", "|".join(opts)]
    df.insert(0, "ID", [f"{i:03d}" for i in range(1, len(df) + 1)])
    return df.drop(columns="Source")[COLUMNS]


def create_sheet(xlsx, df):
    """Creates sheet OSSYRIS as the FIRST sheet of the workbook, through Excel, in the layout
    of COLUMNS; Access is a formula (read-only when the Value cell holds a formula)."""
    with excel_workbook(xlsx) as wb:
        names = [wb.Worksheets(i).Name for i in range(1, wb.Worksheets.Count + 1)]
        if SHEET in names:
            raise FileExistsError(f"Sheet '{SHEET}' already exists in {Path(xlsx).name}")
        ws = wb.Worksheets.Add(wb.Worksheets(1))      # positional Before: keywords are ignored
        ws.Name = SHEET
        n = len(df) + 1
        from openpyxl.utils import get_column_letter
        last = get_column_letter(len(COLUMNS))
        letter = {c: get_column_letter(i + 1) for i, c in enumerate(COLUMNS)}
        v, a = letter["Value"], letter["Access"]
        ws.Range(f"A1:{last}{n}").NumberFormat = "@"
        ws.Range(f"A1:{last}1").Value = tuple(COLUMNS)
        ws.Range(f"A2:{last}{n}").Value = tuple(tuple(r) for r in df[COLUMNS].itertuples(index=False))
        ws.Range(f"{a}2:{a}{n}").NumberFormat = "General"
        ws.Range(f"{a}2:{a}{n}").Formula = f'=IF(ISFORMULA(${v}2), "read-only", "editable")'
        for i, rec in enumerate(df.itertuples(index=False), start=2):
            if rec.Type == "number" and rec.Value.strip():
                _set_value(ws.Range(f"{v}{i}"), rec.Value, "number")
            if rec.Type == "select":
                _set_validation(ws.Range(f"{v}{i}"), rec.Type, rec.Options)
        rng = ws.Range(f"A1:{last}{n}")
        rng.Font.Name = "Times New Roman"
        rng.WrapText = True
        rng.VerticalAlignment = -4160                                 # xlTop
        ws.Range(f"A1:{last}1").Font.Bold = True
        ws.Range(f"A1:{last}1").Interior.Color = 0xD0E040             # turquoise (BGR)
        for i, w in enumerate(WIDTHS, start=1):
            ws.Columns(i).ColumnWidth = w
        rng.AutoFilter()
        ws.Activate()
        ws.Application.ActiveWindow.FreezePanes = False
        ws.Range("A2").Select()
        ws.Application.ActiveWindow.FreezePanes = True
    add_colour_dropdowns(xlsx)


# ------------------------------------------------------------------ one-time upgrades
def renumber_ids(xlsx):
    """Replaces the IDs of sheet OSSYRIS by 001, 002... in row order (text), through Excel.
    Returns {old ID: new ID}."""
    with excel_workbook(xlsx) as wb:
        ws = wb.Worksheets(SHEET)
        rows = _row_map(ws)
        mapping = {}
        for old, r in sorted(rows.items(), key=lambda kv: kv[1]):
            if r == 1:
                continue
            new = f"{r - 1:03d}"
            c = ws.Range(f"A{r}")
            c.NumberFormat = "@"
            c.Value = new
            mapping[old] = new
        return mapping


# Named colours that both R and web browsers understand (CSS names that R's colors() knows).
COLOURS = """aliceblue antiquewhite aquamarine azure beige bisque black blanchedalmond blue
blueviolet brown burlywood cadetblue chartreuse chocolate coral cornflowerblue cornsilk cyan
darkblue darkcyan darkgoldenrod darkgray darkgreen darkgrey darkkhaki darkmagenta
darkolivegreen darkorange darkorchid darkred darksalmon darkseagreen darkslateblue
darkslategray darkslategrey darkturquoise darkviolet deeppink deepskyblue dimgray dimgrey
dodgerblue firebrick floralwhite forestgreen gainsboro ghostwhite gold goldenrod gray green
greenyellow grey honeydew hotpink indianred ivory khaki lavender lavenderblush lawngreen
lemonchiffon lightblue lightcoral lightcyan lightgoldenrodyellow lightgray lightgreen
lightgrey lightpink lightsalmon lightseagreen lightskyblue lightslategray lightslategrey
lightsteelblue lightyellow limegreen linen magenta maroon mediumaquamarine mediumblue
mediumorchid mediumpurple mediumseagreen mediumslateblue mediumspringgreen mediumturquoise
mediumvioletred midnightblue mintcream mistyrose moccasin navajowhite navy oldlace olivedrab
orange orangered orchid palegoldenrod palegreen paleturquoise palevioletred papayawhip
peachpuff peru pink plum powderblue purple red rosybrown royalblue saddlebrown salmon
sandybrown seagreen seashell sienna skyblue slateblue slategray slategrey snow springgreen
steelblue tan thistle tomato turquoise violet wheat white whitesmoke yellow
yellowgreen""".split()
LISTS_SHEET = "OSSYRIS_lists"
COLOUR_NAME = "Colours"


def add_colour_dropdowns(xlsx):
    """Puts the colour names in a hidden sheet OSSYRIS_lists (name 'Colours') and adds a
    dropdown of them to every cell of columns Value and Sections_AI of sheet OSSYRIS that
    holds a colour name. Returns the cells that got the dropdown."""
    with excel_workbook(xlsx) as wb:
        names = [wb.Worksheets(i).Name for i in range(1, wb.Worksheets.Count + 1)]
        last = wb.Worksheets(wb.Worksheets.Count)
        if LISTS_SHEET in names:
            lst = wb.Worksheets(LISTS_SHEET)
            if lst.Index != last.Index:
                lst.Move(None, last)                                  # (Before, After): to the end
        else:
            lst = wb.Worksheets.Add(None, last)     # positional (Before, After): keywords are ignored
            lst.Name = LISTS_SHEET
        n = len(COLOURS) + 1
        lst.Range("A1").Value = COLOUR_NAME
        lst.Range("A1").Font.Bold = True
        lst.Range(f"A2:A{n}").Value = tuple((c,) for c in COLOURS)
        lst.Range(f"A1:A{n}").Font.Name = "Times New Roman"
        try:
            wb.Names(COLOUR_NAME).Delete()
        except Exception:
            pass
        wb.Names.Add(Name=COLOUR_NAME, RefersTo=f"='{LISTS_SHEET}'!$A$2:$A${n}")
        lst.Visible = 0                                               # xlSheetHidden
        ws = wb.Worksheets(SHEET)
        col = _col_map(ws)
        rows = _row_map(ws)
        done = []
        known = set(COLOURS)
        for name in ("Value", "Sections_AI"):
            if name not in col:
                continue
            for r in rows.values():
                if r == 1:
                    continue
                c = ws.Range(f"{col[name]}{r}")
                if fmt(c.Value).strip().lower() in known and not c.HasFormula:
                    try:
                        c.Validation.Delete()
                    except Exception:
                        pass
                    c.Validation.Add(3, 1, 1, f"={COLOUR_NAME}")      # list, stop, between
                    c.Validation.IgnoreBlank = True
                    c.Validation.InCellDropdown = True
                    done.append(f"{col[name]}{r}")
        return done
