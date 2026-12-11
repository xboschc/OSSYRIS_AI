"""OSSYRIS parameters questionnaire (local Streamlit app) | Claude - Opus 5.5 Medium - Nov 2026

Shared by several VS Code projects: each questionnaire window works on the project it was
opened for (KTB folder from ?project=..., OSSYRIS_PROJECT or current_project.txt, which
OSSYRIS_parameters_server.ps1 writes), and keeps it until the window is closed.

Reference data: sheet 'OSSYRIS' (first sheet) of the project's master workbook.
Values are written through Excel (the workbook stays intact); before each save the
workbook is backed up, after each save OSSYRIS_parameters.csv is rewritten as a copy
(both in <KTB folder>/versions/SR_parameters_data).

Unsaved changes: every edit is tracked (and kept in OSSYRIS_parameters_draft.json), a
banner lists them, 'Close questionnaire' asks before closing, a browser window warns
before closing, and edits left unsaved are restored (with a warning) at the next start.

Start it with the 'SR parameters' status-bar button, OSSYRIS_parameters.bat, or:
    python -m streamlit run OSSYRIS_parameters_app.py
"""
import html
import json
import os
import threading
from datetime import datetime
from pathlib import Path

import pandas as pd
import streamlit as st

import ossyris_params as op

# Project of this window: fixed when the window opens, so several projects can be open at once
if "project" not in st.session_state:
    try:
        st.session_state.project = str(op.project_dir(st.query_params.get("project")))
    except FileNotFoundError as e:
        st.error(str(e))
        st.stop()
PROJECT = Path(st.session_state.project)
LOGO = PROJECT / "Stuff" / "OSSYRIS_logo_with_name.png"

# Full logo for the left pane; its left-hand symbol (cropped in memory) as window icon
logo = icon = None
if LOGO.exists():
    from PIL import Image
    logo = Image.open(LOGO)
    symbol = logo.crop((0, 0, int(logo.height * 1.5), logo.height))
    icon = Image.new("RGBA", (symbol.width, symbol.width), (0, 0, 0, 0))
    icon.paste(symbol, (0, (symbol.width - symbol.height) // 2))

st.set_page_config(page_title="OSSYRIS parameters", page_icon=icon or "📋", layout="wide")
if logo is not None:
    st.logo(logo, size="large", icon_image=icon)
st.markdown("""
<style>
  .block-container {padding-top: 2rem; max-width: 1400px;}
  .param-label {font-weight: 600; margin-top: .45rem; line-height: 1.25;}
  .param-id {font-size: .75rem; opacity: .6;}
  .formula-badge {font-size: .7rem; padding: 1px 6px; border-radius: 8px;
                  background: rgba(21,137,255,.15); color: #1589FF; margin-left: 4px;}
  .locked-badge {font-size: .7rem; padding: 1px 6px; border-radius: 8px;
                  background: rgba(128,128,128,.18); color: #808080; margin-left: 4px;}
  .param-comment {font-size: .8rem; line-height: 1.3; margin: .2rem 0 .1rem 0;
                   padding: .3rem .55rem; border-left: 3px solid #1589FF; border-radius: 4px;
                   background: rgba(21,137,255,.07); color: inherit; opacity: .85;
                   white-space: pre-wrap;}
  .st-key-reviewers_box {background: rgba(64,224,208,.10); border: 1px solid rgba(64,224,208,.55);
                         border-left: 7px solid #40E0D0; border-radius: 10px;
                         padding: .9rem 1.1rem 1rem 1.1rem; margin-top: 1.6rem;}
  .rev-title {font-size: 1.45rem; font-weight: 700; color: #14A89A; letter-spacing: .02em;}
  .rev-sub {font-size: .85rem; opacity: .8; margin-bottom: .4rem;}
  .rev-head {display: flex; align-items: center; justify-content: center; text-align: center;
             height: 3em; line-height: 1.15; font-size: .76rem; font-weight: 700;
             color: #0E7C72; border-bottom: 2px solid rgba(64,224,208,.7);}
  .st-key-reviewers_box [data-testid="stHorizontalBlock"] {gap: .3rem; align-items: center;}
  .st-key-reviewers_box [data-testid="stTextInputRootElement"] input {padding: .25rem .4rem;
             font-size: .85rem;}
  .st-key-reviewers_box [data-testid="stSelectbox"] div[data-baseweb="select"] > div {
             min-height: 2.1rem; font-size: .85rem;}
  /* the three groups of sequence numbers: Relevance (blue), Inclusion (amber), Data extraction (violet) */
  .rev-head.g-rel  {background: rgba(30,144,255,.13); color: #1565C0; border-bottom-color: #1E90FF;
                    border-radius: 6px 6px 0 0;}
  .rev-head.g-inc  {background: rgba(255,165,0,.16); color: #A86100; border-bottom-color: #FFA500;
                    border-radius: 6px 6px 0 0;}
  .rev-head.g-data {background: rgba(156,39,176,.12); color: #7B1FA2; border-bottom-color: #AB47BC;
                    border-radius: 6px 6px 0 0;}
  .st-key-reviewers_box [class*="_SQN_"] input {text-align: right;}               /* integers */
  .st-key-reviewers_box [class*="_SQN_REL_"] input  {background: rgba(30,144,255,.09);}
  .st-key-reviewers_box [class*="_SQN_INC_"] input  {background: rgba(255,165,0,.11);}
  .st-key-reviewers_box [class*="_SQN_DATA_"] input {background: rgba(156,39,176,.08);}
  .st-key-reviewers_box [class*="_Team"] [data-baseweb="select"] > div > div:first-child {
             justify-content: center; text-align: center;}                       /* Team centred */
  .st-key-reviewers_box [class*="st-key-del"] button {width: 100%; min-height: 2.1rem;
             padding: .1rem .2rem; justify-content: center;}
  .unsaved-badge {font-size: .7rem; padding: 1px 6px; border-radius: 8px;
                  background: rgba(255,165,0,.18); color: #E08A00; margin-left: 4px;}
</style>""", unsafe_allow_html=True)


@st.cache_data(show_spinner=False)
def read_sheet(path, mtime):            # mtime in the key: re-read whenever the file changes
    return op.read_params(path)


@st.cache_data(show_spinner=False)
def read_revs(path, mtime):
    return op.read_reviewers(path)


def options_of(row):
    return [o.strip() for o in str(row.Options).split("|") if o.strip()]


def is_number(s):
    try:
        float(s)
        return True
    except ValueError:
        return False


# ---------------------------------------------------------------- unsaved edits
# st.session_state.edits = {ID: {"base": workbook value when edited, "value": new value}}
# Reviewers (management CSV in <KTB>/Media): rev_wb = rows in the file; rev_items = rows as
# edited (each with a stable "_id"); rev_gen changes whenever rev_items is replaced, so the
# fields are rebuilt. Columns: those of the file plus Email (rev_cols).
def cell_text(v):
    if v is None or (isinstance(v, float) and v != v):          # None / NaN
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def normal(rows):
    cols = st.session_state.get("rev_cols", [])
    out = [{c: cell_text(r.get(c)) for c in cols} for r in rows]
    return [r for r in out if any(r.values())]


def set_items(rows):
    st.session_state.rev_items = [dict(r, _id=n) for n, r in enumerate(rows)]
    st.session_state.rev_next = len(rows)
    st.session_state.rev_gen = st.session_state.get("rev_gen", 0) + 1


def rev_rows():
    """Reviewers as currently edited (list of dicts, all values text, empty rows left out)."""
    return normal(st.session_state.get("rev_items", []))


def on_rev_field(rid, col, key):
    for it in st.session_state.rev_items:
        if it["_id"] == rid:
            it[col] = st.session_state[key]
    write_draft()


def add_reviewer():
    defaults = {"Role": "Reviewer", "Type": "shown"}
    row = {c: defaults.get(c, "") for c in st.session_state.rev_cols}
    st.session_state.rev_items.append(dict(row, _id=st.session_state.rev_next))
    st.session_state.rev_next += 1


def delete_reviewer(rid):
    st.session_state.rev_items = [it for it in st.session_state.rev_items if it["_id"] != rid]
    write_draft()


def rev_changed():
    return "rev_wb" in st.session_state and rev_rows() != st.session_state.rev_wb


def flash(msg):
    st.session_state.flash = " ".join(x for x in [st.session_state.get("flash", ""), msg] if x)


def write_draft():
    edits = st.session_state.get("edits", {})
    revs = rev_changed()
    if edits or revs:
        d = {"workbook": xlsx.name, "time": op.stamp(), "edits": edits}
        if revs:
            d["reviewers"] = rev_rows()
        DRAFT.write_text(json.dumps(d, ensure_ascii=False, indent=1), encoding="utf-8")
    elif DRAFT.exists():
        DRAFT.unlink()


def on_edit(pid, key, base):
    edits = st.session_state.edits
    base = edits.get(pid, {}).get("base", base)
    value = st.session_state[key]
    if value == base:
        edits.pop(pid, None)
    else:
        edits[pid] = {"base": base, "value": value}
    write_draft()


def clear_widgets():
    for k in [k for k in st.session_state if str(k).startswith(("v_", "struct_"))]:
        del st.session_state[k]


def reset_reviewers():
    set_items(st.session_state.get("rev_wb", []))


def discard_all():
    st.session_state.edits = {}
    st.session_state.confirm_close = False
    clear_widgets()
    reset_reviewers()
    write_draft()


def drop_conflicts(ids):
    for pid in ids:
        st.session_state.edits.pop(pid, None)
    clear_widgets()
    write_draft()


def save_edits():
    """Writes the pending edits to the workbook. Returns True when nothing is left unsaved."""
    edits = st.session_state.edits
    if not edits:
        return True
    current = dict(zip(df.ID, df.Value))
    types = dict(zip(df.ID, df.Type))
    gone = [p for p in edits if p not in current]
    conflicts = [p for p in edits if p in current and current[p] != edits[p]["base"]
                 and current[p] != edits[p]["value"]]
    bad = [p for p, e in edits.items()
           if types.get(p) == "number" and e["value"].strip() and not is_number(e["value"].strip())]
    if gone or conflicts:
        st.session_state.conflicts = gone + conflicts
        return False
    if bad:
        st.session_state.save_error = "Not a number: " + ", ".join(bad) + ". Nothing was saved."
        return False
    changes = {p: e["value"] for p, e in edits.items() if current[p] != e["value"]}
    try:
        with st.spinner("Saving through Excel…"):
            if changes:
                op.backup_workbook(xlsx)
                op.write_values(xlsx, changes, types)
                op.export_csv(op.read_params(xlsx), xlsx)
    except Exception as e:                              # Excel locked, closed dialog, etc.
        st.session_state.save_error = f"Nothing was saved: {e}"
        return False
    st.session_state.edits = {}
    clear_widgets()
    write_draft()
    flash(f"Saved {len(changes)} change(s) to sheet {op.SHEET}: " + ", ".join(changes) + ".")
    return True


def save_reviewers():
    """Writes the reviewers to the management CSV. Returns True when nothing is left unsaved."""
    if not rev_changed():
        return True
    rows = rev_rows()
    new = pd.DataFrame(rows, columns=st.session_state.rev_cols)
    problems = op.check_reviewers(new)
    if problems:
        st.session_state.save_error = "Reviewers not saved: " + "; ".join(problems)
        return False
    if (REV_CSV.exists() and normal(op.read_reviewers(REV_CSV).to_dict("records"))
            != st.session_state.rev_wb):
        st.session_state.save_error = (f"Reviewers not saved: {REV_CSV.name} was changed "
                                       "elsewhere meanwhile. Discard your changes to see the "
                                       "current list, then edit again.")
        return False
    try:
        op.write_reviewers(REV_CSV, new)
    except Exception as e:                                # file open in Excel, etc.
        st.session_state.save_error = f"Reviewers not saved: {e}"
        return False
    st.session_state.rev_wb = rows
    set_items(rows)
    write_draft()
    n = sum(r.get("Type") != "hidden" for r in rows)            # hidden ones not counted
    flash(f"Saved {n} reviewer(s) to Media/{REV_CSV.name}.")
    return True


def save_all():
    """Saves parameter values and reviewers. True when nothing is left unsaved."""
    ok_params = save_edits()
    ok_revs = save_reviewers()
    return ok_params and ok_revs


def other_windows():
    """Number of other questionnaire windows connected to this (shared) server."""
    try:
        from streamlit.runtime import Runtime
        return max(Runtime.instance()._session_mgr.num_active_sessions() - 1, 0)
    except Exception:
        return 0


def shutdown():
    """Closes this window's questionnaire; stops the server if no other window uses it."""
    st.session_state.closed = True
    if other_windows():
        st.info("Questionnaire closed. You can close this window "
                "(the server keeps running for the other open questionnaire windows).")
    else:
        st.info("Questionnaire closed. You can close this window.")
        threading.Timer(1.0, lambda: os._exit(0)).start()
    st.stop()


# ---------------------------------------------------------------- load
if st.session_state.get("closed"):
    st.info("Questionnaire closed. You can close this window.")
    st.stop()
try:
    xlsx = op.find_workbook(PROJECT)
except FileNotFoundError as e:
    st.error(str(e))
    st.stop()
mtime = xlsx.stat().st_mtime
try:
    df = read_sheet(str(xlsx), mtime)
except KeyError:
    st.warning(f"Sheet **{op.SHEET}** does not exist yet in `{xlsx.name}`.")
    if st.button(f"Create sheet {op.SHEET} (first sheet) from {op.SOURCE_SHEET}", type="primary"):
        with st.spinner("Creating the sheet through Excel…"):
            import sys
            sys.path.insert(0, str(op.HERE / "Setup"))
            import ossyris_setup as setup            # set-up code, loaded only here
            op.backup_workbook(xlsx)
            setup.create_sheet(xlsx, setup.build_from_source(xlsx))
        op.export_csv(op.read_params(xlsx), xlsx)
        st.session_state.flash = f"Sheet {op.SHEET} created."
        st.rerun()
    st.stop()
except PermissionError:
    st.error(f"`{xlsx.name}` cannot be read right now (locked). Retry in a moment.")
    st.stop()

DRAFT = op.draft_path(xlsx)
token = str(int(mtime))                  # widget keys follow the file version
current = dict(zip(df.ID, df.Value))
READ_ONLY = set(df.ID[df.Access == "read-only"])   # column Access of sheet OSSYRIS
HIDDEN = set(df.ID[df.Access == "hidden"])          # never shown in questionnaire / table
visible = df[df.Access != "hidden"]

REV_CSV = op.management_csv(PROJECT)
rev_mtime = REV_CSV.stat().st_mtime if REV_CSV.exists() else 0
rev_df = read_revs(str(REV_CSV), rev_mtime) if REV_CSV.exists() else pd.DataFrame()
st.session_state.rev_cols = op.reviewer_columns(rev_df.columns) if len(rev_df.columns) else []
rev_wb = normal(rev_df.to_dict("records"))
rev_token = str(int(rev_mtime * 1000))
if st.session_state.get("rev_token") != rev_token:      # first run, or the file changed
    pending = rev_rows() if "rev_items" in st.session_state else None
    st.session_state.rev_token = rev_token
    if pending is None or pending == st.session_state.get("rev_wb"):
        st.session_state.rev_wb = rev_wb
        set_items(rev_wb)
    # else: unsaved reviewers are kept; rev_wb stays as when they were edited

if "edits" not in st.session_state:      # new session: restore edits left unsaved last time
    st.session_state.edits = {}
    if DRAFT.exists():
        try:
            d = json.loads(DRAFT.read_text(encoding="utf-8"))
            if d.get("workbook") == xlsx.name:
                st.session_state.edits = {p: e for p, e in d.get("edits", {}).items()
                                          if p in current and p not in READ_ONLY | HIDDEN
                                          and e.get("value") != current[p]}
                revs = d.get("reviewers")
                revs = normal(revs) if isinstance(revs, list) else None
                if revs is not None and revs != st.session_state.rev_wb:
                    set_items(revs)
                if st.session_state.edits or revs is not None and revs != st.session_state.rev_wb:
                    st.session_state.restored = d.get("time", "")
        except (ValueError, OSError):
            pass
        write_draft()

edits = st.session_state.edits
struct_state = st.session_state.get(f"struct_{token}", {})
struct_dirty = bool(struct_state.get("edited_rows")) if isinstance(struct_state, dict) else False
rev_dirty = rev_changed()
if rev_dirty:
    write_draft()                        # unsaved reviewers survive closing the window
dirty = bool(edits) or struct_dirty or rev_dirty

# ---------------------------------------------------------------- messages
if "flash" in st.session_state:
    st.success(st.session_state.pop("flash"))
if st.session_state.get("restored"):
    st.warning(f"⚠️ The questionnaire was closed on {st.session_state.pop('restored')} "
               f"with change(s) **not saved to Excel**. They have been restored "
               "below: save them or discard them.")
if "save_error" in st.session_state:
    st.error(st.session_state.pop("save_error"))
if st.session_state.get("conflicts"):
    ids = st.session_state.pop("conflicts")
    st.error("These parameters were changed in the workbook (elsewhere) after you edited "
             "them, or no longer exist: " + ", ".join(ids) + ". Nothing was saved.")
    st.button("Drop my changes to these and keep the workbook values",
              on_click=drop_conflicts, args=(ids,))
if dirty:
    names = dict(zip(df.ID, df.Parameter))
    items = [f"{p} ({names.get(p, '?')})" for p in edits]
    if rev_dirty:
        items.append("Reviewers")
    if struct_dirty:
        items.append("Structure tab")
    st.warning(f"⚠️ **{len(items)} unsaved change(s), not yet saved:** " + "; ".join(items))
    b1, b2, _ = st.columns([1, 1, 3])
    if b1.button("💾 Save", key="save_top", type="primary",
                 disabled=not (edits or rev_dirty)):
        save_all()
        st.rerun()
    b2.button("↩ Discard changes", key="discard_top", on_click=discard_all)

# Browser windows (e.g. via the .bat) ask for confirmation before closing while unsaved.
st.iframe(
    "<script>window.parent.onbeforeunload = "
    + ("function(e){e.preventDefault(); e.returnValue='';};" if dirty else "null;")
    + "</script>", height=1)

# ---------------------------------------------------------------- sidebar
with st.sidebar:
    if logo is None:
        st.title("📋 OSSYRIS")
    st.caption("Review parameters")
    sections = list(dict.fromkeys(df.Section))
    chosen = st.radio("Section", ["All sections"] + sections + ["👥 Reviewers"])
    query = st.text_input("Search parameter or value", placeholder="e.g. Year, ROB…")
    st.divider()
    st.caption(f"Workbook: `{xlsx.name}` · sheet `{op.SHEET}`")
    st.caption("Last saved: " + datetime.fromtimestamp(mtime).strftime("%d.%m.%Y %H:%M"))
    st.caption(f"Project: `{PROJECT.name}`")
    st.caption(f"{len(visible)} parameters shown ({len(HIDDEN)} hidden) · CSV and backups in "
               f"`{op.DATA_SUBDIR.as_posix()}`")
    st.divider()
    if st.session_state.get("confirm_close"):
        st.warning(f"⚠️ You have unsaved changes ({len(edits)} parameter(s)"
                   + (" + Reviewers" if rev_dirty else "")
                   + (" + Structure tab" if struct_dirty else "") + "). They are not saved yet.")
        if (edits or rev_dirty) and st.button("💾 Save & close", type="primary", width="stretch"):
            if save_all() and not struct_dirty:
                shutdown()
            st.session_state.confirm_close = False
            st.rerun()
        if st.button("Close without saving", width="stretch"):
            discard_all()
            shutdown()
        if st.button("Cancel", width="stretch"):
            st.session_state.confirm_close = False
            st.rerun()
    elif st.button("⏻ Close questionnaire", help="Stops the questionnaire server."):
        if dirty:
            st.session_state.confirm_close = True
            st.rerun()
        shutdown()

def filtered(frame):
    """Rows of frame in the chosen section that match the search."""
    out = frame if chosen == "All sections" else frame[frame.Section == chosen]
    if query:
        q = query.lower()
        out = out[out.Parameter.str.lower().str.contains(q, regex=False)
                  | out.Value.str.lower().str.contains(q, regex=False)
                  | out.ID.str.lower().str.contains(q, regex=False)]
    return out


view = filtered(visible)                 # questionnaire: hidden parameters left out
view_all = filtered(df)                  # table: hidden parameters included (greyed)

tab_form, tab_table, tab_struct = st.tabs(["✏️ Parameters", "📄 Table", "⚙️ Structure"])

# ---------------------------------------------------------------- questionnaire
with tab_form:
    if view.empty and chosen != "👥 Reviewers":
        st.info("All parameters of this section are hidden (see the 📄 Table tab)."
                if not view_all.empty else "No parameters match the current selection.")
    for sec, block in view.groupby("Section", sort=False):
        st.subheader(sec or "(no section)")
        for row in block.itertuples():
            left, right = st.columns([2, 3])
            shown = edits[row.ID]["value"] if row.ID in edits else row.Value
            badge = ""                       # read-only / formula: shown only as a greyed field
            if row.ID in edits:
                badge += '<span class="unsaved-badge">● unsaved</span>'
            note = (f'<div class="param-comment">💬 {html.escape(row.Comment)}</div>'
                    if row.Comment.strip() else "")
            left.markdown(f'<div class="param-label">{html.escape(row.Parameter)}{badge}</div>'
                          f'<div class="param-id">{row.ID}</div>{note}', unsafe_allow_html=True)
            hint = "\n\n".join(x for x in [
                f"Calculated in the workbook: `{row.Formula}`" if row.Formula else "",
                f"Value in the workbook: `{row.Value}`" if row.ID in edits else "",
                f"Last modified: {row.Last_modified}" if row.Last_modified else ""] if x) or None
            key = f"v_{row.ID}_{token}"
            kw = dict(key=key, help=hint, label_visibility="collapsed",
                      on_change=on_edit, args=(row.ID, key, row.Value),
                      disabled=row.ID in READ_ONLY)
            opts = options_of(row)
            if row.Type == "select" and opts:
                choices = [""] + opts + ([shown] if shown and shown not in opts else [])
                right.selectbox(row.Parameter, choices, index=choices.index(shown), **kw)
            elif row.Type == "longtext":
                right.text_area(row.Parameter, shown, height=90, **kw)
            else:
                right.text_input(row.Parameter, shown,
                                 placeholder="number" if row.Type == "number" else "", **kw)
    if chosen in ("All sections", "👥 Reviewers"):
        with st.container(key="reviewers_box"):
            st.markdown('<div class="rev-title">👥 Reviewers</div>'
                        '<div class="rev-sub">Reviewers of this review, saved in '
                        f'<b>Media/{html.escape(REV_CSV.name)}</b> (KoboToolbox pulldata). '
                        'Add reviewers with ➕, delete them with 🗑.'
                        + (' <span class="unsaved-badge">● unsaved</span>' if rev_dirty else "")
                        + '</div>', unsafe_allow_html=True)
            cols = [c for c in st.session_state.rev_cols if c != "Type"]   # Access: kept, not shown
            if not st.session_state.rev_cols:
                st.warning(f"Reviewers file not found: `{REV_CSV}`. It is expected in folder "
                           "Media of the project, named after the project "
                           "(e.g. 20_OSSYRIS_AI → OSSYRIS_AI_0a_Management.csv).")
            else:
                heads = {"SQN_REL_start": "Relevance<br>start", "SQN_REL_end": "Relevance<br>end",
                         "SQN_INC_start": "Inclusion<br>start", "SQN_INC_end": "Inclusion<br>end",
                         "SQN_DATA_start": "Data extraction<br>start",
                         "SQN_DATA_end": "Data extraction<br>end", "Type": "Access"}
                widths = {"User": 1.15, "Role": 1.25, "Name": 1.7, "Email": 2.0, "Team": 1.35,
                          "Type": 1.05, "SQN_DATA_start": 1.1, "SQN_DATA_end": 1.1}
                spec = [widths.get(c, .8 if c in op.SQN_COLS else 1.2) for c in cols] + [.5]
                group = {"SQN_REL": "g-rel", "SQN_INC": "g-inc", "SQN_DATA": "g-data"}
                for cell, c in zip(st.columns(spec), cols + [""]):
                    g = next((v for k, v in group.items() if c.startswith(k + "_")), "")
                    cell.markdown(f'<div class="rev-head {g}">{heads.get(c, html.escape(c))}</div>',
                                  unsafe_allow_html=True)
                gen = st.session_state.rev_gen
                for it in st.session_state.rev_items:
                    if cell_text(it.get("Type")) == "hidden":      # Access hidden: kept, not shown
                        continue
                    row = st.columns(spec)
                    for cell, c in zip(row, cols):
                        key = f"r{gen}_{it['_id']}_{c}"
                        label = op.REV_LABELS.get(c, c)
                        kw = dict(key=key, label_visibility="collapsed", on_change=on_rev_field,
                                  args=(it["_id"], c, key))
                        value = cell_text(it.get(c))
                        if c in op.CHOICES:
                            opts = [""] + op.CHOICES[c] + ([value] if value and value
                                                           not in op.CHOICES[c] else [])
                            cell.selectbox(label, opts, index=opts.index(value), **kw)
                        else:
                            cell.text_input(label, value, placeholder="name@domain"
                                            if c == "Email" else "", **kw)
                    row[-1].button("", icon=":material/delete:", key=f"del{gen}_{it['_id']}",
                                   help="Delete this reviewer", type="tertiary",
                                   on_click=delete_reviewer, args=(it["_id"],))
                st.button("➕ Add reviewer", on_click=add_reviewer)
                now = pd.DataFrame(rev_rows(), columns=st.session_state.rev_cols)
                if "Type" in now.columns:
                    now = now[now.Type != "hidden"]
                if "Team" in cols:
                    per_team = " · ".join(f"{t}: {int((now.Team == t).sum())}" for t in op.TEAMS)
                    st.caption(f"{len(now)} reviewer(s) — {per_team}")
    st.write("")
    if st.button("💾 Save", key="save_bottom", type="primary", width="stretch",
                 disabled=not (edits or rev_dirty)):
        save_all()
        st.rerun()

# ---------------------------------------------------------------- table view
with tab_table:
    if chosen != "👥 Reviewers":
        table = view_all[["ID", "Section", "Parameter", "Value", "Type", "Options", "Access",
                          "Comment", "Last_modified"]]
        n_hidden = int((table.Access == "hidden").sum())
        if n_hidden:
            st.caption(f"Includes {n_hidden} hidden parameter(s) (Access = hidden), shown in grey "
                       "italics: they are not asked in the questionnaire.")
        styled = table.style.apply(
            lambda r: ["color: #9a9a9a; font-style: italic" if r.Access == "hidden" else ""] * len(r), axis=1)
        st.dataframe(styled, hide_index=True, width="stretch", height=600)
        st.download_button("⬇️ Download this view as CSV",
                           table.to_csv(index=False).encode("utf-8-sig"),
                           file_name=f"OSSYRIS_parameters_view_{op.stamp()}.csv", mime="text/csv")
    if chosen in ("All sections", "👥 Reviewers") and st.session_state.rev_cols:
        st.subheader("👥 Reviewers")
        revs = pd.DataFrame(st.session_state.rev_wb, columns=st.session_state.rev_cols)
        hidden_revs = int((revs.get("Type", pd.Series(dtype=str)) == "hidden").sum())
        st.caption(f"As saved in Media/{REV_CSV.name}"
                   + (f"; includes {hidden_revs} hidden reviewer(s) (Access = hidden), shown in "
                      "grey italics: they are not shown in the Parameters tab." if hidden_revs else ".")
                   + (" Unsaved reviewer changes are not included." if rev_dirty else ""))
        shown_revs = revs.rename(columns=op.REV_LABELS)
        styled_revs = shown_revs.style.apply(
            lambda r: ["color: #9a9a9a; font-style: italic" if r.get("Access") == "hidden" else ""] * len(r), axis=1)
        st.dataframe(styled_revs, hide_index=True, width="stretch")
        st.download_button("⬇️ Download reviewers as CSV",
                           shown_revs.to_csv(index=False).encode("utf-8-sig"),
                           file_name=f"OSSYRIS_reviewers_{op.stamp()}.csv", mime="text/csv")

# ---------------------------------------------------------------- structure editor
def unlock_structure():
    st.session_state.struct_ok = True
    st.session_state.pop("struct_cancelled", None)


def lock_structure():
    st.session_state.struct_ok = False
    st.session_state.pop(f"struct_{token}", None)       # drops unsaved structure edits


def cancel_structure():
    st.session_state.struct_cancelled = True


STRUCT_COLS = ["ID", "Section", "Parameter", "Type", "Options", "Comment", "Access"]

with tab_struct:
    if not st.session_state.get("struct_ok"):
        st.warning("⚠️ **The structure defines how every parameter is asked** (section, label, "
                   "type of field, options of dropdowns, comments) and is saved in sheet "
                   "**OSSYRIS** of the workbook. Changes here affect the whole questionnaire "
                   "and the Excel dropdowns. Do you want to edit the structure?")
        c1, c2, _ = st.columns([1, 1, 3])
        c1.button("✖ Cancel", type="primary", on_click=cancel_structure)        # the default
        c2.button("✔ OK, edit the structure", on_click=unlock_structure)
        if st.session_state.get("struct_cancelled"):
            st.info("Structure not unlocked: shown read-only below.")
        st.dataframe(df[STRUCT_COLS], hide_index=True, width="stretch", height=600)
    else:
        c1, c2 = st.columns([4, 1])
        c1.markdown("🔓 **Structure editing unlocked.** Define how each parameter is asked; "
                    "saved in sheet **OSSYRIS**. "
                    "**Type**: `text`, `longtext`, `number` or `select`. For `select`, list the "
                    "**Options** separated by `|` (e.g. `Systematic review|Scoping review|Overview "
                    "of SR`); they also become an Excel dropdown in the sheet. "
                    "**Access** is set in the workbook (formula: `read-only` when the value is a "
                    "formula; `hidden` typed by hand hides a parameter from the questionnaire). "
                    "To add or delete parameters, add or delete rows in sheet OSSYRIS in Excel.")
        c2.button("🔒 Lock again", on_click=lock_structure, width="stretch",
                  help="Locks the structure; unsaved structure changes are dropped.")
        edited = st.data_editor(
            df[STRUCT_COLS],
            key=f"struct_{token}", hide_index=True, width="stretch", height=600,
            num_rows="fixed", disabled=["ID", "Access"],
            column_config={
                "Type": st.column_config.SelectboxColumn("Type", options=op.TYPES, required=True),
                "Options": st.column_config.TextColumn("Options (a|b|c)", width="large"),
                "Access": st.column_config.TextColumn("Access (from workbook)"),
            })
        if st.button("💾 Save structure", type="primary"):
            e = edited.fillna("").astype(str)
            cols = op.STRUCTURE
            diff = (e[cols].values != df[cols].values).any(axis=1)
            kind = ["Type", "Options"]
            revalidate = set(e.ID[(e[kind].values != df[kind].values).any(axis=1)])
            if not diff.any():
                st.info("No structure changes to save.")
            else:
                no_opts = e[(e.Type == "select") & (e.Options.str.strip() == "")].ID.tolist()
                if no_opts:
                    st.warning("Type 'select' without Options (shown as text box): "
                               + ", ".join(no_opts))
                try:
                    with st.spinner("Saving through Excel…"):
                        op.backup_workbook(xlsx)
                        op.write_structure(xlsx, e[diff], revalidate)
                        op.export_csv(op.read_params(xlsx), xlsx)
                except Exception as ex:
                    st.error(f"Nothing was saved: {ex}")
                else:
                    st.session_state.struct_ok = False            # locked again after saving
                    st.session_state.flash = f"Structure saved ({int(diff.sum())} parameter(s))."
                    st.rerun()

    # ------------------------------------------------------------ reviewers' fields (read-only)
    if st.session_state.rev_cols:
        st.subheader("👥 Reviewers — fields")
        st.caption(f"Fields of Media/{REV_CSV.name} and how they are asked in the Parameters tab "
                   "(read-only: the fields come from the CSV file and the app).")

        def input_of(c):
            if c in op.CHOICES:
                return "dropdown", " / ".join(op.CHOICES[c])
            if c in op.SQN_COLS:
                return "whole number", "start ≤ end"
            if c == "Email":
                return "text", "valid email address (optional)"
            if c == "User":
                return "text", "required, unique"
            return "text", ""

        groups = {"SQN_REL": "Relevance", "SQN_INC": "Inclusion", "SQN_DATA": "Data extraction"}
        fields = pd.DataFrame([{
            "Field (CSV)": c,
            "Label": op.REV_LABELS.get(c, c),
            "Group": next((g for k, g in groups.items() if c.startswith(k + "_")), ""),
            "Input": input_of(c)[0],
            "Rule / options": input_of(c)[1],
            "Shown in Parameters tab": "no; reviewers with Access = hidden are not shown" if c == "Type" else "yes",
        } for c in st.session_state.rev_cols])
        st.dataframe(fields, hide_index=True, width="stretch")
