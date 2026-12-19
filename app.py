"""Excel Studio - run with:  python -m streamlit run app.py"""
import json
from pathlib import Path

import pandas as pd
import streamlit as st

import core
import style

st.set_page_config(page_title="Excel Studio", page_icon=":material/table_chart:", layout="wide",
                   initial_sidebar_state="expanded")
st.markdown(style.CSS, unsafe_allow_html=True)

XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
ss = st.session_state
_saved = core.load_settings()
for _key, _default in {"base": None, "cur": None, "steps": [], "log": [], "names": [], "sig": None, "ver": 0,
                       "cver": 0, "flash": None, "fz": None, "ai_result": None, "split_out": None,
                       "lk": None, "lk_file": None, "batch": None, "page": "Overview", "src": None, "outputs": [],
                       "out_ver": 0, "force_data": False, "backup": None, "saved_stamp": None,
                       "api_key": core.get_api_key(), "key_msg": None,
                       "ai_model": _saved.get("model", "claude-sonnet-5-5")}.items():
    ss.setdefault(_key, _default)


def k(name):
    """Widget key that changes whenever the data changes (keeps widgets in sync)."""
    return f"{name}-{ss.ver}"


def kc(name):
    """Widget key that changes only when the COLUMN LIST changes (selections survive other steps)."""
    return f"{name}-c{ss.cver}"


# ----------------------------------------------------------- workspace state
def set_base(df, names, src=None, force=False):
    ss.base, ss.cur, ss.steps, ss.names = df, df, [], names
    ss.src, ss.outputs, ss.force_data, ss.backup, ss.saved_stamp = src, [], force, None, None
    ss.out_ver += 1
    ss.log = [f"Rows read: {len(df):,}"]
    ss.ver += 1
    ss.cver += 1
    ss.fz = ss.ai_result = ss.split_out = ss.lk = None


def add_step(step):
    """Try a step on the current data; keep it only if it works."""
    try:
        new, msg = core.apply_step(ss.cur, step)
    except Exception as e:
        st.error(f"Could not apply: {e}")
        return False
    ss.steps.append(step)
    ss.log.append(f"Step {len(ss.steps)}: {msg}")
    if list(new.columns) != list(ss.cur.columns):
        ss.cver += 1
    ss.cur, ss.flash = new, msg
    ss.ver += 1
    return True


def apply(step):
    if add_step(step):
        st.rerun()


def undo():
    if ss.steps:
        ss.steps.pop()
        new, ss.log = core.run_recipe(ss.base, ss.steps)
        ss.log = ss.log[:-1]
        if list(new.columns) != list(ss.cur.columns):
            ss.cver += 1
        ss.cur = new
        ss.ver += 1


def current_log():
    return ss.log + [f"Final rows: {len(ss.cur):,}"]


def xl(sheets, **kw):
    """Excel bytes using the style options chosen in the sidebar."""
    return core.to_excel_bytes(sheets, zebra=ss.get("opt_zebra", False),
                               scales=ss.get("opt_scales", False), **kw)


def offer_download(label, build, filename, key, rows=0, sig="", mime=XLSX):
    """Download button. The file is built once per change; big files only when asked."""
    ck = f"_dl_{key}"
    stamp = (ss.ver, str(sig))
    if rows <= 20000:
        if ss.get(ck, (None, None))[0] != stamp:
            ss[ck] = (stamp, build())
        st.download_button(label, ss[ck][1], filename, mime, key=k(key), type="primary",
                           icon=":material/download:")
        return
    if st.button(f"Prepare file: {label}", key=k(key + "-prep")):
        ss[ck] = (stamp, build())
    if ss.get(ck, (None, None))[0] == stamp:
        st.download_button(label, ss[ck][1], filename, mime, key=k(key), type="primary",
                           icon=":material/download:")


def dcfg(d):
    """Show dates as 2026-11-13 (no 00:00:00) unless the column really has times."""
    cfg = {}
    for c in d.columns:
        if pd.api.types.is_datetime64_any_dtype(d[c]):
            v = d[c].dropna()
            cfg[c] = st.column_config.DatetimeColumn(
                format="YYYY-MM-DD" if (v == v.dt.normalize()).all() else "YYYY-MM-DD HH:mm")
    return cfg


def head(title, sub=""):
    st.markdown(style.page_head(title, sub), unsafe_allow_html=True)


def note(text):
    st.markdown(f'<div class="note">{style.esc(text)}</div>', unsafe_allow_html=True)


def card_title(text, small=""):
    st.markdown(f'<div class="ct">{text}<small>{small}</small></div>', unsafe_allow_html=True)


# ------------------------------------------------------------- the workbook
def file_name():
    if ss.src:
        return ss.src["name"]
    n = ss.names[0] if ss.names else "workbook"
    stem = Path(n).stem if n not in ("sample data",) else "workbook"
    return f"{stem}.xlsx"


def data_sheet_name():
    return ss.src["sheet"] if ss.src else "Data"


def other_sheets():
    return [s for s in (ss.src["info"]["sheets"] if ss.src else []) if s != data_sheet_name()]


def workbook_builder():
    """A self-contained function that builds the workbook. It captures everything now, because
    Streamlit runs a deferred download in another thread that cannot read the session state."""
    src = ss.src
    kw = dict(src_bytes=src["bytes"] if src else None, df=ss.cur, steps=list(ss.steps), outputs=list(ss.outputs),
              data_sheet=data_sheet_name(), header_row=(src["header"] if src else 0),
              totals=ss.get("tot", False), zebra=ss.get("zebra", False), scales=ss.get("scales", False),
              log=list(current_log()), change_log=ss.get("chlog", True), force_data=ss.force_data)
    return lambda: core.build_workbook(**kw)


def build_current_workbook():
    return workbook_builder()()


def wb_stamp():
    return (ss.ver, ss.out_ver, ss.get("tot"), ss.get("zebra"), ss.get("scales"), ss.get("chlog", True))


def is_dirty():
    return bool(ss.steps or ss.outputs or ss.force_data)


def add_output(spec, message=None):
    """Add a table, pivot, chart or highlight to the workbook (replaces one with the same sheet name)."""
    if spec.get("highlight"):
        ss.outputs = [o for o in ss.outputs if not o.get("highlight")]
    elif spec.get("sheet"):
        ss.outputs = [o for o in ss.outputs if o.get("sheet") != spec["sheet"]]
    ss.outputs.append(spec)
    ss.out_ver += 1
    ss.flash = message or f"Added '{spec.get('sheet', 'highlights')}' to {file_name()}."


def remove_output(i):
    ss.outputs.pop(i)
    ss.out_ver += 1


def save_to_file():
    """Write the finished workbook into the original file (a backup is made first)."""
    try:
        data = build_current_workbook()
        ss.backup = core.save_in_place(ss.src["path"], data, ss.backup)
        ss.saved_stamp = wb_stamp()
        st.toast(f"Saved to {Path(ss.src['path']).name}" + (f" (backup: {Path(ss.backup).name})" if ss.backup else ""))
        return True
    except Exception as e:
        st.error(str(e))
        return False


def autosave_if_needed():
    s = ss.src
    if (s and s.get("path") and ss.get("autosave") and is_dirty() and ss.saved_stamp != wb_stamp()
            and len(ss.cur) <= 100000):
        save_to_file()


def workbook_panel():
    src = ss.src
    with st.expander("Workbook", expanded=True):
        mode = ("opened from this computer" if src and src.get("path") else
                "uploaded copy" if src else "new workbook")
        st.markdown(f"**{style.esc(file_name())}**  \n<span style='color:#6B7785;font-size:.8rem'>{mode}</span>",
                    unsafe_allow_html=True)
        items = []
        if src:
            for s_ in src["info"]["sheets"]:
                items.append((s_, "data sheet, updated" if s_ == data_sheet_name() and is_dirty() else
                              "data sheet" if s_ == data_sheet_name() else "unchanged"))
        else:
            items.append((data_sheet_name(), "data sheet"))
        for o in ss.outputs:
            if o.get("highlight"):
                items.append(("Highlighted cells", "added"))
            elif o.get("multi"):
                items.append((", ".join(o["multi"])[:40], "added"))
            else:
                items.append((o["sheet"], "added chart" if o.get("chart") else "added"))
        if ss.get("chlog", True) and is_dirty():
            items.append(("Change log", "added"))
        st.markdown("".join(f'<div class="step"><div>{style.esc(n)}</div>'
                            f'<div style="margin-left:auto;color:#6B7785">{style.esc(t)}</div></div>' for n, t in items),
                    unsafe_allow_html=True)
        for i, o in enumerate(ss.outputs):
            if st.button(f"Remove: {o.get('sheet', 'highlights')}"[:34], key=f"rm_{i}_{ss.out_ver}", width="stretch"):
                remove_output(i)
                st.rerun()
        if src and src["info"]["warnings"] and "unreadable" not in src["info"]["warnings"]:
            st.warning("This file contains " + " and ".join(src["info"]["warnings"]) +
                       ", which cannot be kept when the file is rewritten.")
        if not src and ss.names and str(ss.names[0]).lower().endswith((".xls", ".csv")):
            st.caption("Old .xls and .csv files are saved as a new .xlsx workbook.")
        st.checkbox("Total row under the data", False, key="tot")
        st.checkbox("Banded rows", False, key="zebra")
        st.checkbox("Color scale on numbers", False, key="scales")
        st.checkbox("Add a change log sheet", True, key="chlog")
        if src and src.get("path"):
            st.checkbox("Save into the file automatically", True, key="autosave",
                        help="After every change the original file is updated. A backup copy is made first.")
            if st.button("Save into the file now", type="primary", width="stretch", icon=":material/save:"):
                save_to_file()
        st.download_button("Download a copy" if src and src.get("path") else "Download updated file",
                           data=workbook_builder(), file_name=file_name(), mime=XLSX, on_click="ignore",
                           type="secondary" if src and src.get("path") else "primary", width="stretch",
                           icon=":material/download:", key="dl_workbook")


def sheet_preview():
    new_cols = [c for c in df.columns if c not in ss.base.columns]
    st.divider()
    card_title(f"Your sheet: {data_sheet_name()}",
               f"{file_name()}  |  {len(df):,} rows, {df.shape[1]} columns"
               + (f"  |  new: {', '.join(map(str, new_cols))}" if new_cols else ""))
    st.dataframe(df.head(12), width="stretch", column_config=dcfg(df))
    st.caption("This is what is written into the file. Calculated columns are saved as live Excel formulas "
               "where possible; here you see their values.")


def chart_style_ui(prefix, series, categories, kind):
    """Color choices for a chart. Returns {'colors': [#hex...], 'vary': bool}."""
    c1, c2 = st.columns([1, 2])
    pal = c1.selectbox("Color palette", list(core.PALETTES), key=kc(f"{prefix}_pal"))
    base = core.PALETTES[pal]
    vary = False
    if len(series) == 1 and kind in ("column", "bar"):
        vary = c2.checkbox("Different color for each bar", False, key=kc(f"{prefix}_vary"))
    by_cat = vary or kind == "pie"
    labels = [str(x) for x in (categories if by_cat else series)][:12]
    colors = []
    with st.expander("Choose each color yourself", expanded=True):
        cc = st.columns(min(4, max(len(labels), 1)))
        for i, lab in enumerate(labels):
            colors.append(cc[i % len(cc)].color_picker(lab[:22] or "Series", "#" + base[i % len(base)],
                                                       key=kc(f"{prefix}_c{i}_{pal}")))
    return {"colors": colors or ["#" + base[0]], "vary": vary}


def chart_preview(tab, kind, sty, stacked=False, height=360):
    """Live preview of the chart with the chosen colors (Altair)."""
    import altair as alt
    t = tab.reset_index() if tab.index.name or not isinstance(tab.index, pd.RangeIndex) else tab.copy()
    xcol = t.columns[0]
    series = [c for c in t.columns[1:]]
    colors = sty["colors"]
    is_date = pd.api.types.is_datetime64_any_dtype(t[xcol])
    if not is_date:
        t[xcol] = t[xcol].astype(str)
    cats = list(dict.fromkeys(t[xcol].astype(str)))
    xtype = "T" if is_date else "N"
    if kind == "scatter":
        ch = alt.Chart(t).mark_circle(size=60, color=colors[0], opacity=.8).encode(
            x=alt.X(f"{xcol}:Q"), y=alt.Y(f"{series[0]}:Q"), tooltip=[xcol, series[0]])
        return st.altair_chart(ch.properties(height=height), width="stretch")
    long = t.melt(id_vars=xcol, var_name="Series", value_name="Value")
    by_cat = sty["vary"] or kind == "pie"
    if by_cat:
        cscale = alt.Scale(domain=cats, range=(colors * (len(cats) // max(len(colors), 1) + 1))[:len(cats)])
        color = alt.Color(f"{xcol}:N", scale=cscale, legend=alt.Legend(title=None) if kind == "pie" else None)
    else:
        color = alt.Color("Series:N", scale=alt.Scale(domain=series, range=(colors * 8)[:len(series)]),
                          legend=alt.Legend(title=None, orient="bottom") if len(series) > 1 else None)
    X = alt.X(f"{xcol}:{xtype}", sort=None, title=str(xcol))
    if kind == "column":
        enc = dict(x=X, y=alt.Y("Value:Q", title=None), color=color)
        if len(series) > 1 and not stacked:
            enc["xOffset"] = "Series:N"
        ch = alt.Chart(long).mark_bar().encode(**enc)
    elif kind == "bar":
        enc = dict(y=alt.Y(f"{xcol}:{xtype}", sort=None, title=str(xcol)), x=alt.X("Value:Q", title=None), color=color)
        if len(series) > 1 and not stacked:
            enc["yOffset"] = "Series:N"
        ch = alt.Chart(long).mark_bar().encode(**enc)
    elif kind == "line":
        ch = alt.Chart(long).mark_line(point=True).encode(x=X, y=alt.Y("Value:Q", title=None), color=color)
    elif kind == "area":
        ch = alt.Chart(long).mark_area(opacity=.75).encode(
            x=X, y=alt.Y("Value:Q", title=None, stack=True if stacked else None), color=color)
    else:   # pie
        ch = alt.Chart(long).mark_arc().encode(theta="Value:Q", color=color, tooltip=[xcol, "Value"])
    st.altair_chart(ch.properties(height=height), width="stretch")


def placement_ui(prefix, default_sheet):
    """Where to put a new table or chart. Returns (place, sheet_name)."""
    options = ["New sheet", "Data sheet (next to the data)"] + [f"Sheet: {s}" for s in other_sheets()]
    c1, c2 = st.columns(2)
    choice = c1.selectbox("Put it on", options, key=kc(f"{prefix}_place"))
    name = c2.text_input("Sheet name" if choice == "New sheet" else "Label", default_sheet,
                         key=kc(f"{prefix}_sname_{default_sheet}"))
    place = "new" if choice == "New sheet" else "data" if choice.startswith("Data") else choice[len("Sheet: "):]
    return place, (name.strip() or default_sheet)


# ------------------------------------------------------------- loading data
def finish_load(df0, names, src=None):
    set_base(df0, names, src)
    n = 0
    if ss.get("auto_clean", True):
        for _, step in core.suggest_steps(df0, ss.get("dayfirst_load", True)):
            n += bool(add_step(step))
    ss.flash = (f"Loaded {len(df0):,} rows and {df0.shape[1]} columns"
                + (f". Applied {n} recommended fix(es) automatically; see Steps in the sidebar." if n else "."))
    ss.page = "Overview"
    for g in NAV:
        ss[f"nav_{g}"] = "Overview" if g == "Workspace" else None


def make_src(data, name, sheet, header, path=None):
    """Remember the original workbook so results can be written back into it."""
    info = core.source_info(data)
    if "unreadable" in info["warnings"]:
        return None
    return {"bytes": data, "name": name, "sheet": sheet, "header": header, "path": path, "info": info}


def data_loader(prefix):
    mode = st.segmented_control("Source", ["Upload", "From this computer"], default="Upload", key=f"{prefix}_mode",
                                label_visibility="collapsed") or "Upload"
    header_row = st.number_input("Header row", 1, 100, 1, key=f"{prefix}_hdr",
                                 help="If your file has a title above the table, enter the row with the column names.")
    st.checkbox("Clean automatically after loading", True, key="auto_clean",
                help="Applies the recommended fixes (trim spaces, fix numbers and dates, remove duplicates). "
                     "Every fix is listed under Steps and can be undone.")
    st.checkbox("Dates are day-first (31/12/2026)", True, key="dayfirst_load")
    if mode == "From this computer":
        p = st.text_input("Full path of the Excel file", key=f"{prefix}_path", placeholder=r"D:\Reports\orders.xlsx",
                          help="In File Explorer, hold Shift, right-click the file, choose 'Copy as path'. "
                               "Your changes are then saved straight into this file (a backup is made first).")
        if p.strip():
            pth = core.clean_path(p)
            if not pth.is_file():
                st.error(f"File not found: {pth}")
                return
            try:
                names = core.sheet_names(pth)
            except Exception as e:
                st.error(str(e))
                return
            sheet = st.selectbox("Sheet", names, key=f"{prefix}_psheet") if len(names) > 1 else names[0]
            if pth.suffix.lower() != ".xlsx":
                st.caption("Only .xlsx files can be saved back in place. This file will be saved as a new .xlsx.")
            if st.button("Open file", type="primary", key=f"{prefix}_open"):
                try:
                    df0 = core.read_file(pth, sheet, int(header_row) - 1)
                    src = (make_src(pth.read_bytes(), pth.name, sheet, int(header_row) - 1, str(pth))
                           if pth.suffix.lower() == ".xlsx" else None)
                    ss.sig = ("path", str(pth), sheet, int(header_row))
                    finish_load(df0, [pth.name], src)
                    st.rerun()
                except Exception as e:
                    st.error(f"Could not open the file: {e}")
        return
    files = st.file_uploader("Excel or CSV files (several files are merged)", type=["xlsx", "xls", "csv"],
                             accept_multiple_files=True, key=f"{prefix}_up")
    choices = {}
    for i, f in enumerate(files or []):
        try:
            names = core.sheet_names(f)
        except Exception as e:
            st.error(f"{f.name}: {e}")
            continue
        opts = names + [core.ALL_SHEETS] if len(names) > 1 else names     # first real sheet is the default
        choices[i] = (st.selectbox(f"Sheet of {f.name}", opts, key=f"{prefix}_sheet{i}")
                      if len(opts) > 1 else opts[0])
    if files and len(choices) == len(files):
        sig = (tuple((f.name, f.size) for f in files), tuple(choices.values()), int(header_row))
        if ss.sig != sig:
            try:
                frames = [core.read_file(f, choices[i], int(header_row) - 1) for i, f in enumerate(files)]
                df0 = core.merge_frames(frames, [f.name for f in files]) if len(frames) > 1 else frames[0]
                src = None
                if len(files) == 1 and files[0].name.lower().endswith(".xlsx") and choices[0] != core.ALL_SHEETS:
                    src = make_src(files[0].getvalue(), files[0].name, choices[0], int(header_row) - 1)
                ss.sig = sig
                finish_load(df0, [f.name for f in files], src)
                st.rerun()
            except Exception as e:
                st.error(f"Could not read the file(s): {e}")


def ai_key_panel():
    state = "set" if ss.api_key else "not set"
    with st.expander(f"AI assistant key ({state})"):
        st.caption("Needed only for the AI Assistant page. Everything else works without it.")
        st.text_input("Anthropic API key", type="password", key="api_key", placeholder="sk-ant-...")
        st.text_input("Model", key="ai_model")
        a, b = st.columns(2)
        if a.button("Test key", width="stretch", key="test_key"):
            ss.key_msg = core.test_api_key(ss.api_key, ss.ai_model) if ss.api_key else (False, "Paste a key first.")
        if b.button("Save", width="stretch", key="save_key", help="Saves to settings.json next to app.py (plain text)"):
            core.save_settings({"api_key": ss.api_key, "model": ss.ai_model})
            ss.key_msg = (True, "Saved on this computer (settings.json).")
        if ss.key_msg:
            (st.success if ss.key_msg[0] else st.error)(ss.key_msg[1])
        if _saved.get("api_key") and st.button("Forget saved key", width="stretch", key="forget_key"):
            core.clear_settings()
            ss.key_msg = (True, "Saved key deleted.")
            st.rerun()
        st.markdown("**Get a key:** sign in at [platform.claude.com](https://platform.claude.com), open "
                    "**API keys**, click **Create key**, and paste it above. Never share the key.")


# --------------------------------------------------------------- navigation
NAV = {"Workspace": ["Overview", "Clean", "Transform", "Lookup"],
       "Analysis": ["Pivot", "Charts", "Compare", "Validate", "Split"],
       "Automation": ["Automation", "Email", "AI Assistant"]}
NAV_ICON = {"Overview": "dashboard", "Clean": "cleaning_services", "Transform": "tune", "Lookup": "manage_search",
            "Pivot": "pivot_table_chart", "Charts": "bar_chart", "Compare": "compare_arrows",
            "Validate": "fact_check", "Split": "call_split", "Automation": "schedule", "Email": "mail",
            "AI Assistant": "smart_toy"}


def _nav_pick(group):
    ss.page = ss[f"nav_{group}"]
    for g in NAV:
        if g != group:
            ss[f"nav_{g}"] = None


def nav_menu():
    for g, items in NAV.items():
        st.markdown(style.nav_label(g), unsafe_allow_html=True)
        st.radio(g, items, index=items.index(ss.page) if ss.page in items else None, key=f"nav_{g}",
                 on_change=_nav_pick, args=(g,), label_visibility="collapsed",
                 format_func=lambda x: f":material/{NAV_ICON[x]}: {x}")


# ---------------------------------------------------------------- sidebar
with st.sidebar:
    st.markdown(style.brand(), unsafe_allow_html=True)
    if ss.cur is not None:
        nav_menu()
        st.markdown(style.nav_label("Data"), unsafe_allow_html=True)
        with st.expander("Data source"):
            data_loader("side")
        with st.expander(f"Steps ({len(ss.steps)})", expanded=bool(ss.steps)):
            st.markdown(style.steps_html([core.describe_step(s_) for s_ in ss.steps]), unsafe_allow_html=True)
            if ss.steps:
                a, b = st.columns(2)
                if a.button("Undo", width="stretch", icon=":material/undo:"):
                    undo()
                    st.rerun()
                if b.button("Reset", width="stretch", icon=":material/restart_alt:"):
                    set_base(ss.base, ss.names, ss.src)
                    st.rerun()
        workbook_panel()
    else:
        if st.button("Load sample data", width="stretch", icon=":material/science:"):
            finish_load(core.sample_data(), ["sample data"])
            ss.sig = "sample"
            st.rerun()
    st.markdown(style.nav_label("Settings"), unsafe_allow_html=True)
    ai_key_panel()

# --------------------------------------------------------------- main page
if ss.flash:
    st.toast(ss.flash)
    ss.flash = None

if ss.cur is None:
    st.markdown(style.welcome_head(), unsafe_allow_html=True)
    with st.container(border=True):
        card_title("Load your data")
        data_loader("main")
    st.markdown(style.welcome_body(), unsafe_allow_html=True)
    st.stop()

df = ss.cur
cols = list(df.columns)
ncols = core.num_cols(df)
tcols = core.text_cols(df)


def page_overview():
    head("Overview", "How healthy is your data, and what should be fixed?")
    score, label = core.quality_score(df)
    h = core.health(df)
    cq, *cm = st.columns([1.5, 1, 1, 1, 1, 1])
    with cq:
        with st.container(border=True):
            card_title("Data quality")
            st.markdown(style.quality(score, label), unsafe_allow_html=True)
    for c, (lbl, val) in zip(cm, h.items()):
        c.metric(lbl, f"{val:,}" if isinstance(val, int) else f"{val}")

    sug = core.suggest_steps(df)
    with st.container(border=True):
        if sug:
            card_title("Recommended fixes", f"{len(sug)} found")
            st.markdown('<ul class="fixlist">' + "".join(f"<li>{style.esc(t)}</li>" for t, _ in sug) + "</ul>",
                        unsafe_allow_html=True)
            dayfirst_rec = st.checkbox("Dates are day-first (31/12/2026)", True, key=k("rec_df"))
            if st.button("Apply recommended fixes", type="primary", key=k("recfix_go")):
                for text, step in core.suggest_steps(df, dayfirst_rec):
                    if not add_step(step):
                        break
                ss.flash = f"Applied {len(sug)} recommended fix(es)"
                st.rerun()
        else:
            card_title("Recommended fixes")
            st.success("Nothing obvious to fix. Your data looks clean. ")

    card_title("Column profile")
    if st.button("Add the column profile to the workbook", key=k("ov_prof"), icon=":material/add:"):
        add_output({"sheet": "Data profile", "df": core.profile(df), "place": "new"})
        st.rerun()
    st.dataframe(core.profile(df), width="stretch", hide_index=True, column_config={
        "Missing %": st.column_config.ProgressColumn("Missing %", min_value=0, max_value=100, format="%.1f%%"),
        "Hint": st.column_config.TextColumn("Hint", width="medium")})
    card_title("Data preview", f"first {min(len(df), 200):,} of {len(df):,} rows")
    st.dataframe(df.head(200), width="stretch", column_config=dcfg(df))


def page_clean():
    head("Clean", "Fix the usual spreadsheet problems in one go.")
    with st.form(k("cleanform")):
        card_title("Quick clean")
        a, b = st.columns(2)
        do_trim = a.checkbox("Trim extra spaces (empty text becomes blank)", True)
        do_empty = a.checkbox("Remove completely empty rows and columns", True)
        do_types = a.checkbox("Auto-fix numbers and dates stored as text", True)
        dayfirst = a.checkbox("Dates are day-first (31/12/2026)", True)
        do_dupes = b.checkbox("Remove duplicate rows", True)
        dupe_cols = b.multiselect("…comparing only these columns (blank = whole row)", cols)
        keep_mode = b.selectbox("When duplicates are found, keep", ["the first row", "the last row",
                                                                    "none (remove every copy)", "the row with the largest…",
                                                                    "the row with the smallest…"])
        keep_by = b.selectbox("…value in column", ["(not used)"] + cols,
                              help="Used only for the 'largest' / 'smallest' options, e.g. keep the latest date.")
        st.markdown("**Text case** (optional)")
        t1, t2, t3 = st.columns(3)
        title = t1.multiselect("Title Case", tcols)
        upper = t2.multiselect("UPPER CASE", tcols)
        lower = t3.multiselect("lower case", tcols)
        go = st.form_submit_button("Apply cleaning", type="primary")
    if go:
        todo = []
        if do_trim: todo.append({"op": "trim"})
        if do_empty: todo.append({"op": "drop_empty"})
        if do_types: todo.append({"op": "fix_types", "dayfirst": dayfirst})
        if title: todo.append({"op": "title_case", "columns": title})
        if upper: todo.append({"op": "upper", "columns": upper})
        if lower: todo.append({"op": "lower", "columns": lower})
        if do_dupes:
            d = {"op": "drop_duplicates", "columns": dupe_cols}
            if keep_mode.startswith("the row with") and keep_by != "(not used)":
                d.update(keep_by=keep_by, keep_which="largest" if "largest" in keep_mode else "smallest")
            else:
                d["keep"] = {"the first row": "first", "the last row": "last"}.get(keep_mode, "none"
                                                                                   if keep_mode.startswith("none") else "first")
            todo.append(d)
        msgs, failed = [], False
        for s_ in todo:
            if add_step(s_):
                msgs.append(ss.flash)
            else:
                failed = True
                break
        ss.flash = "  \n".join(msgs) if msgs else None
        if msgs or not failed:
            st.rerun()

    with st.container(border=True):
        card_title("Fill blank cells")
        c1, c2, c3 = st.columns(3)
        fcols = c1.multiselect("Columns (blank = all)", cols, key=k("fm_cols"))
        method = c2.selectbox("Fill with", ["value", "mean", "median", "most common", "previous value",
                                            "next value"], key=k("fm_method"))
        fval = c3.text_input("Value", key=k("fm_val"), disabled=method != "value")
        if st.button("Fill blanks", key=k("fm_go")):
            apply({"op": "fill_missing", "columns": fcols, "method": method, "value": fval})

    with st.container(border=True):
        card_title("Find similar / misspelled values", "e.g. 'Muhammad Ali' vs 'Mohammad Ali'")
        if not tcols:
            note("No text columns to check.")
        else:
            c1, c2 = st.columns(2)
            fz_col = c1.selectbox("Column", tcols, key=k("fz_col"))
            thr = c2.slider("Similarity needed", 0.75, 0.99, 0.88, 0.01, key=k("fz_thr"))
            if st.button("Find similar values", key=k("fz_go")):
                ss.fz = (ss.ver, fz_col, core.fuzzy_pairs(df[fz_col], thr))
            if ss.fz and ss.fz[0] == ss.ver:
                pairs = ss.fz[2]
                if pairs.empty:
                    st.success("No similar values found.")
                else:
                    st.write(f"{len(pairs)} possible match(es) in **{ss.fz[1]}**. Tick the ones to merge "
                             "(the more common spelling is kept):")
                    pairs = pairs.assign(Apply=False)
                    edited = st.data_editor(pairs, hide_index=True, width="stretch", key=k("fz_edit"),
                                            disabled=[c for c in pairs.columns if c != "Apply"])
                    if st.button("Standardize ticked values", key=k("fz_apply"), type="primary"):
                        sel = edited[edited["Apply"]]
                        if sel.empty:
                            st.warning("Tick at least one row first.")
                        else:
                            apply({"op": "map_values", "column": ss.fz[1],
                                   "mapping": dict(zip(sel["Replace"], sel["Keep"]))})


def page_transform():
    head("Transform", "Reshape your data. Every change is a step you can undo.")
    with st.expander("Filter rows", expanded=True):
        c1, c2, c3 = st.columns([2, 2, 3])
        f_col = c1.selectbox("Column", cols, key=k("f_col"))
        f_op = c2.selectbox("Condition", core.FILTER_OPS, key=k("f_op"))
        f_val = c3.text_input("Value (for 'in list' separate with commas)", key=k("f_val"),
                              disabled=f_op in ("is blank", "is not blank"))
        f_mode = st.radio("Then", ["Keep matching rows", "Remove matching rows"], horizontal=True, key=k("f_mode"))
        try:
            n = int(core.filter_mask(df[f_col], f_op, f_val).sum())
            st.caption(f"{n:,} of {len(df):,} rows match")
        except Exception as e:
            st.caption(f"{e}")
        if st.button("Apply filter", key=k("f_go"), type="primary"):
            apply({"op": "filter", "column": f_col, "cond": f_op, "value": f_val,
                   "mode": "keep" if f_mode.startswith("Keep") else "remove"})

    with st.expander("Find & replace"):
        c1, c2, c3 = st.columns(3)
        r_col = c1.selectbox("Column", ["(all text columns)"] + cols, key=k("r_col"))
        r_find = c2.text_input("Find", key=k("r_find"))
        r_rep = c3.text_input("Replace with", key=k("r_rep"))
        c1, c2 = st.columns(2)
        r_regex = c1.checkbox("Regular expression", False, key=k("r_regex"))
        r_case = c2.checkbox("Match case", False, key=k("r_case"))
        if st.button("Replace", key=k("r_go"), type="primary"):
            apply({"op": "replace", "column": r_col, "find": r_find, "replace": r_rep,
                   "regex": r_regex, "case": r_case})

    with st.expander("Sort"):
        s_cols = st.multiselect("Sort by", cols, key=k("s_cols"))
        s_asc = st.radio("Order", ["Ascending (AZ, smalllarge)", "Descending"], horizontal=True, key=k("s_asc"))
        if st.button("Sort", key=k("s_go"), type="primary"):
            if s_cols:
                apply({"op": "sort", "columns": s_cols, "ascending": s_asc.startswith("Asc")})
            else:
                st.warning("Pick at least one column.")

    with st.expander("Columns: rename, drop, keep"):
        st.write("**Rename** – edit the names in the right-hand column:")
        ren = st.data_editor(pd.DataFrame({"Column": cols, "New name": cols}), hide_index=True,
                             disabled=["Column"], width="stretch", key=k("ren"))
        if st.button("Apply renames", key=k("ren_go"), type="primary"):
            mapping = {a: b.strip() for a, b in zip(ren["Column"], ren["New name"])
                       if a != b and str(b).strip()}
            if mapping:
                apply({"op": "rename", "mapping": mapping})
            else:
                st.warning("You haven't changed any names.")
        c1, c2 = st.columns(2)
        drop = c1.multiselect("Drop these columns", cols, key=k("drop"))
        if c1.button("Drop", key=k("drop_go")) and drop:
            apply({"op": "drop_columns", "columns": drop})
        keep = c2.multiselect("Keep only these columns (in this order)", cols, key=k("keep"))
        if c2.button("Keep only", key=k("keep_go")) and keep:
            apply({"op": "keep_columns", "columns": keep})

    with st.expander("Calculated column (like an Excel formula)"):
        st.caption("Examples: `Qty * Price`  |  `Price * 1.17`  |  `` `Unit Price` * Qty `` "
                   "(put names with spaces in backticks)")
        c1, c2 = st.columns([1, 2])
        ac_name = c1.text_input("New column name", key=k("ac_name"))
        ac_expr = c2.text_input("Expression", key=k("ac_expr"))
        ac_formula = st.checkbox("Write it into the file as a live Excel formula", True, key=k("ac_formula"),
                                 help="The column in your file contains real formulas (for example =E2*F2) "
                                      "that update when you edit the numbers in Excel.")
        if ac_expr.strip() and ac_formula:
            letters = {str(c): core.get_column_letter(i + 1) for i, c in enumerate(df.columns)}
            tpl = core.excel_formula_template(ac_expr, letters)
            first = (ss.src["header"] if ss.src else 0) + 2
            st.caption(f"In the file: `{tpl.format(r=first)}`" if tpl else
                       "This expression uses something Excel formulas cannot mirror, so the values will be written instead.")
        if st.button("Add column", key=k("ac_go"), type="primary"):
            apply({"op": "add_column", "name": ac_name, "expression": ac_expr, "as_formula": ac_formula})

    with st.expander("Group calculation (SUMIF per group, rank, % of total, running total)"):
        st.caption("Adds a column that looks at the whole group, e.g. total sales of each customer on every row.")
        c1, c2, c3 = st.columns(3)
        gc_val = c1.selectbox("Value column", cols, key=k("gc_val"))
        gc_fn = c2.selectbox("Calculation", ["sum", "mean", "median", "min", "max", "count", "nunique",
                                             "rank (biggest = 1)", "percent of group total", "running total"],
                             key=k("gc_fn"))
        gc_grp = c3.multiselect("…per group (blank = whole column)", cols, key=k("gc_grp"))
        gc_name = st.text_input("New column name", key=k("gc_name"))
        if st.button("Add calculation", key=k("gc_go"), type="primary"):
            apply({"op": "group_calc", "column": gc_val, "func": gc_fn, "groups": gc_grp, "name": gc_name})

    with st.expander("Date parts (year, month, weekday, quarter…)"):
        c1, c2 = st.columns([1, 2])
        dp_col = c1.selectbox("Date column", cols, key=k("dp_col"))
        dp_parts = c2.multiselect("Add columns", ["Year", "Month", "Month name", "Day", "Weekday", "Quarter",
                                                  "Week", "Year-Month"], default=["Year", "Month name"], key=k("dp_parts"))
        dp_df = st.checkbox("Text dates are day-first (31/12/2026)", True, key=k("dp_df"))
        if st.button("Add date columns", key=k("dp_go"), type="primary"):
            apply({"op": "date_parts", "column": dp_col, "parts": dp_parts, "dayfirst": dp_df})

    with st.expander("Extract part of a text (numbers, email, domain…)"):
        presets = {"Numbers": r"\d+(?:\.\d+)?", "First number": r"(\d+(?:\.\d+)?)", "Email address": r"[\w.+-]+@[\w-]+\.[\w.-]+",
                   "Domain of an email": r"@([\w-]+\.[\w.-]+)", "First word": r"^(\S+)", "Last word": r"(\S+)$",
                   "Text in brackets": r"\(([^)]*)\)", "Custom pattern…": ""}
        c1, c2 = st.columns(2)
        ex_col = c1.selectbox("Column", cols, key=k("ex_col"))
        ex_pre = c2.selectbox("What to extract", list(presets), key=k("ex_pre"))
        ex_pat = st.text_input("Pattern (regular expression)", presets[ex_pre], key=k(f"ex_pat{ex_pre}"),
                               disabled=ex_pre != "Custom pattern…")
        ex_name = st.text_input("New column name", key=k("ex_name"))
        if st.button("Extract", key=k("ex_go"), type="primary"):
            apply({"op": "extract", "column": ex_col, "pattern": ex_pat or presets[ex_pre], "name": ex_name})

    with st.expander("Split / combine columns"):
        st.write("**Split one column into several** (e.g. full name first, last)")
        c1, c2, c3 = st.columns([2, 1, 2])
        sp_col = c1.selectbox("Column", cols, key=k("sp_col"))
        sp_del = c2.text_input("Separator", " ", key=k("sp_del"))
        sp_names = c3.text_input("New column names (comma separated)", key=k("sp_names"))
        sp_keep = st.checkbox("Keep the original column", True, key=k("sp_keep"))
        if st.button("Split", key=k("sp_go"), type="primary"):
            apply({"op": "split_column", "column": sp_col, "delimiter": sp_del,
                   "names": [x.strip() for x in sp_names.split(",") if x.strip()], "keep_original": sp_keep})
        st.write("**Combine columns into one**")
        c1, c2, c3 = st.columns([3, 1, 2])
        cb_cols = c1.multiselect("Columns", cols, key=k("cb_cols"))
        cb_sep = c2.text_input("Joiner", " ", key=k("cb_sep"))
        cb_name = c3.text_input("New column name", key=k("cb_name"))
        if st.button("Combine", key=k("cb_go"), type="primary"):
            apply({"op": "combine_columns", "columns": cb_cols, "separator": cb_sep, "name": cb_name})

    with st.expander("Change a column's type"):
        c1, c2, c3 = st.columns(3)
        cv_col = c1.selectbox("Column", cols, key=k("cv_col"))
        cv_to = c2.selectbox("Convert to", ["number", "date", "text"], key=k("cv_to"))
        cv_df = c3.checkbox("Dates are day-first", True, key=k("cv_df"))
        if st.button("Convert", key=k("cv_go"), type="primary"):
            apply({"op": "convert", "column": cv_col, "to": cv_to, "dayfirst": cv_df})


def page_pivot():
    head("Pivot", "Summarize your data and add the result, with an optional chart, to your workbook.")
    with st.container(border=True):
        c1, c2 = st.columns(2)
        p_rows = c1.multiselect("Rows", cols, key=k("p_rows"))
        p_cols = c2.multiselect("Columns (optional)", cols, key=k("p_cols"))
        c1, c2, c3 = st.columns(3)
        how = c2.selectbox("Calculation", ["sum", "mean", "count", "min", "max", "nunique"], key=k("p_how"))
        p_vals = c1.multiselect("Values", cols if how in ("count", "nunique") else ncols,
                                default=ncols[:1] if how not in ("count", "nunique") else None, key=k("p_vals"))
        p_tot = c3.checkbox("Totals", True, key=k("p_tot"))
    if not (p_rows and p_vals):
        note("Pick at least one field for Rows and one for Values.")
        return
    try:
        pv = core.pivot(df, p_rows, p_cols, p_vals, how, p_tot)
    except Exception as e:
        st.error(f"Could not build the pivot: {e}")
        return
    st.dataframe(pv, width="stretch", hide_index=True)
    with st.container(border=True):
        card_title("Add to the workbook")
        place, sname = placement_ui("p", "Pivot")
        chart = None
        can_chart = len(p_rows) == 1
        want = st.checkbox("Also add a chart", can_chart, key=kc("p_wantchart"), disabled=not can_chart)
        if not can_chart:
            st.caption("A chart needs exactly one Rows field.")
        if want and can_chart:
            body_ = pv.iloc[:-1] if p_tot and len(pv) > 1 else pv
            sc = [c for c in body_.columns[1:] if not (p_tot and str(c).endswith("Total"))]
            ptab = body_[[body_.columns[0]] + sc].set_index(body_.columns[0])
            c1, c2 = st.columns(2)
            kind = c1.selectbox("Chart type", ["column", "bar", "line", "area", "pie"], key=kc("p_kind"))
            title = c2.text_input("Chart title", f"{', '.join(map(str, p_vals))} by {p_rows[0]}", key=kc("p_title"))
            sty = chart_style_ui("pc", sc, list(ptab.index), kind)
            stacked = st.checkbox("Stack the series", False, key=kc("p_stack")) if len(sc) > 1 and kind != "pie" else False
            chart_preview(ptab, kind, sty, stacked)
            chart = {"kind": kind, "title": title, "x_title": str(p_rows[0]), "y_title": f"{how} of {p_vals[0]}",
                     "colors": sty["colors"], "vary": sty["vary"], "stacked": stacked}
        if st.button("Add pivot to the workbook", type="primary", key=kc("p_add"), icon=":material/add:"):
            add_output({"sheet": sname, "df": pv, "place": place, "chart": chart, "bold_last": bool(p_tot)})
            st.rerun()


def page_charts():
    head("Charts", "Build a chart, choose its colors, and add it to your workbook.")
    CT = ["Column", "Bar", "Line", "Area", "Pie", "Scatter", "Histogram"]
    with st.container(border=True):
        def_x = next((c for c in cols if core.kind_of(df[c]) in ("text", "date")
                      and 2 <= df[c].nunique() <= 30 and df[c].nunique() <= 0.7 * len(df)), cols[0])
        c1, c2, c3 = st.columns(3)
        ctype = c1.selectbox("Chart type", CT, key=k("ch_type"))
        tab_, x_title, y_title, series, default_title = None, "", "", [], ""
        if ctype == "Histogram":
            h_col = c2.selectbox("Column", ncols or cols, key=k("ch_hcol"))
            bins = c3.slider("Number of bars", 5, 60, 20, key=k("ch_bins"))
        elif ctype == "Scatter":
            sx = c2.selectbox("X (number)", ncols or cols, key=k("ch_sx"))
            sy = c3.selectbox("Y (number)", [c for c in (ncols or cols) if c != sx] or cols, key=k("ch_sy"))
        else:
            cx = c2.selectbox("X axis (categories or dates)", cols, index=cols.index(def_x), key=k("ch_x"))
            cy = c3.multiselect("Values", cols, default=ncols[:1], key=k("ch_y"), max_selections=1 if ctype == "Pie" else None)
            c1, c2, c3 = st.columns(3)
            cagg = c1.selectbox("Calculation", ["sum", "mean", "count", "min", "max"], key=k("ch_agg"))
            cper = c2.selectbox("Group dates by", ["none", "day", "week", "month", "quarter", "year"], key=k("ch_per"))
            cgrp = c3.selectbox("Split into series by (optional)", ["(none)"] + tcols, key=k("ch_grp"),
                                disabled=ctype == "Pie")
    try:
        kind = {"Column": "column", "Bar": "bar", "Line": "line", "Area": "area", "Pie": "pie",
                "Scatter": "scatter", "Histogram": "column"}[ctype]
        if ctype == "Histogram":
            tab_ = core.histogram_table(df[h_col], bins)
            x_title, y_title, default_title = str(h_col), "Rows", f"Distribution of {h_col}"
        elif ctype == "Scatter":
            tab_ = df[[sx, sy]].dropna().head(2000)
            tab_ = tab_.set_index(sx)
            x_title, y_title, default_title = str(sx), str(sy), f"{sy} vs {sx}"
        elif cy:
            tab_ = core.chart_table(df, cx, cy, cagg, None if (cgrp == "(none)" or ctype == "Pie") else cgrp, cper)
            x_title, y_title = str(cx), f"{cagg} of {', '.join(map(str, cy))}"
            default_title = f"{', '.join(map(str, cy))} by {cx}"
        else:
            note("Pick at least one column for Values.")
            return
    except Exception as e:
        st.error(f"Could not prepare the chart: {e}")
        return
    series = list(tab_.columns)
    with st.container(border=True):
        card_title("Title and colors")
        c1, c2, c3 = st.columns(3)
        title = c1.text_input("Chart title", default_title, key=kc(f"ch_title_{default_title}"))
        xt = c2.text_input("Horizontal axis title", x_title, key=kc(f"ch_xt_{x_title}"))
        yt = c3.text_input("Vertical axis title", y_title, key=kc(f"ch_yt_{y_title}"))
        sty = chart_style_ui("ch", series, list(tab_.index) if kind != "scatter" else [], kind)
        stacked = (st.checkbox("Stack the series", False, key=kc("ch_stack"))
                   if len(series) > 1 and kind in ("column", "bar", "area") else False)
    try:
        chart_preview(tab_, kind, sty, stacked, height=380)
    except Exception as e:
        st.error(f"Could not draw the preview: {e}")
    with st.expander("Chart data"):
        st.dataframe(tab_, width="stretch")
    with st.container(border=True):
        card_title("Add to the workbook")
        place, sname = placement_ui("ch", (title or "Chart")[:28])
        if st.button("Add chart to the workbook", type="primary", key=kc("ch_add"), icon=":material/add_chart:"):
            add_output({"sheet": sname, "df": tab_.reset_index(), "place": place,
                        "chart": {"kind": kind, "title": title, "x_title": xt, "y_title": yt,
                                  "colors": sty["colors"], "vary": sty["vary"], "stacked": stacked}},
                       f"Added chart '{title}' to {file_name()}.")
            st.rerun()


def page_split():
    head("Split", "Create a sheet for each value of a column, inside your workbook.")
    with st.container(border=True):
        sp_by = st.selectbox("Split by column", cols, key=k("split_by"))
        groups = df[sp_by].nunique(dropna=False)
        st.caption(f"{groups:,} distinct value(s)")
        st.dataframe(df[sp_by].value_counts(dropna=False).rename("Rows").reset_index().head(50),
                     width="stretch", hide_index=True)
        if groups > 60:
            st.warning("More than 60 sheets in one workbook is hard to use. Pick a column with fewer values, "
                       "or create separate files below.")
        elif st.button("Add a sheet for each value", type="primary", key=k("split_add"), icon=":material/call_split:"):
            parts = core.split_by(df, sp_by)
            add_output({"sheet": f"Split by {sp_by}", "multi": {f"{n}": g for n, g in parts.items()}},
                       f"Added {len(parts)} sheet(s) to {file_name()}.")
            st.rerun()
    with st.expander("Or create separate files (one .xlsx per value)"):
        if st.button("Build files", key=k("split_go")):
            ss.split_out = (ss.ver, sp_by, core.zip_bytes(core.split_files(df, sp_by)))
        if ss.split_out and ss.split_out[0] == ss.ver and ss.split_out[1] == sp_by:
            st.download_button("Download ZIP of separate files", ss.split_out[2], f"split_by_{sp_by}.zip",
                               "application/zip", key=k("split_dl2"), icon=":material/download:")


def page_compare():
    head("Compare", "Find exactly what is new, gone or different between two versions.")
    with st.container(border=True):
        mode = st.radio("Compare", ["Original upload vs my current data (what did my steps change?)",
                                    "My current data vs another file"], key=k("cmp_mode"))
        old = new = None
        if mode.startswith("Original"):
            old, new = ss.base, df
        else:
            fo = st.file_uploader("Older file", type=["xlsx", "xls", "csv"], key="cmp_up")
            if fo:
                try:
                    old, new = core.read_file(fo), df
                except Exception as e:
                    st.error(e)
        shared, key = [], []
        if old is not None:
            shared = [c for c in old.columns if c in new.columns]
            if not shared:
                st.error("The two tables have no column names in common.")
            else:
                key = st.multiselect("Key column(s): the unique ID of each row", shared, key=k("cmp_key"))
    if old is None or not shared or not key:
        return
    added, removed, changed = core.compare(old, new, key)
    for c, (lbl, v) in zip(st.columns(3), [("Added rows", len(added)), ("Removed rows", len(removed)),
                                           ("Changed cells", len(changed))]):
        c.metric(lbl, f"{v:,}")
    view = st.segmented_control("Show", ["Added", "Removed", "Changed"], default="Changed", key=k("cmp_view"),
                                label_visibility="collapsed") or "Changed"
    st.dataframe({"Added": added, "Removed": removed, "Changed": changed}[view].head(500), width="stretch",
                 hide_index=True)
    with st.container(border=True):
        card_title("Add to the workbook")
        if st.button("Add the comparison to the workbook", type="primary", key=k("cmp_add"), icon=":material/add:"):
            add_output({"sheet": "Comparison", "multi": {"Compare - Added": added, "Compare - Removed": removed,
                                                         "Compare - Changed": changed}},
                       f"Added 3 comparison sheets to {file_name()}.")
            st.rerun()


def page_validate():
    head("Validate", "Check your data against rules. Problem cells can be highlighted in your sheet.")
    with st.container(border=True):
        c1, c2 = st.columns(2)
        v_req = c1.multiselect("Must not be blank", cols, key=k("v_req"))
        v_num = c2.multiselect("Must be numbers", cols, key=k("v_num"))
        v_mail = c1.multiselect("Must be valid emails", cols, key=k("v_mail"))
        v_date = c2.multiselect("Must be valid dates", cols, key=k("v_date"))
        v_uni = c1.multiselect("Must be unique", cols, key=k("v_uni"))
        v_out = c2.multiselect("Flag unusual values (outliers)", cols, key=k("v_out"))
        v_rng = c1.multiselect("Number must be within a range", cols, key=k("v_rng"))
        v_allow = c2.multiselect("Must be one of an allowed list", cols, key=k("v_allow"))
        ranges = {}
        for c in v_rng:
            a, b = st.columns(2)
            ranges[c] = (a.number_input(f"{c}: minimum", value=0.0, key=k(f"lo{c}")),
                         b.number_input(f"{c}: maximum", value=1_000_000.0, key=k(f"hi{c}")))
        allowed = {}
        for c in v_allow:
            txt = st.text_input(f"Allowed values for {c} (comma separated)", key=k(f"al{c}"))
            allowed[c] = [x.strip() for x in txt.split(",") if x.strip()]
    if not any([v_req, v_num, v_mail, v_date, v_uni, v_out, ranges, allowed]):
        note("Tick at least one rule above.")
        return
    try:
        issues = core.validate(df, v_req, v_num, v_mail, v_uni, ranges, v_date, allowed, True, v_out)
    except Exception as e:
        st.error(f"Validation problem: {e}")
        return
    if issues.empty:
        st.success("No problems found with the selected rules.")
        return
    st.error(f"{len(issues):,} problem(s) in {issues['Excel Row'].nunique():,} row(s)")
    st.dataframe(issues.head(500), width="stretch", hide_index=True)
    bad_rows = sorted(set(issues["Excel Row"] - 2))
    hl = [(int(r) - 2, c) for r, c in zip(issues["Excel Row"], issues["Column"])]
    with st.container(border=True):
        card_title("Add to the workbook")
        hi = st.checkbox("Highlight the problem cells in the data sheet (red)", True, key=k("v_hi"))
        sp = st.checkbox("Also add 'Valid rows' and 'Problem rows' sheets", False, key=k("v_split"))
        if st.button("Add the results to the workbook", type="primary", key=k("v_add"), icon=":material/add:"):
            add_output({"sheet": "Issues", "df": issues, "place": "new"})
            if hi:
                add_output({"highlight": hl}, f"Added the Issues sheet and highlighted {len(hl)} cell(s).")
            if sp:
                add_output({"sheet": "Validation split", "multi": {"Valid rows": df.drop(index=bad_rows),
                                                                    "Problem rows": df.loc[bad_rows]}})
            st.rerun()


def page_ai():
    head("AI Assistant", "Describe the job in plain English. Claude writes the code, you review it, then run it.")
    if not ss.api_key:
        st.markdown("""<div class="setup"><b>One-time setup: add your API key</b>
<ol><li>Sign in at <b>platform.claude.com</b> (the Claude Console) and add a little credit.</li>
<li>Open <b>API keys</b> and click <b>Create key</b>. Copy it.</li>
<li>Here in this app: open the <b>sidebar AI key</b> and paste it. Click <b>Test key</b>, then <b>Save</b> to remember it.</li>
<li>Run <code>python -m pip install anthropic</code> once, then restart the app.</li></ol></div>""",
                    unsafe_allow_html=True)
    else:
        st.markdown('<span class="badge ok">API key set</span> &nbsp; <span style="color:#62786F;font-size:.85rem">'
                    'Change it in the sidebar AI key</span>', unsafe_allow_html=True)
    samples = st.checkbox("Also send the first 5 rows (otherwise only column names and types are sent)", False,
                          key="ai_samples")
    st.caption("Privacy: your full data never leaves your computer; only what is described above is sent.")
    with st.container(border=True):
        c1, c2 = st.columns([1, 3])
        if c1.button("Suggest what to clean", key=k("ai_sug"), disabled=not ss.api_key):
            with st.spinner("Asking Claude…"):
                try:
                    ss.ai_tip = core.ai_suggest_cleaning(df, ss.api_key, ss.ai_model, samples)
                except Exception as e:
                    ss.ai_tip = f"AI request failed: {e}"
        if ss.get("ai_tip"):
            st.markdown(ss.ai_tip)
    with st.container(border=True):
        req = st.text_area("What should be done?", key=k("ai_req"), height=90,
                           placeholder="e.g. Remove orders under 500, add a column with 17% tax, and sort by date")
        if st.button("Generate code", key=k("ai_go"), type="primary", disabled=not ss.api_key):
            if not req.strip():
                st.warning("Describe what you want first.")
            else:
                with st.spinner("Claude is writing code…"):
                    try:
                        ss["ai_code_edit"] = core.ai_generate_code(req, df, ss.api_key, ss.ai_model, samples)
                        ss.ai_result = None
                    except Exception as e:
                        st.error(f"AI request failed: {e}")
        if ss.get("ai_code_edit"):
            code = st.text_area("Generated code (read it, edit it if you like)", key="ai_code_edit", height=220)
            problems = core.check_code(code)
            if problems:
                st.error("This code is not allowed to run:\n- " + "\n- ".join(problems))
            elif st.button("Run on my data", key=k("ai_run")):
                try:
                    ss.ai_result = core.run_ai_code(code, df)
                except Exception as e:
                    st.error(f"The code failed: {e}")
    if ss.ai_result is not None:
        res = ss.ai_result
        st.success(f"Result: {len(res):,} rows × {res.shape[1]} columns")
        st.dataframe(res.head(200), width="stretch")
        c1, c2 = st.columns(2)
        if c1.button("Add as a new sheet in the workbook", key=k("ai_sheet"), type="primary"):
            add_output({"sheet": "AI result", "df": res, "place": "new"})
            st.rerun()
        if c2.button("Use as my working data (steps reset)", key=k("ai_use")):
            set_base(res, ss.names, ss.src, force=True)
            ss.flash = "AI result is now your working data"
            st.rerun()
    st.caption("The code check is a basic safety filter, not a perfect sandbox. Always read the code before running it.")


def page_email():
    head("Email", "Send the finished workbook as an attachment.")
    st.caption("For Gmail use `smtp.gmail.com`, port 465, and an **App Password** "
               "(Google Account, Security, 2-Step Verification, App passwords). "
               "Your password is used once and is never saved.")
    with st.form("mailform"):
        c1, c2 = st.columns(2)
        host = c1.text_input("SMTP server", "smtp.gmail.com")
        port = c2.number_input("Port", 1, 65535, 465)
        user = c1.text_input("Your email")
        pw = c2.text_input("App password", type="password")
        to = st.text_input("Send to (several: separate with commas)")
        subj = st.text_input("Subject", "Excel report")
        body = st.text_area("Message", "Hello,\n\nPlease find the report attached.")
        fname = st.text_input("Attachment name", file_name())
        sent = st.form_submit_button("Send", type="primary")
    if sent:
        if not (user and pw and to):
            st.warning("Fill in your email, app password and the recipient.")
        else:
            try:
                fname = fname if fname.lower().endswith(".xlsx") else fname + ".xlsx"
                core.send_email(host, port, user, pw, to, subj, body, {fname: build_current_workbook()})
                st.success("Email sent.")
            except Exception as e:
                st.error(f"Could not send: {e}")


METHODS = ["Exact", "Fuzzy", "Range", "Keyword", "Summarize", "Join"]
METHOD_HELP = {
    "Exact": "Like XLOOKUP or VLOOKUP, but forgiving: it ignores spaces, capital letters and 1 versus 1.0. "
             "You choose what happens when several rows match.",
    "Fuzzy": "Finds the closest name even with typos, different spelling or word order "
             "(Muhamad Ali matches Muhammad Ali, Khan Ali matches Ali Khan).",
    "Range": "For slabs and effective dates: the tax rate for a salary, the price valid on an order date, "
             "the commission band for a sales figure.",
    "Keyword": "File 2 holds keywords; each text in file 1 gets the category of the keyword it contains "
               "(UBER EATS #123 becomes Food).",
    "Summarize": "Like SUMIFS or COUNTIFS: for each row, add up, count, average or list every matching row "
                 "of file 2, for example the total paid per customer.",
    "Join": "Classic merge. Keep only matches (inner), everything from both files (outer), or all rows of one side.",
}
MODE_OF = {"Exact": "exact", "Fuzzy": "fuzzy", "Range": "approx", "Keyword": "contains",
           "Summarize": "aggregate", "Join": "join"}


def page_lookup():
    head("Lookup", "Bring columns from a second file into your data.")
    right, fpath, fsheet, fbytes, fname2 = None, None, None, None, ""
    with st.container(border=True):
        card_title("1. File to look up in", "your current data is file 1")
        src = st.segmented_control("Source", ["Upload a file", "File on this computer"], default="Upload a file",
                                   key=kc("lk_src"), label_visibility="collapsed") or "Upload a file"
        try:
            if src == "Upload a file":
                f2 = st.file_uploader("File 2", type=["xlsx", "xls", "csv"], key="join_up",
                                      label_visibility="collapsed")
                if f2:
                    sheets2 = core.sheet_names(f2)
                    sh2 = st.selectbox("Sheet of file 2", sheets2, key="join_sheet") if len(sheets2) > 1 else sheets2[0]
                    fsig = (f2.name, f2.size, sh2)
                    if not ss.lk_file or ss.lk_file[0] != fsig:
                        ss.lk_file = (fsig, core.read_file(f2, sh2))
                    right, fname2, fbytes = ss.lk_file[1], f2.name, f2.getvalue()
                    fsheet = sh2 if len(sheets2) > 1 else None
            else:
                p = st.text_input("Full path of the file", key=kc("lk_path"),
                                  placeholder=r"D:\Masters\customers.xlsx")
                st.caption("In File Explorer, hold Shift, right-click the file and choose 'Copy as path'. "
                           "Lookups on a file path are saved in your recipe and re-read the file on every run, "
                           "so they work in batch runs and on a schedule.")
                if p.strip():
                    pth = core.clean_path(p)
                    if not pth.is_file():
                        st.error(f"File not found: {pth}")
                    else:
                        sheets2 = core.sheet_names(pth)
                        sh2 = st.selectbox("Sheet of file 2", sheets2, key=kc("lk_psheet")) if len(sheets2) > 1 else sheets2[0]
                        right = core.read_cached(pth, sh2 if len(sheets2) > 1 else None)
                        fpath, fsheet, fname2 = str(pth), (sh2 if len(sheets2) > 1 else None), pth.name
        except Exception as e:
            right = None
            st.error(f"Could not read file 2: {e}")
    if right is None:
        return
    rcols = list(right.columns)
    with st.container(border=True):
        card_title("2. Method")
        method = st.segmented_control("Method", METHODS, default="Exact", key=kc("lk_method"),
                                      label_visibility="collapsed") or "Exact"
        st.caption(METHOD_HELP[method])
    with st.container(border=True):
        card_title("3. Match on")
        single = method in ("Range", "Keyword")
        c1, c2 = st.columns(2)
        if single:
            lk = [c1.selectbox("Column in file 1", cols, key=kc("lk_l1"))]
            rk = [c2.selectbox("Column in file 2" + (" (keywords)" if method == "Keyword" else " (slab start or date)"),
                               rcols, key=kc("lk_r1"))]
        else:
            lk = c1.multiselect("Key column(s) in file 1", cols, key=kc("lk_l"))
            rk = c2.multiselect("Key column(s) in file 2 (same order)", rcols, key=kc("lk_r"))
        opts = {}
        if method == "Summarize":
            st.write("**What to calculate** for each key (choose (skip) to ignore a column):")
            cand = [c for c in rcols if c not in rk]
            tbl = pd.DataFrame({"Column": cand, "Calculation": [
                "sum" if pd.api.types.is_numeric_dtype(right[c]) else "(skip)" for c in cand]})
            ed = st.data_editor(tbl, hide_index=True, width="stretch", disabled=["Column"], key=kc("lk_aggs"),
                                column_config={"Calculation": st.column_config.SelectboxColumn(
                                    "Calculation", options=core.AGG_FUNCS, required=True)})
            opts["aggs"] = dict(zip(ed["Column"], ed["Calculation"]))
            bring = None
        else:
            bring = st.multiselect("Columns to bring from file 2 (blank = all)",
                                   rcols if method == "Join" else [c for c in rcols if c not in rk],
                                   key=kc(f"lk_bring_{method}"))
        c1, c2, c3 = st.columns(3)
        if method == "Exact":
            opts["match"] = {"the first match": "first", "the last match": "last", "all matches (joined with ;)": "all"}[
                c1.selectbox("If several rows match, use", ["the first match", "the last match",
                                                            "all matches (joined with ;)"], key=kc("lk_match"))]
            opts["ignore_symbols"] = c2.checkbox("Ignore spaces and symbols (A-101 = A101)", False, key=kc(f"lk_sym_{method}"))
            opts["ignore_order"] = c3.checkbox("Ignore word order", False, key=kc(f"lk_ord_{method}"))
        if method == "Fuzzy":
            opts["threshold"] = c1.slider("How similar", 0.50, 0.99, 0.85, 0.01, key=kc("lk_thr"))
            opts["ignore_order"] = c2.checkbox("Ignore word order", True, key=kc(f"lk_ord_{method}"))
            opts["ignore_symbols"] = c3.checkbox("Ignore spaces and symbols", False, key=kc(f"lk_sym_{method}"))
        if method == "Range":
            opts["direction"] = {"Biggest value not above mine (slabs)": "backward",
                                 "Smallest value not below mine": "forward", "Nearest either way": "nearest"}[
                c1.selectbox("Pick the row with", ["Biggest value not above mine (slabs)",
                                                   "Smallest value not below mine", "Nearest either way"],
                             key=kc("lk_dir"))]
            opts["dayfirst"] = c2.checkbox("Text dates are day-first", True, key=kc("lk_dfirst"))
        if method != "Join":
            host = c3 if method in ("Exact", "Fuzzy", "Range") else c1
            opts["not_found"] = host.text_input("Value if not found (optional)", key=kc(f"lk_nf_{method}")) or None
        if method == "Join":
            opts["how"] = c1.selectbox("Keep", ["left", "inner", "outer", "right"], key=kc("lk_how"),
                                       help="left = every row of file 1; inner = only matches; outer = everything")
            opts["first_match_only"] = c2.checkbox("Only first match per key", True, key=kc("lk_first"))
        run = st.button("Run lookup", type="primary", key=kc("lk_run"))

    if run:
        try:
            if not lk or not rk:
                raise ValueError("Pick the key column(s) in both files.")
            spec = {"mode": MODE_OF[method], "left_on": lk, "right_on": rk, "return_cols": bring or [],
                    "options": opts}
            with st.spinner("Matching..."):
                res, stats, report = core.run_lookup_spec(df, right, spec)
            ss.lk_n = ss.get("lk_n", 0) + 1
            ss.lk = {"n": ss.lk_n, "ver": ss.ver, "res": res, "stats": stats, "report": report,
                     "left_key": lk[0], "method": method, "file": fname2, "spec": spec,
                     "path": fpath, "sheet": fsheet, "bytes": fbytes}
        except Exception as e:
            ss.lk = None
            st.error(f"Lookup problem: {e}")

    if ss.lk and ss.lk["ver"] == ss.ver:
        R_ = ss.lk
        st.divider()
        for c, (lbl, v) in zip(st.columns(max(len(R_["stats"]), 1)), R_["stats"].items()):
            c.metric(lbl, f"{v:,}")
        view = st.segmented_control("View", ["Result preview", f"Unmatched keys ({len(R_['report'])})"],
                                    default="Result preview", key=kc("lk_view"),
                                    label_visibility="collapsed") or "Result preview"
        if view == "Result preview":
            st.dataframe(R_["res"].head(300), width="stretch", column_config=dcfg(R_["res"]))
        else:
            rep = R_["report"]
            if rep.empty:
                st.success("Every key found a match, or there is nothing to suggest." if R_["method"] in ("Exact", "Fuzzy")
                           else "Suggestions are available for Exact and Fuzzy lookups.")
            else:
                st.write("These keys in file 1 found no match. The closest spelling in file 2 is suggested. "
                         "Tick the ones to fix in your data, then run the lookup again.")
                ed_ = rep.assign(Fix=rep["Score %"].fillna(0) >= 90)[["Fix"] + list(rep.columns)]
                edited = st.data_editor(ed_, hide_index=True, width="stretch", key=kc(f"lk_fix{R_['n']}"),
                                        disabled=list(rep.columns))
                if core.kind_of(df[R_["left_key"]]) != "text":
                    st.caption("Fixing is available for text key columns only.")
                elif st.button("Fix ticked keys in my data", key=kc("lk_fixgo"), type="primary"):
                    sel = edited[edited["Fix"] & (edited["Closest in file 2"] != "")]
                    if sel.empty:
                        st.warning("Tick at least one row that has a suggestion.")
                    else:
                        apply({"op": "map_values", "column": R_["left_key"],
                               "mapping": dict(zip(sel["Key in file 1"], sel["Closest in file 2"]))})
        c1, c2 = st.columns(2)
        with c1:
            if len(R_["report"]) and st.button("Add the unmatched keys to the workbook", key=kc("lk_unm"),
                                               icon=":material/add:"):
                add_output({"sheet": "Unmatched keys", "df": R_["report"], "place": "new"})
                st.rerun()
        with c2:
            if st.button("Add the lookup columns to my data", key=kc("lk_commit"), type="primary",
                         icon=":material/add:",
                         help="The new columns are written into your sheet. The lookup is saved as a step, "
                              "so it also runs inside recipes."):
                path = R_["path"] or core.store_lookup_file(R_["file"], R_["bytes"])
                apply({"op": "lookup", "file": path, "sheet": R_["sheet"], **R_["spec"]})


def need_recipe():
    """True if at least one saved recipe exists. Otherwise offer to save the current steps right here."""
    if core.list_recipes():
        return True
    with st.container(border=True):
        card_title("No saved recipe yet", "a recipe is a named copy of your steps")
        if not ss.steps:
            note("Apply some steps first (Clean, Transform or Lookup), then come back to save them.")
        else:
            st.dataframe(pd.DataFrame({"Step": range(1, len(ss.steps) + 1),
                                       "What it does": [core.describe_step(s_) for s_ in ss.steps]}),
                         hide_index=True, width="stretch",
                         column_config={"Step": st.column_config.NumberColumn("Step", width="small")})
            c1, c2 = st.columns([3, 1])
            nm = c1.text_input("Recipe name", key="quick_rec_name", placeholder="e.g. Monthly sales clean-up")
            c2.write("")
            c2.write("")
            if c2.button("Save recipe", type="primary", key="quick_rec_save", icon=":material/save:"):
                if nm.strip():
                    core.save_recipe(nm.strip(), ss.steps)
                    ss.flash = f"Saved recipe '{nm.strip()}'."
                    st.rerun()
                else:
                    st.warning("Give the recipe a name first.")
    return False


def _recipe_options(include_current=True):
    """{label: path or None}. None means 'the steps currently in the workspace'."""
    opts = {}
    if include_current and ss.steps:
        opts[f"Current steps ({len(ss.steps)}, not saved)"] = None
    for r in core.list_recipes():
        opts[f"{r['name']}  ({r['steps']} steps)"] = r["path"]
    return opts


def page_automation():
    head("Automation", "Record your steps once, then run them on any files, a folder, or a schedule.")
    section = st.segmented_control("Section", ["Recipes", "Run on files", "Watch a folder", "Schedule"],
                                   default="Recipes", key="auto_section", label_visibility="collapsed") or "Recipes"

    # ------------------------------------------------------------------ recipes
    if section == "Recipes":
        with st.container(border=True):
            card_title("Current steps", "what you have done so far")
            if ss.steps:
                st.dataframe(pd.DataFrame({"Step": range(1, len(ss.steps) + 1),
                                           "What it does": [core.describe_step(s_) for s_ in ss.steps]}),
                             hide_index=True, width="stretch",
                             column_config={"Step": st.column_config.NumberColumn("Step", width="small")})
                c1, c2 = st.columns([3, 1])
                name = c1.text_input("Recipe name", key=k("rec_name"), placeholder="e.g. Monthly sales clean-up")
                c2.write("")
                c2.write("")
                if c2.button("Save recipe", type="primary", key=k("rec_save"), icon=":material/save:"):
                    if not name.strip():
                        st.warning("Give the recipe a name first.")
                    else:
                        core.save_recipe(name.strip(), ss.steps)
                        ss.flash = f"Saved recipe '{name.strip()}'."
                        st.rerun()
            else:
                note("No steps yet. Everything you apply in Clean, Transform or Lookup is recorded here.")
        saved = core.list_recipes()
        with st.container(border=True):
            card_title("Saved recipes", f"{len(saved)} in the recipes folder")
            if not saved:
                st.caption("Nothing saved yet.")
            else:
                st.dataframe(pd.DataFrame(saved)[["name", "steps", "saved"]].rename(
                    columns={"name": "Recipe", "steps": "Steps", "saved": "Saved"}), hide_index=True, width="stretch")
                labels = {f"{r['name']}": r["path"] for r in saved}
                pick = st.selectbox("Recipe", list(labels), key=k("rec_pick"))
                c1, c2, c3 = st.columns(3)
                if c1.button("Apply to current data", key=k("rec_apply"), type="primary"):
                    try:
                        loaded = core.load_recipe_file(labels[pick])
                    except Exception as e:
                        st.error(f"Could not read the recipe: {e}")
                    else:
                        n_ok = 0
                        for s_ in loaded:
                            if not add_step(s_):
                                break
                            n_ok += 1
                        if n_ok == len(loaded):
                            ss.flash = f"Applied {n_ok} step(s) from '{pick}'."
                        if n_ok:
                            st.rerun()
                c2.download_button("Download", Path(labels[pick]).read_bytes(), Path(labels[pick]).name,
                                   "application/json", key=k("rec_dl"))
                if c3.button("Delete", key=k("rec_del")):
                    core.delete_recipe(labels[pick])
                    ss.flash = f"Deleted '{pick}'."
                    st.rerun()
        with st.container(border=True):
            card_title("Import a recipe file")
            rf = st.file_uploader("recipe.json", type=["json"], key="rec_up", label_visibility="collapsed")
            if rf and st.button("Add to my saved recipes", key=k("rec_imp")):
                try:
                    p = Path(rf.name)
                    data = json.load(rf)
                    steps_ = data["steps"] if isinstance(data, dict) else data
                    assert isinstance(steps_, list) and all(isinstance(x, dict) and "op" in x for x in steps_)
                    core.save_recipe(data.get("name", p.stem) if isinstance(data, dict) else p.stem, steps_)
                    ss.flash = "Recipe imported."
                    st.rerun()
                except Exception:
                    st.error("That does not look like a recipe file.")

    # ------------------------------------------------------------ run on files
    elif section == "Run on files":
        opts = _recipe_options()
        if not opts:
            need_recipe()
            return
        with st.container(border=True):
            card_title("Run a recipe on several files at once")
            files = st.file_uploader("Files to process", type=["xlsx", "xls", "csv"], accept_multiple_files=True,
                                     key="batch_up")
            c1, c2 = st.columns(2)
            choice = c1.selectbox("Recipe", list(opts), key=k("b_recipe"))
            hdr = c2.number_input("Header row", 1, 100, 1, key=k("b_hdr"))
            c1, c2 = st.columns(2)
            merge = c1.checkbox("Combine all files into one result", False, key=k("b_merge"))
            totals = c2.checkbox("Add a Total row", False, key=k("b_tot"))
            go = st.button("Run", type="primary", key=k("b_run"), disabled=not files, icon=":material/play_arrow:")
        if go:
            try:
                steps_ = ss.steps if opts[choice] is None else core.load_recipe_file(opts[choice])
                bar = st.progress(0.0, text="Starting...")
                res = core.process_files([(f.name, f) for f in files], steps_, merge, int(hdr) - 1, 0, totals,
                                         ss.get("zebra", False), ss.get("scales", False),
                                         progress=lambda p, n: bar.progress(p, text=f"Processed {n}"))
                bar.empty()
                ss.batch = {"res": res, "ver": ss.ver}
            except Exception as e:
                ss.batch = None
                st.error(f"Could not run: {e}")
        if ss.batch and ss.batch["ver"] == ss.ver:
            res = ss.batch["res"]
            okn = sum(r["ok"] for r in res)
            c1, c2, c3 = st.columns(3)
            c1.metric("Files", len(res))
            c2.metric("Succeeded", okn)
            c3.metric("Failed", len(res) - okn)
            st.dataframe(pd.DataFrame([{"File": r["name"], "Status": "Done" if r["ok"] else "Failed",
                                        "Rows": r["rows"], "Details": r["message"]} for r in res]),
                         hide_index=True, width="stretch")
            if okn == 1:
                r = next(x for x in res if x["ok"])
                st.download_button("Download result", r["data"], r["output_name"], XLSX, type="primary",
                                   key=k("b_dl1"), icon=":material/download:")
            elif okn > 1:
                st.download_button("Download all results (.zip)", core.results_zip(res), "processed_files.zip",
                                   "application/zip", type="primary", key=k("b_dlz"), icon=":material/download:")

    # ----------------------------------------------------------- watch a folder
    elif section == "Watch a folder":
        if not need_recipe():
            return
        saved = {f"{r['name']}": r["path"] for r in core.list_recipes()}
        with st.container(border=True):
            card_title("Process every new file that appears in a folder",
                       "runs in the background while this app is running")
            pick = st.selectbox("Recipe", list(saved), key="w_recipe")
            c1, c2 = st.columns(2)
            wi = c1.text_input("Input folder", key="w_in", placeholder=r"D:\incoming")
            wo = c2.text_input("Output folder", key="w_out", placeholder=r"D:\done")
            c1, c2, c3 = st.columns(3)
            interval = c1.number_input("Check every (seconds)", 2, 3600, 10, key="w_int")
            wm = c2.checkbox("Combine files into one result", False, key="w_merge")
            wt = c3.checkbox("Add a Total row", False, key="w_tot")
            b1, b2, _ = st.columns([1, 1, 3])
            if b1.button("Process folder now", key="w_once", icon=":material/play_arrow:"):
                try:
                    res = core.process_folder_once(saved[pick], wi, wo, wm, wt)
                    okn = sum(r["ok"] for r in res)
                    st.success(f"Processed {okn} of {len(res)} file(s) into {wo}")
                    for r in res:
                        if not r["ok"]:
                            st.error(f"{r['name']}: {r['message']}")
                except Exception as e:
                    st.error(str(e))
            if b2.button("Start watching", type="primary", key="w_start", icon=":material/visibility:"):
                try:
                    core.start_watcher(saved[pick], wi, wo, interval, wm, wt)
                    st.rerun()
                except Exception as e:
                    st.error(str(e))
        ws = core.watchers()
        with st.container(border=True):
            card_title("Active watchers", f"{len(ws)}")
            if not ws:
                st.caption("No folder is being watched.")
            for w in ws:
                badge = '<span class="badge ok">Running</span>' if w["running"] else '<span class="badge no">Stopped</span>'
                st.markdown(f"{badge} &nbsp; <b>{style.esc(w['in'])}</b> &rarr; {style.esc(w['out'])} "
                            f"&nbsp;<span style='color:#6B7785'>since {w['started']}</span>", unsafe_allow_html=True)
                st.code(core.tail_log(w["log"]) or "(no activity yet)", language=None)
                a, b = st.columns([1, 5])
                if a.button("Stop", key=f"stop_{w['key']}", icon=":material/stop:"):
                    core.stop_watcher(w["key"])
                    st.rerun()
                if b.button("Refresh log", key=f"ref_{w['key']}"):
                    st.rerun()

    # ----------------------------------------------------------------- schedule
    else:
        if not need_recipe():
            return
        saved = {f"{r['name']}": r["path"] for r in core.list_recipes()}
        with st.container(border=True):
            card_title("Run a recipe automatically on a schedule", "uses Windows Task Scheduler")
            pick = st.selectbox("Recipe", list(saved), key="s_recipe")
            c1, c2 = st.columns(2)
            si = c1.text_input("Input folder", key="s_in", placeholder=r"D:\incoming")
            so = c2.text_input("Output folder", key="s_out", placeholder=r"D:\done")
            c1, c2, c3 = st.columns(3)
            freq = c1.selectbox("How often", ["Daily", "Weekdays (Mon-Fri)", "Every hour"], key="s_freq")
            when = c2.time_input("At", value=pd.Timestamp("08:00").time(), key="s_time", disabled=freq == "Every hour")
            sm = c3.checkbox("Combine files into one result", False, key="s_merge")
            stt = st.checkbox("Add a Total row", False, key="s_tot")
            if st.button("Create schedule files", type="primary", key="s_go", icon=":material/event_repeat:"):
                if not si.strip() or not so.strip():
                    st.warning("Enter the input and output folders.")
                else:
                    sc = core.schedule_files(pick, saved[pick], si.strip(), so.strip(), when.strftime("%H:%M"),
                                             freq, sm, stt)
                    (core.APP_DIR / sc["bat_name"]).write_text(sc["bat"], encoding="utf-8", newline="")
                    ss.sched = {**sc, "path": str(core.APP_DIR / sc["bat_name"])}
        if ss.get("sched"):
            sc = ss.sched
            with st.container(border=True):
                card_title("Almost done", "one command to register the task")
                st.markdown(f"1. The runner file was created: `{sc['path']}`")
                st.markdown("2. Open **Command Prompt** (search for `cmd`) and paste this line, then press Enter:")
                st.code(sc["command"], language=None)
                st.markdown("3. The task now runs by itself. Output messages are written to the "
                            "`recipes` folder (file `schedule_...log`). To remove the task later: "
                            "`schtasks /Delete /TN \"Excel Studio - " + pick + "\" /F`")
                with st.expander("macOS / Linux (cron)"):
                    st.code(sc["cron"], language=None)
                st.download_button("Download the .bat file", sc["bat"].encode("utf-8"), sc["bat_name"],
                                   "text/plain", key="s_dl", icon=":material/download:")


PAGES = {"Overview": page_overview, "Clean": page_clean, "Transform": page_transform, "Lookup": page_lookup,
         "Pivot": page_pivot, "Charts": page_charts, "Compare": page_compare, "Validate": page_validate,
         "Split": page_split, "Automation": page_automation, "Email": page_email, "AI Assistant": page_ai}

st.markdown(style.context_bar(", ".join(ss.names), len(df), df.shape[1], len(ss.steps)), unsafe_allow_html=True)
PAGES[ss.page if ss.page in PAGES else "Overview"]()
if ss.page in ("Clean", "Transform", "Lookup"):
    sheet_preview()
autosave_if_needed()