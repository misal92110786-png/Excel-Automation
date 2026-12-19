"""Visual design for the app: restrained, business-application look."""
import html

CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');
:root{--accent:#1E6B47;--accent-d:#17563A;--accent-bg:#EAF3EE;--ink:#1F2933;--mute:#6B7785;
      --line:#E3E6EA;--bg:#F6F7F9;--card:#FFFFFF;--danger:#B42318;}
html, body, .stApp, [class*="st-"]:not([data-testid="stIconMaterial"]):not([class*="material"]),
button:not([data-testid="stIconMaterial"]), input, textarea, select{
  font-family:'Inter','Segoe UI',system-ui,-apple-system,Roboto,sans-serif;}
[data-testid="stIconMaterial"], .material-icons, [class*="material-symbols"], [class*="material-icons"]{
  font-family:'Material Symbols Rounded','Material Icons' !important;font-weight:normal;
  letter-spacing:normal;text-transform:none;font-feature-settings:'liga';-webkit-font-feature-settings:'liga';}
.stApp{background:var(--bg);color:var(--ink);font-size:14.5px;}
#MainMenu, footer, [data-testid="stDecoration"], .stDeployButton, [data-testid="stAppDeployButton"],
[data-testid="stMainMenu"], [data-testid="stToolbarActions"]{display:none !important;}
header[data-testid="stHeader"]{background:transparent;}
/* the button that re-opens a collapsed sidebar must always be visible */
[data-testid="stToolbar"]{display:flex !important;}
[data-testid="stExpandSidebarButton"]{display:flex !important;visibility:visible !important;
  position:fixed;top:12px;left:12px;z-index:1000002;background:#fff;border:1px solid #CDD3D9;border-radius:6px;
  padding:4px 6px;box-shadow:0 1px 3px rgba(16,24,40,.12);}
[data-testid="stExpandSidebarButton"]:hover{border-color:var(--accent);}
.block-container{padding-top:1.4rem !important;padding-bottom:3rem;max-width:1360px;}
h1,h2,h3,h4{color:var(--ink);letter-spacing:-.01em;}
p, li, label, .stMarkdown{font-size:.93rem;}
hr{border-color:var(--line) !important;margin:1rem 0 !important;}

/* ---------- sidebar ---------- */
[data-testid="stSidebar"]{background:#fff;border-right:1px solid var(--line);}
[data-testid="stSidebar"] [data-testid="stSidebarContent"]{padding:.2rem .4rem;}
.brand{display:flex;align-items:center;gap:9px;padding:6px 4px 10px;}
.brand .mark{width:10px;height:22px;background:var(--accent);border-radius:2px;}
.brand b{font-size:1.05rem;font-weight:700;color:var(--ink);letter-spacing:-.01em;}
.brand span{font-size:.74rem;color:var(--mute);margin-left:2px;}
.nav-label{font-size:.68rem;letter-spacing:.1em;text-transform:uppercase;color:var(--mute);
  font-weight:600;margin:14px 4px 2px;}
[data-testid="stSidebar"] [data-testid="stRadio"] > label{display:none !important;}
[data-testid="stSidebar"] [data-testid="stRadioGroup"], [data-testid="stSidebar"] [role="radiogroup"]{gap:1px !important;}
[data-testid="stSidebar"] [data-testid="stRadioOption"]{
  width:100%;padding:6px 10px;border-radius:6px;margin:0;border-left:3px solid transparent;}
[data-testid="stSidebar"] [data-testid="stRadioOption"] > div > div:not([data-testid="stMarkdownContainer"]){display:none !important;}
[data-testid="stSidebar"] [data-testid="stRadioOption"] p{font-size:.9rem;font-weight:500;color:#3B4856;margin:0;}
[data-testid="stSidebar"] [data-testid="stRadioOption"]:hover{background:#F2F4F6;}
[data-testid="stSidebar"] [data-testid="stRadioOption"][data-selected="true"]{
  background:var(--accent-bg);border-left-color:var(--accent);}
[data-testid="stSidebar"] [data-testid="stRadioOption"][data-selected="true"] p{color:var(--accent);font-weight:650;}
.step{display:flex;gap:9px;align-items:flex-start;padding:5px 0;font-size:.8rem;color:var(--ink);line-height:1.35;
  border-bottom:1px solid #EFF1F3;}
.step .n{color:var(--mute);min-width:16px;font-variant-numeric:tabular-nums;}
.empty-steps{font-size:.8rem;color:var(--mute);padding:2px 0 6px;}

/* ---------- page header ---------- */
.ctx{display:flex;gap:10px;align-items:center;flex-wrap:wrap;font-size:.8rem;color:var(--mute);margin:0 0 14px;}
.ctx b{color:var(--ink);font-weight:600;}
.ctx i{width:3px;height:3px;border-radius:50%;background:#B8C0C8;display:inline-block;}
.ph{margin:2px 0 16px;}
.ph h2{margin:0;font-size:1.5rem;font-weight:700;padding:0;letter-spacing:-.02em;}
.ph p{margin:3px 0 0;color:var(--mute);font-size:.92rem;}
.ct{font-size:.93rem;font-weight:650;color:var(--ink);margin-bottom:6px;}
.ct small{font-weight:400;color:var(--mute);margin-left:8px;font-size:.8rem;}

/* ---------- containers & metrics ---------- */
div[data-testid="stVerticalBlockBorderWrapper"]{border-color:var(--line) !important;border-radius:8px !important;
  background:var(--card);}
[data-testid="stMetric"]{background:var(--card);border:1px solid var(--line);border-radius:8px;padding:12px 16px;min-height:92px;}
[data-testid="stMetricLabel"] p{font-size:.74rem !important;font-weight:600;color:var(--mute);
  text-transform:uppercase;letter-spacing:.04em;white-space:nowrap;}
[data-testid="stMetricValue"]{font-size:1.55rem !important;font-weight:650;color:var(--ink);}
[data-testid="stExpander"]{border:1px solid var(--line) !important;border-radius:8px !important;background:var(--card);}
[data-testid="stExpander"] summary{font-weight:600;font-size:.9rem;}
[data-testid="stDataFrame"], [data-testid="stDataEditor"]{border:1px solid var(--line);border-radius:8px;overflow:hidden;}
[data-testid="stForm"]{border:1px solid var(--line);border-radius:8px;background:var(--card);}
[data-testid="stAlert"]{border-radius:8px;}

/* ---------- buttons & inputs ---------- */
.stButton > button, .stDownloadButton > button, [data-testid="stFormSubmitButton"] > button{
  border-radius:6px;font-weight:550;border:1px solid #CDD3D9;padding:.4rem .95rem;background:#fff;color:var(--ink);
  box-shadow:none;transition:background .1s,border-color .1s;}
.stButton > button:hover, .stDownloadButton > button:hover{border-color:var(--accent);color:var(--accent);background:#fff;}
button[data-testid="stBaseButton-primary"], button[data-testid="stBaseButton-primaryFormSubmit"],
.stDownloadButton > button[kind="primary"], .stButton > button[kind="primary"]{
  background:var(--accent) !important;color:#fff !important;border:1px solid var(--accent) !important;}
button[data-testid="stBaseButton-primary"]:hover, button[data-testid="stBaseButton-primaryFormSubmit"]:hover,
.stDownloadButton > button[kind="primary"]:hover{background:var(--accent-d) !important;border-color:var(--accent-d) !important;color:#fff !important;}
button:disabled{opacity:.5;}
[data-baseweb="input"], [data-baseweb="select"] > div, [data-baseweb="textarea"]{border-radius:6px !important;}
[data-testid="stFileUploaderDropzone"]{border:1.5px dashed #B9C3CC;border-radius:8px;background:#FBFCFD;}
[data-testid="stSegmentedControl"] button, [data-testid="stRadio"] [role="radiogroup"][aria-orientation="horizontal"]{gap:6px;}

/* ---------- welcome page ---------- */
.welcome h1{font-size:2rem;font-weight:700;margin:6px 0 4px;letter-spacing:-.025em;}
.welcome .lead{color:var(--mute);font-size:1.02rem;margin-bottom:22px;max-width:640px;}
.cols3{display:grid;grid-template-columns:repeat(3,1fr);gap:14px;margin:8px 0 22px;}
.cols3 > div{background:var(--card);border:1px solid var(--line);border-radius:8px;padding:16px 18px;}
.cols3 .no{font-size:.72rem;font-weight:700;color:var(--accent);letter-spacing:.08em;margin-bottom:4px;}
.cols3 h4{margin:0 0 3px;font-size:.98rem;font-weight:650;}
.cols3 p{margin:0;color:var(--mute);font-size:.86rem;line-height:1.5;}
.feat{width:100%;border-collapse:collapse;background:var(--card);border:1px solid var(--line);border-radius:8px;overflow:hidden;}
.feat td{padding:9px 14px;border-bottom:1px solid #EFF1F3;font-size:.88rem;vertical-align:top;}
.feat tr:last-child td{border-bottom:none;}
.feat td:first-child{width:170px;font-weight:600;color:var(--ink);}
.feat td:last-child{color:var(--mute);}
.note{background:#F1F4F7;border:1px solid var(--line);border-left:3px solid #9AA7B4;border-radius:6px;
  padding:10px 14px;color:#3B4856;font-size:.9rem;margin:6px 0;}
.sectitle{font-size:.72rem;font-weight:700;letter-spacing:.1em;text-transform:uppercase;color:var(--mute);margin:18px 0 8px;}
.badge{display:inline-block;padding:2px 9px;border-radius:4px;font-size:.74rem;font-weight:600;}
.badge.ok{background:var(--accent-bg);color:var(--accent);} .badge.no{background:#FDECEA;color:var(--danger);}
.setup{background:var(--card);border:1px solid var(--line);border-radius:8px;padding:14px 20px;margin-bottom:12px;}
.setup ol{margin:6px 0 0 18px;padding:0;font-size:.9rem;line-height:1.8;}
.fixlist{margin:2px 0 10px;padding-left:20px;font-size:.92rem;line-height:1.7;}
.score{font-size:2.1rem;font-weight:700;line-height:1;}
.score small{font-size:.85rem;color:var(--mute);font-weight:500;margin-left:4px;}
.bar{height:6px;background:#E8ECEF;border-radius:3px;margin-top:10px;overflow:hidden;}
.bar > div{height:100%;border-radius:3px;}
@media (max-width: 900px){.cols3{grid-template-columns:1fr;}}
</style>
"""


def esc(x):
    return html.escape(str(x))


def page_head(title, sub=""):
    return f'<div class="ph"><h2>{esc(title)}</h2><p>{esc(sub)}</p></div>'


def brand():
    return '<div class="brand"><div class="mark"></div><b>Excel Studio</b></div>'


def nav_label(text):
    return f'<div class="nav-label">{esc(text)}</div>'


def context_bar(name, rows, cols, steps):
    parts = [f"<b>{esc(name)}</b>", f"{rows:,} rows", f"{cols} columns", f"{steps} step{'s' if steps != 1 else ''}"]
    return '<div class="ctx">' + "<i></i>".join(f"<span>{p}</span>" for p in parts) + "</div>"


def steps_html(steps):
    if not steps:
        return '<div class="empty-steps">No steps yet.</div>'
    return "".join(f'<div class="step"><div class="n">{i}</div><div>{esc(s)}</div></div>'
                   for i, s in enumerate(steps, 1))


def quality(score, label):
    col = "#1E6B47" if score >= 75 else "#B7791F" if score >= 55 else "#B42318"
    return (f'<div class="score">{score}<small>/ 100 &nbsp;{esc(label)}</small></div>'
            f'<div class="bar"><div style="width:{score}%;background:{col}"></div></div>')


FEATURES = [
    ("Overview", "Data-quality score, column profile and one-click recommended fixes."),
    ("Clean", "Trim spaces, convert numbers and dates stored as text, remove duplicates, merge misspellings."),
    ("Transform", "Filter, replace, sort, calculated columns, date parts, group calculations."),
    ("Lookup", "Exact, fuzzy, range, keyword and SUMIFS-style lookups against a second file."),
    ("Pivot / Charts", "Pivot tables with totals, Excel charts, and quick charts of any column."),
    ("Compare / Validate", "What changed between two versions; rule checks with problem cells highlighted."),
    ("Automation", "Save recipes, run them on many files, watch a folder, or schedule a daily run."),
]


def welcome_head():
    return ('<div class="welcome"><h1>Excel Studio</h1>'
            '<div class="lead">Prepare, reconcile and automate spreadsheet work without formulas or macros.</div></div>')


def welcome_body():
    steps = [("01", "Load", "Drop one or more Excel or CSV files. Several files are merged."),
             ("02", "Work in steps", "Every action is recorded and can be undone. Your original file is never changed."),
             ("03", "Export or automate", "Download a formatted workbook, or save the steps as a recipe that runs by itself.")]
    s = "".join(f'<div><div class="no">{a}</div><h4>{b}</h4><p>{c}</p></div>' for a, b, c in steps)
    f = "".join(f"<tr><td>{a}</td><td>{b}</td></tr>" for a, b in FEATURES)
    return (f'<div class="welcome"><div class="cols3">{s}</div><div class="sectitle">Capabilities</div>'
            f'<table class="feat">{f}</table></div>')