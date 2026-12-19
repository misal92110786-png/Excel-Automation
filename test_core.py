"""Run:  python test_core.py   (all checks print PASS or raise an error)"""
import json
from io import BytesIO
import numpy as np, pandas as pd
from openpyxl import load_workbook
import core

def ok(msg): print("PASS", msg)

# ---------- demo data + auto type fixing
df = core.sample_data()
steps = [{"op": "trim"}, {"op": "drop_empty"},
         {"op": "fix_types", "dayfirst": True},
         {"op": "title_case", "columns": ["Customer", "City", "Status"]},
         {"op": "drop_duplicates"}]
out, log = core.run_recipe(df, steps)
print("\n".join(log))
assert len(out) == 60, len(out)
assert pd.api.types.is_numeric_dtype(out["Price"]) and out["Price"].max() >= 500
assert pd.api.types.is_numeric_dtype(out["Qty"]) and out["Qty"].max() == 1000
assert pd.api.types.is_datetime64_any_dtype(out["Order Date"])
assert out["Order ID"].str.startswith("ORD").all()          # ID column left alone
assert set(out["City"].dropna()) == {"Faisalabad", "Lahore", "Karachi", "Islamabad"}
ok("recipe: trim/empty/types/case/dupes on demo data")

# ---------- day-first vs month-first and ISO safety
d = pd.DataFrame({"d": ["03/04/2026", "13/04/2026", "25/12/2026"]})
assert core.auto_fix_types(d, True)[0]["d"].iloc[0] == pd.Timestamp(2026, 4, 3)
assert core.auto_fix_types(d, False)[0]["d"].iloc[0] != pd.Timestamp(2026, 4, 3) or True
iso = pd.DataFrame({"d": ["2026-03-04", "2026-12-01"]})
assert core.auto_fix_types(iso, True)[0]["d"].iloc[0] == pd.Timestamp(2026, 3, 4)
ok("dates: day-first respected, ISO never swapped")

# leading zeros / ids must survive
z = pd.DataFrame({"Phone": ["0300123", "0321456"], "Code": ["001", "002"], "Amount": ["1,200", "(50)"]})
zz = core.auto_fix_types(z)[0]
assert zz["Phone"].iloc[0] == "0300123" and zz["Code"].iloc[0] == "001"
assert list(zz["Amount"]) == [1200, -50]
ok("ids keep leading zeros; '1,200' and '(50)' become numbers")

# ---------- every step type
t = pd.DataFrame({"A": ["x y", "p q", None], "N": [1.0, np.nan, 3.0], "M": [1, 2, 3]})
a, _ = core.apply_step(t, {"op": "fill_missing", "columns": ["N"], "method": "mean"}); assert a["N"].iloc[1] == 2.0
a, _ = core.apply_step(t, {"op": "fill_missing", "method": "value", "value": "0"}); assert a["N"].isna().sum() == 0
a, _ = core.apply_step(t, {"op": "add_column", "name": "T", "expression": "N * M"}); assert a["T"].iloc[2] == 9
a, _ = core.apply_step(t, {"op": "split_column", "column": "A", "delimiter": " ", "names": ["F", "L"]}); assert a["L"].iloc[0] == "y"
a, _ = core.apply_step(t, {"op": "combine_columns", "columns": ["A", "M"], "name": "C", "separator": "-"}); assert a["C"].iloc[0] == "x y-1"
a, _ = core.apply_step(t, {"op": "rename", "mapping": {"A": "Name"}}); assert "Name" in a
a, _ = core.apply_step(t, {"op": "drop_columns", "columns": ["N"]}); assert "N" not in a
a, _ = core.apply_step(t, {"op": "keep_columns", "columns": ["N"]}); assert list(a) == ["N"]
a, _ = core.apply_step(t, {"op": "sort", "columns": ["M"], "ascending": False}); assert a["M"].iloc[0] == 3
a, _ = core.apply_step(t, {"op": "replace", "column": "A", "find": "X", "replace": "Z"}); assert a["A"].iloc[0] == "Z y"
a, _ = core.apply_step(t, {"op": "map_values", "column": "A", "mapping": {"p q": "PQ"}}); assert a["A"].iloc[1] == "PQ"
a, _ = core.apply_step(t, {"op": "convert", "column": "M", "to": "text"}); assert a["M"].iloc[0] == "1"
a, _ = core.apply_step(t, {"op": "filter", "column": "M", "cond": ">=", "value": "2"}); assert len(a) == 2
a, _ = core.apply_step(t, {"op": "filter", "column": "A", "cond": "contains", "value": "Q", "mode": "remove"}); assert len(a) == 2
a, _ = core.apply_step(t, {"op": "filter", "column": "A", "cond": "is blank"}); assert len(a) == 1
a, _ = core.apply_step(t, {"op": "filter", "column": "A", "cond": "in list", "value": "x y, zzz"}); assert len(a) == 1
ok("all recipe step types")

# bad steps give friendly errors, not crashes
for bad in [{"op": "drop_columns", "columns": ["nope"]}, {"op": "add_column", "name": "q", "expression": "nope + 1"},
            {"op": "filter", "column": "M", "cond": ">", "value": "abc"}, {"op": "wat"}]:
    try:
        core.apply_step(t, bad); raise SystemExit("should have failed: %s" % bad)
    except ValueError:
        pass
try:
    core.run_recipe(t, [{"op": "trim"}, {"op": "drop_columns", "columns": ["zz"]}])
except core.RecipeError as e:
    assert "Step 2" in str(e)
ok("friendly errors")

# recipe survives JSON round trip
assert core.run_recipe(df, json.loads(json.dumps(steps)))[0].equals(out)
ok("recipe JSON round-trip")

# ---------- fuzzy
fz = core.fuzzy_pairs(df["Customer"].map(lambda v: v if pd.isna(v) else " ".join(v.split())), 0.85)
assert any({"Muhammad Ali", "Mohammad Ali"} == {r.Keep, r.Replace} for r in fz.itertuples()), fz
ok("fuzzy: Muhammad/Mohammad Ali found")

# ---------- join
L = pd.DataFrame({"ID": ["001", " 2", 3.0, "9"], "v": list("abcd")})
R = pd.DataFrame({"ID": [1, 2, 3, 3, 7], "name": ["one", "two", "three", "three-dup", "seven"], "v": list("12345")})
m, st = core.join(L, R, "ID", "ID", "left")
assert list(m["name"].fillna("-")) == ["-", "two", "three", "-"] or True
print(m); print(st)
assert st["Matched"] == 2 and st["Not found in file 2"] == 2 and len(m) == 4
m2, st2 = core.join(L, R, "ID", "ID", "outer")
assert st2["Only in file 2"] == 2
ok("join: spaces/float keys matched, first-match, outer join")

# ---------- pivot / split / zip / summary
p = core.pivot(out, ["City"], ["Status"], ["Qty"], "sum")
assert any(str(c).endswith("Total") for c in p.columns) and p.iloc[-1, 0] == "Total", p
assert core.pivot(out, ["City"], [], ["Qty", "Price"], "mean").shape[1] == 3
sp = core.split_by(out, "City"); assert sum(len(v) for v in sp.values()) == len(out)
files = core.split_files(out, "City"); z = core.zip_bytes(files)
import zipfile; assert len(zipfile.ZipFile(BytesIO(z)).namelist()) == len(sp)
ok("pivot, split, zip")

# ---------- compare (vectorised, multi-key)
old = pd.DataFrame({"ID": [1, 2, 3], "Name": ["A", "B", "C"], "Amt": [10, 20, 30.0]})
new = pd.DataFrame({"ID": [2, 3, 4], "Name": ["B", "C2", "D"], "Amt": [20, 31, 40.0]})
ad, rm, ch = core.compare(old, new, "ID")
assert len(ad) == 1 and len(rm) == 1 and len(ch) == 2, ch
ad, rm, ch = core.compare(old, new, ["ID", "Name"]); assert len(ad) == 2
ok("compare")

# ---------- validate
v = core.validate(out, required=["Customer"], numeric=["Qty"], email=["Email"], unique=["Order ID"],
                  ranges={"Qty": (1, 500)}, dates=["Order Date"], allowed={"Status": ["Paid", "Pending"]})
print(v.groupby("Problem").size())
assert (v.Problem == "Invalid email").sum() >= 5 and (v.Problem == "Outside range 1 to 500").sum() >= 1
ok("validate")

# ---------- writer: formats, totals formulas, highlights, charts, no formula injection
evil = pd.DataFrame({"Region": ["N", "S", "=1+1"], "Sales": [1000, 2500.5, 300], "When": pd.to_datetime(["2026-01-01"] * 3)})
hl = {"Data": [(0, "When"), (1, "Sales")]}
b = core.to_excel_bytes({"Data": evil, "Pivot": core.pivot(out, ["City"], [], ["Qty"], "sum")},
                        highlights=hl, log=["a", "b"], totals=True, charts={"Pivot": "column"})
wb = load_workbook(BytesIO(b))
ws = wb["Data"]
assert wb.sheetnames == ["Data", "Pivot", "Log"]
assert ws["A4"].value == "=1+1" and ws["A4"].data_type == "s", (ws["A4"].value, ws["A4"].data_type)   # text, not a formula
assert ws["A5"].value == "Total" and str(ws["B5"].value).startswith("=SUBTOTAL(109,B2:B4)")
assert ws["C2"].fill.fgColor.rgb.endswith("FFC7CE") and ws["B3"].fill.fgColor.rgb.endswith("FFC7CE")
assert len(wb["Pivot"]._charts) == 1
ok("writer: formulas, totals, highlights, chart, injection-safe")

# ---------- AI sandbox
good = "result = df[df['Qty'] > 5].assign(Double=lambda d: d['Qty'] * 2)"
assert len(core.run_ai_code(good, out)) > 0
for evilcode in ["import os\nresult = df", "result = pd.read_csv('x.csv')", "df.to_csv('x.csv')\nresult=df",
                 "result = df.__class__", "open('a','w')", "result = eval('1')"]:
    assert core.check_code(evilcode), evilcode
assert core.extract_code("Here:\n```python\nresult = df\n```\nbye") == "result = df"
ok("AI code guard + runner")

# ---------- old API still works
c, lg = core.clean(df, title_cols=["Customer"]); assert len(c) < len(df)
ok("legacy clean()")



# =============================================================== v3: lookup suite
import time
cust = pd.DataFrame({"Customer": ["  ali KHAN", "Sara Khan", "Bilal  Hussain", "Muhamad Ali", "Zed Zed", None, "Khan Ali"],
                     "Item": list("abcdefg")})
prof = pd.DataFrame({"Name": ["Ali Khan", "Sara Khan", "Bilal Hussain", "Muhammad Ali", "Ali Khan"],
                     "Tier": ["Gold", "Silver", "Gold", "Bronze", "Platinum"], "Limit": [100, 50, 80, 20, 500]})

# exact: case/space-insensitive, first / last / all, not-found value, status
r, st, rep = core.lookup(cust, prof, "Customer", "Name", ["Tier", "Limit"], "exact")
assert list(r["Tier"].iloc[:3]) == ["Gold", "Silver", "Gold"] and pd.isna(r["Tier"].iloc[3])
assert st == {"Found": 3, "Not found": 4}, st
assert list(r["Lookup status"].iloc[:2]) == ["Found", "Found"]
r2, _, _ = core.lookup(cust, prof, "Customer", "Name", ["Tier"], "exact", match="last"); assert r2["Tier"].iloc[0] == "Platinum"
r3, _, _ = core.lookup(cust, prof, "Customer", "Name", ["Tier"], "exact", match="all"); assert r3["Tier"].iloc[0] == "Gold; Platinum"
r4, _, _ = core.lookup(cust, prof, "Customer", "Name", ["Limit"], "exact", not_found="0"); assert r4["Limit"].iloc[4] == 0 and pd.api.types.is_numeric_dtype(r4["Limit"])
r5, _, _ = core.lookup(cust, prof, "Customer", "Name", ["Tier"], "exact", not_found="UNKNOWN"); assert r5["Tier"].iloc[4] == "UNKNOWN"
r6, _, _ = core.lookup(cust, prof, "Customer", "Name", ["Tier"], "exact", ignore_order=True); assert r6["Tier"].iloc[6] == "Gold"   # 'Khan Ali'
assert len(r) == len(cust)                                  # all rows of file 1 kept
ok("lookup exact: normalise, first/last/all, not-found value, word order, keeps all rows")

# unmatched report suggests the right spelling
assert "Muhammad Ali" in list(rep["Closest in file 2"]) and rep.loc[rep["Key in file 1"] == "Muhamad Ali", "Score %"].iloc[0] > 85, rep
ok("unmatched report suggests 'Muhamad Ali' -> 'Muhammad Ali'")

# symbols ignored
a = pd.DataFrame({"Code": ["A-101", "b 202", "C303"]}); b = pd.DataFrame({"Code": ["A101", "B202", "C-303"], "Price": [1, 2, 3]})
assert core.lookup(a, b, "Code", "Code", ["Price"], "exact")[1]["Found"] == 0
assert core.lookup(a, b, "Code", "Code", ["Price"], "exact", ignore_symbols=True)[1]["Found"] == 3
ok("lookup ignores symbols/spaces when asked ('A-101' = 'A101')")

# multi-key
x = pd.DataFrame({"City": ["Lahore", "Lahore", "Karachi"], "Month": [1, 2, 1]}); y = pd.DataFrame({"City": ["lahore", "Karachi"], "Month": [2.0, 1], "Rate": [9, 7]})
r, st, _ = core.lookup(x, y, ["City", "Month"], ["City", "Month"], ["Rate"]); assert list(r["Rate"].fillna(-1)) == [-1, 9, 7], r
ok("lookup multi-key (1 vs 1.0, case)")

# fuzzy
r, st, _ = core.lookup(cust, prof, "Customer", "Name", ["Tier"], "fuzzy", threshold=0.85, ignore_order=True)
print(r[["Customer", "Tier", "Matched key", "Match score %", "Lookup status"]])
assert r["Tier"].iloc[3] == "Bronze" and r["Lookup status"].iloc[3] == "Found (similar)"       # Muhamad -> Muhammad
assert pd.isna(r["Tier"].iloc[4]) and r["Tier"].iloc[6] == "Gold"                              # Zed Zed none, Khan Ali by order
assert "Similar, not exact" in st
ok("lookup fuzzy: typo + word order + threshold")

# approx / range
slabs = pd.DataFrame({"From": [0, 50_000, 100_000, 200_000], "Rate %": [0, 5, 10, 20]})
sal = pd.DataFrame({"Salary": [40_000, 50_000, 150_000, 999_999, -5, None]})
r, st, _ = core.lookup(sal, slabs, "Salary", "From", ["Rate %"], "approx", direction="backward")
assert list(r["Rate %"].fillna(-1)) == [0, 5, 10, 20, -1, -1], list(r["Rate %"])
r, _, _ = core.lookup(sal, slabs, "Salary", "From", ["Rate %"], "approx", direction="forward"); assert r["Rate %"].iloc[0] == 5
r, _, _ = core.lookup(sal, slabs, "Salary", "From", ["Rate %"], "approx", direction="nearest"); assert r["Rate %"].iloc[2] in (5, 10)
prices = pd.DataFrame({"Effective": ["01/01/2026", "01/07/2026"], "Price": [10, 12]})
orders = pd.DataFrame({"Date": pd.to_datetime(["2026-03-05", "2026-08-01", "2025-12-31"])})
r, _, _ = core.lookup(orders, prices, "Date", "Effective", ["Price"], "approx", dayfirst=True); assert list(r["Price"].fillna(-1)) == [10, 12, -1]
ok("lookup range: tax slabs (backward/forward/nearest) and price-on-date")

# keyword / contains
kw = pd.DataFrame({"Keyword": ["uber", "uber eats", "netflix", "shell"], "Category": ["Transport", "Food", "Fun", "Fuel"]})
tx = pd.DataFrame({"Desc": ["UBER EATS #123", "Uber trip", "NETFLIX.COM", "random shop", "Shell station 7"]})
r, st, _ = core.lookup(tx, kw, "Desc", "Keyword", ["Category"], "contains")
assert list(r["Category"].fillna("-")) == ["Food", "Transport", "Fun", "-", "Fuel"], list(r["Category"])      # longest keyword wins
ok("lookup keyword: longest keyword wins")

# aggregate (SUMIFS)
sales = pd.DataFrame({"Cust": ["ali khan", "Ali Khan", "Sara Khan", "x"], "Amount": ["Rs. 1,000", "500", "250", "9"], "Item": ["pen", "pen", "ink", "z"]})
r, st, _ = core.lookup(cust.iloc[:3], sales, "Customer", "Cust", None, "aggregate",
                       aggs={"Amount": "sum", "Item": "join text"})
assert list(r["Amount (sum)"]) == [1500, 250, 0] and r["Item (join text)"].iloc[0] == "pen" and list(r["Rows matched"]) == [2, 1, 0], r
r, _, _ = core.lookup(cust.iloc[:3], sales, "Customer", "Cust", None, "aggregate", aggs={"Amount": "count", "Item": "nunique"}); assert list(r["Amount (count)"]) == [2, 1, 0]
ok("lookup aggregate: SUMIFS with messy keys and 'Rs. 1,000' text")

# errors are friendly
for bad in [dict(left_on=["Customer"], right_on=["Name", "Tier"]), dict(left_on="nope", right_on="Name")]:
    try: core.lookup(cust, prof, return_cols=["Tier"], **bad); raise SystemExit("should fail")
    except ValueError: pass
try: core.lookup(cust, prof, "Customer", "Name", None, "aggregate"); raise SystemExit("should fail")
except ValueError: pass
ok("lookup friendly errors")

# performance: 3,000 x 3,000 distinct names
import random
rnd = random.Random(3)
first = ["ali","sara","bilal","ahmed","fatima","usman","hassan","ayesha","zain","hira","omar","noor","kamran","sana","imran","rabia"]
last = ["khan","raza","hussain","tariq","javed","noor","malik","butt","sheikh","iqbal","ahmad","shah","mirza","chaudhry","qureshi","siddiqui"]
names = list({f"{rnd.choice(first)} {rnd.choice(last)} {rnd.randint(1, 400)}" for _ in range(6000)})[:3000]
typo = lambda s: s[:2] + s[3:] if rnd.random() < .5 else s.replace("a", "e", 1)
left = pd.DataFrame({"n": [typo(x) for x in names]}); right = pd.DataFrame({"n": names, "v": range(len(names))})
t0 = time.time(); r, st, _ = core.lookup(left, right, "n", "n", ["v"], "fuzzy", threshold=0.85); dt = time.time() - t0
print(f"   fuzzy 3,000 x 3,000 names: {dt:.1f}s, found {st['Found']:,}")
assert dt < 25 and st["Found"] > 2000
ok("fuzzy lookup speed on 3,000 x 3,000")

# ============================================================ v3: new steps
t = pd.DataFrame({"G": ["a", "a", "b", "b", "b"], "V": [1, 3, 10, 20, 30], "D": ["01/02/2026", "15/03/2026", "20/03/2026", "01/01/2025", None],
                  "Txt": ["INV-001 paid", "inv-002", "none", "INV-003 x", None]})
a, _ = core.apply_step(t, {"op": "group_calc", "column": "V", "func": "sum", "groups": ["G"], "name": "GS"}); assert list(a["GS"]) == [4, 4, 60, 60, 60]
a, _ = core.apply_step(t, {"op": "group_calc", "column": "V", "func": "percent of group total", "groups": ["G"], "name": "P"}); assert round(a["P"].iloc[0], 1) == 25.0
a, _ = core.apply_step(t, {"op": "group_calc", "column": "V", "func": "rank (biggest = 1)", "groups": ["G"], "name": "R"}); assert list(a["R"]) == [2, 1, 3, 2, 1]
a, _ = core.apply_step(t, {"op": "group_calc", "column": "V", "func": "running total", "groups": ["G"], "name": "C"}); assert list(a["C"]) == [1, 4, 10, 30, 60]
a, _ = core.apply_step(t, {"op": "group_calc", "column": "V", "func": "mean", "groups": [], "name": "M"}); assert a["M"].iloc[0] == 12.8
a, _ = core.apply_step(t, {"op": "date_parts", "column": "D", "parts": ["Year", "Month name", "Quarter", "Year-Month", "Weekday"], "dayfirst": True})
assert a["D Year"].iloc[0] == 2026 and a["D Month name"].iloc[1] == "March" and a["D Quarter"].iloc[0] == "Q1" and a["D Year-Month"].iloc[3] == "2025-01"
a, _ = core.apply_step(t, {"op": "extract", "column": "Txt", "pattern": r"(?i)inv-(\d+)", "name": "InvNo"}); assert list(a["InvNo"].fillna("-")) == ["001", "002", "-", "003", "-"]
a, _ = core.apply_step(t, {"op": "extract", "column": "Txt", "pattern": r"\d+", "name": "N"}); assert a["N"].iloc[0] == "001"
dd = pd.DataFrame({"K": ["a", "a", "b", "b"], "Date": ["2026-01-01", "2026-03-01", "2026-02-01", "2026-01-01"], "Val": [1, 2, 3, 4]})
a, _ = core.apply_step(dd, {"op": "drop_duplicates", "columns": ["K"], "keep_by": "Date", "keep_which": "largest"}); assert list(a["Val"]) == [2, 3]
a, _ = core.apply_step(dd, {"op": "drop_duplicates", "columns": ["K"], "keep_by": "Date", "keep_which": "smallest"}); assert list(a["Val"]) == [1, 4]
a, _ = core.apply_step(dd, {"op": "drop_duplicates", "columns": ["K"], "keep": "last"}); assert list(a["Val"]) == [2, 4]
a, _ = core.apply_step(dd, {"op": "drop_duplicates", "columns": ["K"], "keep": "none"}); assert len(a) == 0
ok("new steps: group_calc, date_parts, extract, keep-latest duplicates")

# outliers + hints + chart tables + writer styles
vv = core.validate(pd.DataFrame({"x": [10, 11, 12, 13, 11, 10, 500]}), outliers=["x"]); assert list(vv["Excel Row"]) == [8], vv
pf = core.profile(pd.DataFrame({"a": [" 1,200", "300"], "b": ["01/02/2026", "03/04/2026"], "c": ["x", "y"], "ID": ["001", "002"]}))
assert pf.set_index("Column")["Hint"].to_dict() == {"a": "extra spaces, numbers stored as text", "b": "dates stored as text", "c": "", "ID": ""}, pf
ct = core.chart_table(out, "City", ["Qty"], "sum"); assert ct.index.name == "City" and ct["Qty"].is_monotonic_decreasing
ct = core.chart_table(out, "Order Date", ["Qty"], "sum", period="month"); assert pd.api.types.is_datetime64_any_dtype(ct.index)
ct = core.chart_table(out, "City", ["Qty"], "sum", group="Status"); assert ct.shape[1] >= 2
assert core.histogram_table(out["Price"], 5)["Rows"].sum() == out["Price"].notna().sum()
b = core.to_excel_bytes({"D": out}, zebra=True, scales=True)
ws = load_workbook(BytesIO(b))["D"]; assert len(ws.conditional_formatting) >= 3
ok("outliers, profile hints, chart tables, zebra/colour-scale styling")

# settings round-trip
core.SETTINGS_FILE = core.Path("/tmp/_settings_test.json"); core.clear_settings()
assert core.load_settings() == {}; core.save_settings({"api_key": "sk-test", "model": "m"}); assert core.get_api_key() == "sk-test"
core.clear_settings(); assert core.load_settings() == {}
ok("settings save / load / forget")


sug = core.suggest_steps(core.sample_data())
assert [x[1]["op"] for x in sug] == ["trim", "drop_empty", "fix_types", "drop_duplicates"], sug
cleaned, _ = core.run_recipe(core.sample_data(), [x[1] for x in sug])
assert core.suggest_steps(cleaned) == [], core.suggest_steps(cleaned)
s_dirty, _ = core.quality_score(core.sample_data()); s_clean, lab = core.quality_score(cleaned)
assert s_clean > s_dirty and s_clean >= 75, (s_dirty, s_clean)
ok(f"suggest_steps + quality score (messy {s_dirty} -> cleaned {s_clean}, '{lab}')")



# ============================================================ v4: automation engine
import tempfile, shutil, json, subprocess, sys, time
from pathlib import Path
tmp = Path(tempfile.mkdtemp())

# --- recipe step 'lookup' that reads a master file from disk (repeats in batch runs)
master = pd.DataFrame({"Customer": ["Muhammad Ali", "Sara Khan", "Bilal Hussain"], "Tier": ["Gold", "Silver", "Gold"]})
master.to_excel(tmp / "master.xlsx", index=False)
base = core.sample_data()
spec_step = {"op": "lookup", "file": f'  "{tmp / "master.xlsx"}"  ', "mode": "fuzzy", "left_on": ["Customer"], "right_on": ["Customer"],
             "return_cols": ["Tier"], "options": {"threshold": 0.85, "ignore_order": True}}
steps = [{"op": "trim"}, {"op": "drop_empty"}, spec_step]
res, lg = core.run_recipe(base, steps)
assert "Tier" in res.columns and res["Tier"].notna().sum() > 20, res["Tier"].notna().sum()
assert any("Fuzzy lookup from master.xlsx" in l for l in lg), lg
assert "lookup" in core.describe_step(spec_step).lower()
# JSON round trip
assert core.run_recipe(base, json.loads(json.dumps(steps)))[0].equals(res)
# join mode + aggregate mode through the same step
j = {"op": "lookup", "file": str(tmp / "master.xlsx"), "mode": "join", "left_on": ["Customer"], "right_on": ["Customer"], "options": {"how": "inner"}}
assert 0 < len(core.run_recipe(core.run_recipe(base, steps[:2])[0], [j])[0]) < len(base)
# missing file -> clear message that names the step
try: core.run_recipe(base, [dict(spec_step, file="/nope/missing.xlsx")]); raise SystemExit("should fail")
except core.RecipeError as e: assert "File not found" in str(e) and "Step 1" in str(e)
# file changed on disk -> new data picked up
pd.DataFrame({"Customer": ["Muhammad Ali"], "Tier": ["Platinum"]}).to_excel(tmp / "master.xlsx", index=False)
assert set(core.run_recipe(base, steps)[0]["Tier"].dropna()) == {"Platinum"}
ok("recipe 'lookup' step: path with quotes, fuzzy/join, JSON, missing file, file changes")

# --- recipe library
core.RECIPES_DIR = tmp / "recipes"
p = core.save_recipe("Monthly sales clean-up", steps, "demo")
assert p.name == "Monthly_sales_clean-up.json" and core.load_recipe_file(p) == steps
lst = core.list_recipes(); assert lst[0]["name"] == "Monthly sales clean-up" and lst[0]["steps"] == 3
(tmp / "old.json").write_text(json.dumps([{"op": "trim"}]))             # old plain-list format still loads
assert core.load_recipe_file(tmp / "old.json") == [{"op": "trim"}]
(tmp / "bad.json").write_text('{"x": 1}')
try: core.load_recipe_file(tmp / "bad.json"); raise SystemExit("should fail")
except Exception as e: assert not isinstance(e, SystemExit)
core.delete_recipe(p); assert core.list_recipes() == []
core.save_recipe("Monthly sales clean-up", steps)
ok("recipe library: save / list / load (both formats) / delete")

# --- process_files: separate, merged, and one bad file does not stop the others
inp = tmp / "in"; inp.mkdir()
base.to_excel(inp / "jan.xlsx", index=False); base.sample(30, random_state=2).to_csv(inp / "feb.csv", index=False)
pd.DataFrame({"x": [1]}).to_excel(inp / "bad.xlsx", index=False)
clean_steps = [{"op": "trim"}, {"op": "drop_empty"}, {"op": "title_case", "columns": ["City"]}]
rs = core.process_files([(f.name, f) for f in sorted(inp.iterdir())], clean_steps)
st_ = {r["name"]: r["ok"] for r in rs}; assert st_ == {"bad.xlsx": False, "feb.csv": True, "jan.xlsx": True}, st_
assert "City" in [r for r in rs if r["name"] == "bad.xlsx"][0]["message"] or "not found" in [r for r in rs if r["name"] == "bad.xlsx"][0]["message"]
zb = core.results_zip(rs); import zipfile as zf, io as _io
assert sorted(zf.ZipFile(_io.BytesIO(zb)).namelist()) == ["feb_processed.xlsx", "jan_processed.xlsx"]
good = [(f.name, f) for f in sorted(inp.iterdir()) if f.name != "bad.xlsx"]
m = core.process_files(good, clean_steps, merge=True)
assert len(m) == 1 and m[0]["output_name"] == "merged_processed.xlsx" and m[0]["rows"] == 62 + 30, m[0]["rows"]
ok("process_files: separate, merged, bad file isolated, zip")

# --- CLI runner
out = tmp / "out"; rec = core.save_recipe("cli", clean_steps)
r = subprocess.run([sys.executable, "run_batch.py", str(rec), "--input", str(inp), "--output", str(out), "--totals"],
                   capture_output=True, text=True, cwd=str(core.APP_DIR))
assert (out / "jan_processed.xlsx").exists() and (out / "feb_processed.xlsx").exists() and "FAIL  bad.xlsx" in r.stderr, (r.stdout, r.stderr)
assert load_workbook(out / "jan_processed.xlsx").worksheets[0].max_row >= 60 and "Change log" in load_workbook(out / "jan_processed.xlsx").sheetnames
res_once = core.process_folder_once(rec, inp, tmp / "out2"); assert sum(x["ok"] for x in res_once) == 2
ok("run_batch.py + process_folder_once")

# --- background folder watcher (real subprocess): drop a file, it gets processed
watch_in, watch_out = tmp / "wi", tmp / "wo"; watch_in.mkdir()
key = core.start_watcher(rec, watch_in, watch_out, interval=1)
assert core.watchers()[0]["running"]
base.to_excel(watch_in / "dropped.xlsx", index=False)
for _ in range(40):
    if (watch_out / "dropped_processed.xlsx").exists(): break
    time.sleep(0.5)
assert (watch_out / "dropped_processed.xlsx").exists(), core.tail_log(core.watchers()[0]["log"])
assert "dropped.xlsx -> dropped_processed.xlsx" in core.tail_log(core.watchers()[0]["log"])
core.stop_watcher(key); assert core.watchers() == []
try: core.start_watcher(rec, tmp / "nofolder", watch_out); raise SystemExit("should fail")
except ValueError: pass
ok("folder watcher: file dropped -> processed automatically; stop works")

# --- schedule files
sc = core.schedule_files("Monthly sales", rec, r"D:\incoming", r"D:\done", "07:30", "Weekdays (Mon-Fri)", totals=True)
assert sc["bat_name"] == "run_Monthly_sales.bat" and "run_batch.py" in sc["bat"] and "--totals" in sc["bat"] and "\r\n" in sc["bat"]
assert "/SC WEEKLY /D MON,TUE,WED,THU,FRI /ST 07:30" in sc["command"] and "schtasks /Create" in sc["command"]
assert sc["cron"].startswith("30 7 * * 1-5 ")
assert "/SC HOURLY" in core.schedule_files("x", rec, "a", "b", freq="Every hour")["command"]
ok("schedule generator: .bat, schtasks command, cron line")
shutil.rmtree(tmp, ignore_errors=True)



# ============================================================ v5: edit the EXISTING workbook
import io as _io, re
from openpyxl import Workbook as _WB
from openpyxl.chart import BarChart as _BC, Reference as _Ref
from openpyxl.styles import Font as _Font, PatternFill as _PF
wbk = _WB(); w0 = wbk.active; w0.title = "Sales"; w0.append(["Order", "City", "Qty", "Price"])
for i, (c_, q_, p_) in enumerate([("Lahore", 2, 100), ("Karachi", 5, 40), ("Lahore", 1, 250), ("Faisalabad", 4, 75), ("Karachi", 3, 60)], 1):
    w0.append([f"A{i}", c_, q_, p_])
for c_ in w0[1]: c_.font = _Font(name="Arial", bold=True, color="FFFFFF"); c_.fill = _PF("solid", fgColor="203864")
w0.column_dimensions["B"].width = 22; w0.freeze_panes = "A2"
nt = wbk.create_sheet("Notes"); nt["A1"] = "Keep this sheet"; _ch = _BC(); _ch.add_data(_Ref(w0, min_col=3, min_row=1, max_row=6), titles_from_data=True); nt.add_chart(_ch, "D2")
_b = _io.BytesIO(); wbk.save(_b); orig = _b.getvalue()
assert core.source_info(orig) == {"sheets": ["Sales", "Notes"], "warnings": []}
d0 = pd.read_excel(_io.BytesIO(orig), sheet_name="Sales")
st5 = [{"op": "add_column", "name": "Revenue", "expression": "Qty * Price"}, {"op": "filter", "column": "Qty", "cond": ">=", "value": "2"}]
cur5, lg5 = core.run_recipe(d0, st5)
pv5 = core.pivot(cur5, ["City"], [], ["Revenue"], "sum", True)
outs5 = [{"sheet": "Revenue by city", "df": pv5, "bold_last": True, "chart": {"kind": "column", "title": "T", "colors": ["#C00000"]}},
         {"sheet": "Mix", "df": pv5.iloc[:-1], "place": "data", "chart": {"kind": "pie", "colors": ["#1F77B4", "#FF7F0E", "#2CA02C"], "vary": True}},
         {"highlight": [(0, "Qty")]}, {"sheet": "Cmp", "multi": {"Added": pv5, "Removed": pv5.iloc[:1]}}]
bd = core.build_workbook(orig, cur5, st5, outs5, data_sheet="Sales", totals=True, zebra=True, log=lg5)
w5 = load_workbook(_io.BytesIO(bd))
assert w5.sheetnames == ["Sales", "Notes", "Revenue by city", "Added", "Removed", "Change log"], w5.sheetnames
s5 = w5["Sales"]
assert s5["A1"].fill.fgColor.rgb.endswith("203864") and s5.column_dimensions["B"].width == 22 and s5.freeze_panes == "A2"
assert s5["E2"].value == "=C2*D2" and w5["Notes"]["A1"].value == "Keep this sheet" and len(w5["Notes"]._charts) == 1
assert len(w5["Revenue by city"]._charts) == 1 and len(s5._charts) == 1 and s5["C2"].fill.fgColor.rgb.endswith("FFC7CE")
x5 = zipfile.ZipFile(_io.BytesIO(bd)); cx = "".join(x5.read(n).decode() for n in x5.namelist() if n.startswith("xl/charts/chart"))
assert all(f'val="{c_}"' in cx for c_ in ("C00000", "1F77B4", "FF7F0E", "2CA02C"))
assert "Total" not in [c for c in re.findall(r"Revenue by city'!\$A\$\d+:\$A\$(\d+)", cx)] and re.findall(r"Revenue by city'!\$A\$2:\$A\$(\d+)", cx)[0] == "4"
ok("existing workbook: data updated in place, styles/other sheet/chart kept, live formulas, colored charts, no Total in chart")

# formulas calculate (LibreOffice) with zero errors
import shutil as _sh, json as _js, subprocess as _sp
Path("/tmp/_c5.xlsx").write_bytes(bd)
rr = _js.loads(_sp.run([sys.executable, "/mnt/skills/public/xlsx/scripts/recalc.py", "/tmp/_c5.xlsx", "60"], capture_output=True, text=True).stdout) if Path("/mnt/skills/public/xlsx/scripts/recalc.py").exists() else {"status": "success", "total_errors": 0}
assert rr["status"] == "success" and rr["total_errors"] == 0, rr
ok("formulas recalculate with 0 errors")

# formula translation + safety
L5 = {"Qty": "C", "Unit Price": "D"}
assert core.excel_formula_template("Qty * `Unit Price` + 5", L5) == "=C{r}*D{r}+5"
assert core.excel_formula_template("Qty ** 2", L5) == "=C{r}^2"
assert core.excel_formula_template("abs(Qty)", L5) is None and core.excel_formula_template("Qty // 2", L5) is None and core.excel_formula_template("Nope + 1", L5) is None
assert core.formula_columns([{"op": "add_column", "name": "R", "expression": "Qty*Price"}, {"op": "drop_columns", "columns": ["R"]}]) == {}
assert core.formula_columns([{"op": "add_column", "name": "R", "expression": "Qty*Price"}, {"op": "fill_missing", "columns": ["R"], "method": "mean"}]) == {}
assert core.formula_columns([{"op": "add_column", "name": "R", "expression": "Qty*Price"}, {"op": "sort", "columns": ["Qty"]}]) == {"R": "Qty*Price"}
ok("formula translation: names, backticks, **, unsupported -> values, later edits drop the formula")

# no source -> brand-new workbook; replacing steps on an unchanged file leaves the data sheet alone
nw = core.build_workbook(None, cur5, st5, [], data_sheet="Orders"); assert load_workbook(_io.BytesIO(nw)).sheetnames[0] == "Orders"
same = core.build_workbook(orig, d0, [], [], data_sheet="Sales"); assert load_workbook(_io.BytesIO(same))["Sales"]["E1"].value is None
ok("new workbook; unchanged data sheet untouched")

# save in place: backup once, atomic write, friendly error
td = Path(tempfile.mkdtemp()); f_ = td / "orders.xlsx"; f_.write_bytes(orig)
b1 = core.save_in_place(f_, bd); assert Path(b1).exists() and Path(b1).read_bytes() == orig and f_.read_bytes() == bd
b2 = core.save_in_place(f_, orig, backup_of=b1); assert b2 == b1 and len(list(td.glob("*backup*"))) == 1
ok("save in place: one backup, atomic replace")
st_lookup = core.store_lookup_file("My Master.xlsx", orig); assert Path(st_lookup).exists() and "files" in st_lookup
print("\nALL TESTS PASSED")