"""Excel Automation Tool v2 - core engine (no web code in here).

Used by app.py (web app) and run_batch.py (command line / folder watcher).
"""
from __future__ import annotations

import builtins
import collections
import difflib
import json
import re
import os
import smtplib
import subprocess
import sys
import time
import warnings
import zipfile
from copy import copy
from datetime import datetime
from email.message import EmailMessage
from io import BytesIO
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter

ALL_SHEETS = "(all sheets)"


# =============================================================== helpers
def text_cols(df):
    """Columns that hold text (works for pandas 2 'object' and pandas 3 'str')."""
    return [c for c in df.columns
            if pd.api.types.is_object_dtype(df[c]) or pd.api.types.is_string_dtype(df[c])]


def num_cols(df):
    return [c for c in df.columns
            if pd.api.types.is_numeric_dtype(df[c]) and not pd.api.types.is_bool_dtype(df[c])]


def kind_of(s):
    if pd.api.types.is_bool_dtype(s):
        return "yes/no"
    if pd.api.types.is_numeric_dtype(s):
        return "number"
    if pd.api.types.is_datetime64_any_dtype(s):
        return "date"
    return "text"


def _need(df, cols):
    missing = [c for c in cols if c not in df.columns]
    if missing:
        raise ValueError("Column(s) not found: " + ", ".join(map(str, missing)))


def _as_list(x):
    if x is None:
        return []
    return [x] if isinstance(x, str) else list(x)


# ================================================================ reading
def _rewind(f):
    if hasattr(f, "seek"):
        try:
            f.seek(0)
        except Exception:
            pass


def _is_csv(file):
    return str(getattr(file, "name", file)).lower().endswith((".csv", ".txt"))


def sheet_names(file):
    if _is_csv(file):
        return ["CSV"]
    _rewind(file)
    names = pd.ExcelFile(file).sheet_names
    _rewind(file)
    return names


def read_file(file, sheet_name=0, header_row=0):
    """Read .xlsx/.xls/.csv. header_row is 0-based (0 = first row).
    sheet_name == ALL_SHEETS stacks every sheet and adds a 'Source Sheet' column."""
    _rewind(file)
    if _is_csv(file):
        try:
            df = pd.read_csv(file, header=header_row)
        except UnicodeDecodeError:
            _rewind(file)
            df = pd.read_csv(file, header=header_row, encoding="latin-1")
    elif sheet_name == ALL_SHEETS:
        sheets = pd.read_excel(file, sheet_name=None, header=header_row)
        parts = []
        for name, d in sheets.items():
            d = d.copy()
            d["Source Sheet"] = name
            parts.append(d)
        df = pd.concat(parts, ignore_index=True)
    else:
        df = pd.read_excel(file, sheet_name=sheet_name, header=header_row)
    df.columns = [str(c) for c in df.columns]
    return df.reset_index(drop=True)


def merge_frames(frames, source_names):
    """Stack many DataFrames and remember which file each row came from."""
    out = []
    for df, src in zip(frames, source_names):
        df = df.copy()
        df["Source File"] = src
        out.append(df)
    return pd.concat(out, ignore_index=True)


# ======================================================= type detection
_ID_WORDS = {"id", "phone", "mobile", "cell", "zip", "postal", "cnic", "code", "sku",
             "iban", "account", "ref", "no", "number", "pin", "barcode", "tel"}
_NUM_OK = re.compile(r"[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?")
_CUR = re.compile(r"(?i)\b(rs|pkr|usd|eur|gbp)\b\.?|[$£€₨,\s]")
_DATE_RE = re.compile(
    r"^(\d{1,4}[-/.]\d{1,2}[-/.]\d{1,4}|\d{1,2}[ -][A-Za-z]{3,9}[ -,]+\d{2,4})"
    r"([ T]\d{1,2}:\d{2}(:\d{2})?)?$")
_ISO_RE = re.compile(r"^\d{4}-\d{2}-\d{2}")


def _looks_like_id(name):
    name = re.sub(r"([a-z])([A-Z])", r"\1 \2", str(name))
    return bool(set(re.split(r"[^a-z0-9]+", name.lower())) & _ID_WORDS)


def _to_number(v):
    """'1,200' / 'Rs. 500' / '(100)' -> float.  Anything else -> NaN."""
    if isinstance(v, (bool, np.bool_)):
        return np.nan
    if isinstance(v, (int, float, np.integer, np.floating)):
        return float(v)
    if not isinstance(v, str):
        return np.nan
    t = _CUR.sub("", v)
    if re.fullmatch(r"\(.*\)", t):
        t = "-" + t[1:-1]
    return float(t) if _NUM_OK.fullmatch(t) else np.nan


def _parse_dates(s, dayfirst=False):
    """Parse a text column to dates. ISO dates (2026-03-04) are never swapped."""
    idx = s.index
    s = s.reset_index(drop=True)
    s = s.map(lambda v: v.strip() if isinstance(v, str) else v)
    iso = s.map(lambda v: isinstance(v, str) and bool(_ISO_RE.match(v))).astype(bool)
    rest = (~iso) & s.notna()
    parts = []
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        if iso.any():
            parts.append(pd.to_datetime(s[iso], errors="coerce", format="ISO8601"))
        if rest.any():
            parts.append(pd.to_datetime(s[rest], errors="coerce", format="mixed",
                                        dayfirst=dayfirst))
        out = pd.concat(parts).reindex(s.index) if parts else pd.to_datetime(s, errors="coerce")
    out.index = idx
    return out


def auto_fix_types(df, dayfirst=False):
    """Turn numbers/dates stored as text into real numbers/dates. Returns (df, notes)."""
    df = df.copy()
    notes = []
    for c in text_cols(df):
        if _looks_like_id(c):
            continue
        s = df[c]
        sv = s.dropna().astype(str).str.strip()
        sv = sv[sv != ""]
        if sv.empty:
            continue
        # --- numbers
        if not sv.str.match(r"^0\d").any():
            num = sv.map(_to_number)
            if num.notna().mean() >= 0.95:
                vals = s.map(_to_number)
                lost = int(s.notna().sum() - vals.notna().sum())
                if vals.notna().all() and (vals % 1 == 0).all():
                    vals = vals.astype("int64")
                df[c] = vals
                notes.append(f"'{c}' converted to numbers" +
                             (f" ({lost} unreadable value(s) left blank)" if lost else ""))
                continue
        # --- dates
        if sv.str.match(_DATE_RE).mean() >= 0.95:
            parsed = _parse_dates(s, dayfirst)
            if parsed.notna().sum() >= 0.95 * len(sv):
                df[c] = parsed
                notes.append(f"'{c}' converted to dates")
    return df, notes


# =============================================================== filters
FILTER_OPS = ["equals", "not equals", "contains", "does not contain", "starts with",
              "ends with", ">", "<", ">=", "<=", "is blank", "is not blank", "in list"]


def _text_of(s):
    return s.map(lambda v: "" if pd.isna(v) else str(v).strip().lower())


def filter_mask(s, op, value=""):
    """Boolean Series: which rows match 'column <op> value'."""
    value = "" if value is None else str(value)
    if op in ("is blank", "is not blank"):
        blank = s.isna() | s.map(lambda v: isinstance(v, str) and v.strip() == "").astype(bool)
        return blank if op == "is blank" else ~blank
    if op in (">", "<", ">=", "<="):
        if pd.api.types.is_datetime64_any_dtype(s):
            v, x = pd.to_datetime(value), s
        else:
            v = float(value.replace(",", ""))
            x = s if num_cols(s.to_frame()) else s.map(_to_number)
        return {">": x > v, "<": x < v, ">=": x >= v, "<=": x <= v}[op].astype(bool)
    if op in ("equals", "not equals"):
        if pd.api.types.is_datetime64_any_dtype(s):
            try:
                m = s == pd.to_datetime(value)
            except Exception:
                m = pd.Series(False, index=s.index)
        elif pd.api.types.is_numeric_dtype(s) and _NUM_OK.fullmatch(value.replace(",", "").strip() or "x"):
            m = s == float(value.replace(",", ""))
        else:
            m = _text_of(s) == value.strip().lower()
        m = m.astype(bool)
        return m if op == "equals" else ~m
    t, v = _text_of(s), value.strip().lower()
    if op == "contains":
        return t.str.contains(v, regex=False).astype(bool)
    if op == "does not contain":
        return ~t.str.contains(v, regex=False).astype(bool)
    if op == "starts with":
        return t.str.startswith(v).astype(bool)
    if op == "ends with":
        return t.str.endswith(v).astype(bool)
    if op == "in list":
        return t.isin({x.strip().lower() for x in value.split(",")}).astype(bool)
    raise ValueError(f"Unknown condition: {op}")


# ================================================================ recipe
class RecipeError(ValueError):
    pass


def _trim(v):
    if isinstance(v, str):
        v = re.sub(r"\s+", " ", v).strip()
        return v if v != "" else np.nan
    return v


def apply_step(df, step):
    """Apply ONE recipe step (a dict). Returns (new_df, message)."""
    df = df.copy()
    op = step.get("op")
    if op == "trim":
        for c in text_cols(df):
            df[c] = df[c].map(_trim)
        return df, "Trimmed extra spaces; empty text became blank"

    if op == "drop_empty":
        cols = _as_list(step.get("columns"))
        n = len(df)
        if cols:
            _need(df, cols)
            df = df.dropna(subset=cols)
            msg = f"Removed {n - len(df):,} row(s) blank in {', '.join(cols)}"
        else:
            nc = df.shape[1]
            df = df.dropna(how="all").dropna(axis=1, how="all")
            msg = f"Removed {n - len(df):,} empty row(s) and {nc - df.shape[1]} empty column(s)"
        return df.reset_index(drop=True), msg

    if op == "drop_duplicates":
        cols = _as_list(step.get("columns"))
        _need(df, cols)
        n = len(df)
        by, keep = step.get("keep_by"), step.get("keep", "first")
        if by:      # keep the row with the largest / smallest value of `by` (e.g. latest date)
            _need(df, [by])
            largest = step.get("keep_which", "largest") == "largest"
            df = (df.sort_values(by, ascending=largest, kind="stable", na_position="first")
                    .drop_duplicates(subset=cols or None, keep="last").sort_index())
        else:
            df = df.drop_duplicates(subset=cols or None, keep={"first": "first", "last": "last",
                                                               "none": False}[keep])
        df = df.reset_index(drop=True)
        return df, f"Removed {n - len(df):,} duplicate row(s)"

    if op in ("title_case", "upper", "lower"):
        cols = _as_list(step.get("columns"))
        _need(df, cols)
        fn = {"title_case": str.title, "upper": str.upper, "lower": str.lower}[op]
        for c in cols:
            df[c] = df[c].map(lambda v: fn(v) if isinstance(v, str) else v)
        label = {"title_case": "Title Case", "upper": "UPPER CASE", "lower": "lower case"}[op]
        return df, f"{label} applied to {', '.join(map(str, cols))}"

    if op == "fix_types":
        df, notes = auto_fix_types(df, bool(step.get("dayfirst", False)))
        return df, "; ".join(notes) if notes else "No text columns needed type fixing"

    if op == "convert":
        c, to = step["column"], step["to"]
        _need(df, [c])
        before = int(df[c].notna().sum())
        if to == "number":
            df[c] = df[c].map(_to_number)
        elif to == "date":
            df[c] = _parse_dates(df[c], bool(step.get("dayfirst", False)))
        elif to == "text":
            df[c] = df[c].map(lambda v: np.nan if pd.isna(v) else
                              (str(int(v)) if isinstance(v, float) and v.is_integer() else str(v)))
        else:
            raise ValueError(f"Unknown type: {to}")
        lost = before - int(df[c].notna().sum())
        return df, f"'{c}' converted to {to}" + (f" ({lost} value(s) could not be read and were left blank)" if lost else "")

    if op == "fill_missing":
        cols = _as_list(step.get("columns")) or list(df.columns)
        _need(df, cols)
        method, value = step.get("method", "value"), step.get("value", "")
        filled = 0
        for c in cols:
            s, n0 = df[c], int(df[c].isna().sum())
            if n0 == 0:
                continue
            if method == "value":
                if pd.api.types.is_numeric_dtype(s):
                    try:
                        s = s.fillna(float(str(value).replace(",", "")))
                    except ValueError:
                        continue
                elif pd.api.types.is_datetime64_any_dtype(s):
                    try:
                        s = s.fillna(pd.to_datetime(value))
                    except Exception:
                        continue
                else:
                    s = s.fillna(str(value))
            elif method in ("mean", "median"):
                if not pd.api.types.is_numeric_dtype(s):
                    continue
                s = s.fillna(s.mean() if method == "mean" else s.median())
            elif method == "most common":
                m = s.mode(dropna=True)
                if m.empty:
                    continue
                s = s.fillna(m.iloc[0])
            elif method == "previous value":
                s = s.ffill()
            elif method == "next value":
                s = s.bfill()
            else:
                raise ValueError(f"Unknown fill method: {method}")
            filled += n0 - int(s.isna().sum())
            df[c] = s
        return df, f"Filled {filled:,} blank cell(s) using '{method}'"

    if op == "rename":
        mapping = step["mapping"]
        _need(df, list(mapping))
        return df.rename(columns=mapping), f"Renamed {len(mapping)} column(s)"

    if op == "drop_columns":
        cols = _as_list(step.get("columns"))
        _need(df, cols)
        return df.drop(columns=cols), f"Dropped column(s): {', '.join(map(str, cols))}"

    if op == "keep_columns":
        cols = _as_list(step.get("columns"))
        _need(df, cols)
        return df[cols], f"Kept {len(cols)} column(s)"

    if op == "filter":
        c = step["column"]
        _need(df, [c])
        mask = filter_mask(df[c], step["cond"], step.get("value", ""))
        keep = mask if step.get("mode", "keep") == "keep" else ~mask
        n = len(df)
        df = df[keep].reset_index(drop=True)
        return df, f"Filter on '{c}': {n - len(df):,} row(s) removed, {len(df):,} left"

    if op == "replace":
        c, find, repl = step["column"], str(step["find"]), str(step.get("replace", ""))
        if find == "":
            raise ValueError("'Find' cannot be empty")
        cols = text_cols(df) if c == "(all text columns)" else [c]
        _need(df, cols)
        regex, case = bool(step.get("regex", False)), bool(step.get("case", False))
        count = 0
        for col in cols:
            s = df[col]
            if pd.api.types.is_numeric_dtype(s) and not pd.api.types.is_bool_dtype(s):
                try:
                    hit = s == float(find)
                    count += int(hit.sum())
                    df[col] = s.mask(hit, float(repl))
                except ValueError:
                    pass
                continue
            if pd.api.types.is_datetime64_any_dtype(s):
                continue
            new = s.map(lambda v: re.sub(find if regex else re.escape(find), repl, v,
                                         flags=0 if case else re.IGNORECASE)
                        if isinstance(v, str) else v)
            count += int((new.fillna("") != s.fillna("")).sum())
            df[col] = new
        return df, f"Replaced text in {count:,} cell(s)"

    if op == "map_values":
        c, mapping = step["column"], step["mapping"]
        _need(df, [c])
        n = int(df[c].isin(list(mapping)).sum())
        df[c] = df[c].map(lambda v: mapping.get(v, v))
        return df, f"Standardized {n:,} value(s) in '{c}'"

    if op == "sort":
        cols = _as_list(step.get("columns"))
        _need(df, cols)
        df = df.sort_values(cols, ascending=bool(step.get("ascending", True)),
                            kind="stable", na_position="last").reset_index(drop=True)
        return df, f"Sorted by {', '.join(map(str, cols))}"

    if op == "add_column":
        name, expr = str(step["name"]).strip(), str(step["expression"]).strip()
        if not name or not expr:
            raise ValueError("Give the new column a name and an expression")
        try:
            df[name] = df.eval(expr)
        except Exception as e:
            raise ValueError(f"Could not calculate '{expr}': {e}. "
                             "Tip: put column names that contain spaces in `backticks`.")
        return df, f"Added calculated column '{name}' = {expr}"

    if op == "split_column":
        c, delim, names = step["column"], step["delimiter"], _as_list(step["names"])
        _need(df, [c])
        if delim == "" or not names:
            raise ValueError("Give a delimiter and at least one new column name")
        txt = df[c].map(lambda v: "" if pd.isna(v) else str(v))
        parts = txt.str.split(delim, n=len(names) - 1, expand=True).reindex(columns=range(len(names)))
        for i, nm in enumerate(names):
            df[nm] = parts[i].map(_trim)
        if not step.get("keep_original", True):
            df = df.drop(columns=[c])
        return df, f"Split '{c}' into {', '.join(names)}"

    if op == "combine_columns":
        cols, name, sep = _as_list(step["columns"]), str(step["name"]).strip(), step.get("separator", " ")
        _need(df, cols)
        if not name:
            raise ValueError("Give the new column a name")
        if df.empty:
            df[name] = pd.Series(dtype="object")
        else:
            df[name] = df[cols].apply(
                lambda r: sep.join(str(x).strip() for x in r
                                   if pd.notna(x) and str(x).strip() != "") or np.nan, axis=1)
        return df, f"Combined {', '.join(map(str, cols))} into '{name}'"

    if op == "date_parts":
        c, parts = step["column"], _as_list(step.get("parts"))
        _need(df, [c])
        s_ = df[c] if pd.api.types.is_datetime64_any_dtype(df[c]) else _parse_dates(df[c], bool(step.get("dayfirst", False)))
        if s_.notna().sum() == 0:
            raise ValueError(f"'{c}' does not contain readable dates")
        makers = {
            "Year": lambda: s_.dt.year, "Month": lambda: s_.dt.month, "Day": lambda: s_.dt.day,
            "Month name": lambda: s_.dt.month_name(), "Weekday": lambda: s_.dt.day_name(),
            "Quarter": lambda: s_.dt.quarter.map(lambda q: f"Q{int(q)}" if pd.notna(q) else np.nan),
            "Week": lambda: s_.dt.isocalendar().week.astype("float"),
            "Year-Month": lambda: s_.dt.strftime("%Y-%m"),
        }
        for p in parts:
            if p not in makers:
                raise ValueError(f"Unknown date part: {p}")
            df[f"{c} {p}"] = makers[p]()
        return df, f"Added {', '.join(parts)} from '{c}'"

    if op == "extract":
        c, pat, name = step["column"], step["pattern"], str(step["name"]).strip()
        _need(df, [c])
        if not name or not pat:
            raise ValueError("Give a pattern and a new column name")
        try:
            rx = re.compile(pat)
        except re.error as e:
            raise ValueError(f"Invalid pattern: {e}")
        if rx.groups == 0:
            rx = re.compile(f"({pat})")
        txt = df[c].map(lambda v: np.nan if pd.isna(v) else str(v))
        got = txt.str.extract(rx, expand=True).iloc[:, 0]
        df[name] = got
        return df, f"Extracted '{name}' from '{c}' ({int(got.notna().sum()):,} found)"

    if op == "group_calc":
        v, func, name = step["column"], step["func"], str(step["name"]).strip()
        groups = _as_list(step.get("groups"))
        _need(df, [v] + groups)
        if not name:
            raise ValueError("Give the new column a name")
        val = df[v] if func in ("count", "nunique") else df[v].map(_to_number)
        gb = (lambda x: x.groupby([df[g] for g in groups], dropna=False)) if groups else None
        if func in ("sum", "mean", "median", "min", "max", "count", "nunique"):
            df[name] = gb(val).transform(func) if gb else getattr(val, func)()
        elif func == "rank (biggest = 1)":
            df[name] = (gb(val).rank(method="min", ascending=False) if gb
                        else val.rank(method="min", ascending=False))
        elif func == "percent of group total":
            tot = gb(val).transform("sum") if gb else val.sum()
            df[name] = val / tot * 100
        elif func == "running total":
            df[name] = gb(val).cumsum() if gb else val.cumsum()
        else:
            raise ValueError(f"Unknown calculation: {func}")
        return df, f"Added '{name}' = {func} of '{v}'" + (f" per {', '.join(map(str, groups))}" if groups else "")

    if op == "lookup":
        right = read_cached(step["file"], step.get("sheet"), int(step.get("header_row", 0)))
        spec = {k_: step[k_] for k_ in ("mode", "left_on", "right_on", "return_cols", "options") if k_ in step}
        res, stats, _ = run_lookup_spec(df, right, spec)
        label = {"join": "join"}.get(spec.get("mode", "exact"), spec.get("mode", "exact") + " lookup")
        return res, (f"{label.capitalize()} from {Path(str(step['file'])).name}: "
                     + ", ".join(f"{a} {b:,}" for a, b in stats.items()))

    raise ValueError(f"Unknown step type: {op}")


def run_recipe(df, steps):
    """Apply a list of steps in order. Returns (df, log). Raises RecipeError."""
    log = [f"Rows read: {len(df):,}"]
    for i, st_ in enumerate(steps, 1):
        try:
            df, msg = apply_step(df, st_)
        except Exception as e:
            raise RecipeError(f"Step {i} ({describe_step(st_)}): {e}") from e
        log.append(f"Step {i}: {msg}")
    log.append(f"Final rows: {len(df):,}")
    return df, log


def describe_step(s):
    op = s.get("op", "?")
    cols = lambda k="columns": ", ".join(map(str, _as_list(s.get(k)))) or "all"
    return {
        "trim": "Trim spaces",
        "drop_empty": f"Remove empty rows ({cols()})" if s.get("columns") else "Remove empty rows/columns",
        "drop_duplicates": ("Remove duplicates" + (f" ({cols()})" if s.get("columns") else "")
                            + (f", keep {s.get('keep_which', 'largest')} {s['keep_by']}" if s.get("keep_by")
                               else (f", keep {s['keep']}" if s.get("keep", "first") != "first" else ""))),
        "title_case": f"Title Case: {cols()}", "upper": f"UPPER CASE: {cols()}",
        "lower": f"lower case: {cols()}",
        "fix_types": "Auto-fix numbers & dates" + (" (day-first)" if s.get("dayfirst") else ""),
        "convert": f"Convert '{s.get('column')}' to {s.get('to')}",
        "fill_missing": f"Fill blanks ({s.get('method', 'value')}) in {cols()}",
        "rename": f"Rename {len(s.get('mapping', {}))} column(s)",
        "drop_columns": f"Drop columns: {cols()}", "keep_columns": f"Keep columns: {cols()}",
        "filter": f"{'Keep' if s.get('mode', 'keep') == 'keep' else 'Remove'} rows where "
                  f"{s.get('column')} {s.get('cond')} {s.get('value', '')}".strip(),
        "replace": f"Replace '{s.get('find')}' with '{s.get('replace', '')}' in {s.get('column')}",
        "map_values": f"Standardize {len(s.get('mapping', {}))} value(s) in {s.get('column')}",
        "sort": f"Sort by {cols()}",
        "add_column": f"New column {s.get('name')} = {s.get('expression')}",
        "split_column": f"Split '{s.get('column')}' into {cols('names')}",
        "combine_columns": f"Combine {cols()} into '{s.get('name')}'",
        "lookup": f"{str(s.get('mode', 'exact')).capitalize()} lookup from {Path(str(s.get('file', ''))).name}"
                  f" on {cols('left_on')}",
        "date_parts": f"Date parts of '{s.get('column')}': {cols('parts')}",
        "extract": f"Extract '{s.get('name')}' from '{s.get('column')}'",
        "group_calc": f"New column {s.get('name')} = {s.get('func')} of {s.get('column')}"
                      + (f" per {cols('groups')}" if s.get("groups") else ""),
    }.get(op, op)


# ======================================================= quick cleaning
def clean(df, trim=True, drop_empty=True, drop_dupes=True, title_cols=None,
          fix_headers=True, fill_missing=None, date_cols=None):
    """One-call cleaning (kept for scripts). Returns (df, log)."""
    steps = []
    if fix_headers:
        df = df.copy()
        df.columns = [str(c).strip() for c in df.columns]
    if trim:
        steps.append({"op": "trim"})
    if drop_empty:
        steps.append({"op": "drop_empty"})
    for c in (date_cols or []):
        steps.append({"op": "convert", "column": c, "to": "date"})
    if title_cols:
        steps.append({"op": "title_case", "columns": list(title_cols)})
    if drop_dupes:
        steps.append({"op": "drop_duplicates"})
    if fill_missing not in (None, ""):
        steps.append({"op": "fill_missing", "method": "value", "value": fill_missing})
    return run_recipe(df, steps)


# ======================================================= profile/health
def health(df):
    cells = df.shape[0] * df.shape[1]
    return {
        "Rows": len(df), "Columns": df.shape[1],
        "Missing %": round(100 * int(df.isna().sum().sum()) / cells, 1) if cells else 0.0,
        "Duplicates": int(df.duplicated().sum()),
        "Empty cols": int(df.isna().all().sum()) if len(df) else 0,
    }


def _hint(name, s):
    """Plain-English warning about a text column (numbers/dates stored as text, extra spaces)."""
    if kind_of(s) != "text":
        return ""
    sample = s.dropna().astype(str).head(2000)
    if sample.empty:
        return ""
    out = []
    stripped = sample.str.strip()
    if (sample != stripped).any():
        out.append("extra spaces")
    st_ = stripped[stripped != ""]
    if len(st_) and not _looks_like_id(name):
        if not st_.str.match(r"^0\d").any() and st_.map(_to_number).notna().mean() >= 0.95:
            out.append("numbers stored as text")
        elif st_.str.match(_DATE_RE).mean() >= 0.95:
            out.append("dates stored as text")
    return ", ".join(out)


def profile(df):
    rows = []
    for c in df.columns:
        s = df[c]
        nn = s.dropna()
        r = {"Column": c, "Type": kind_of(s), "Filled": len(nn),
             "Missing %": round(100 * s.isna().mean(), 1) if len(s) else 0.0,
             "Unique": int(nn.nunique()),
             "Example": _show(nn.iloc[0])[:40] if len(nn) else "",
             "Hint": _hint(c, s), "Min": "", "Max": "", "Average": ""}
        if kind_of(s) == "number" and len(nn):
            r.update({"Min": f"{float(nn.min()):,.4g}", "Max": f"{float(nn.max()):,.4g}",
                      "Average": f"{float(nn.mean()):,.4g}"})
        elif kind_of(s) == "date" and len(nn):
            r.update({"Min": _show(nn.min()), "Max": _show(nn.max())})
        rows.append(r)
    return pd.DataFrame(rows)


# ================================================= quality score / advice
def suggest_steps(df, dayfirst=True):
    """Recommended clean-up steps for this table: [(explanation, step_dict), ...]."""
    out = []
    pf = profile(df)
    hints = pf.set_index("Column")["Hint"]
    n_sp = int(hints.str.contains("extra spaces").sum())
    if n_sp:
        out.append((f"Remove extra spaces in {n_sp} text column(s)", {"op": "trim"}))
    empty_rows = int(df.isna().all(axis=1).sum()) if df.shape[1] else 0
    empty_cols = int(df.isna().all().sum()) if len(df) else 0
    if empty_rows or empty_cols:
        out.append((f"Remove {empty_rows} empty row(s) and {empty_cols} empty column(s)", {"op": "drop_empty"}))
    n_num = int(hints.str.contains("numbers stored as text").sum())
    n_dt = int(hints.str.contains("dates stored as text").sum())
    if n_num or n_dt:
        what = " and ".join(x for x in [f"{n_num} number column(s)" if n_num else "",
                                        f"{n_dt} date column(s)" if n_dt else ""] if x)
        out.append((f"Convert {what} stored as text into real numbers/dates",
                    {"op": "fix_types", "dayfirst": dayfirst}))
    dups = int(df.duplicated().sum())
    if dups:
        out.append((f"Remove {dups} duplicate row(s)", {"op": "drop_duplicates"}))
    return out


def quality_score(df):
    """0-100 score and a label. Lower when data has blanks, duplicates, or text-typed numbers."""
    if df.empty:
        return 0, "No data"
    h = health(df)
    n_hint = int((profile(df)["Hint"] != "").sum())
    score = 100 - min(40, h["Missing %"]) - min(25, 100 * h["Duplicates"] / max(len(df), 1) * 2) \
        - min(25, 5 * n_hint)
    score = int(max(0, round(score)))
    return score, "Excellent" if score >= 90 else "Good" if score >= 75 else "Fair" if score >= 55 else "Needs work"


# ================================================================ fuzzy
def fuzzy_pairs(series, threshold=0.88, max_unique=1500, max_pairs=1000):
    """Find values that are probably the same thing typed differently."""
    counts = series.dropna().astype(str).str.strip().value_counts()
    counts = counts[counts.index != ""].head(max_unique)
    vals = list(counts.index)
    norm = [re.sub(r"\s+", " ", re.sub(r"[^a-z0-9 ]", "", v.lower())).strip() for v in vals]
    sm = difflib.SequenceMatcher(autojunk=False)
    out = []
    for i, a in enumerate(norm):
        if not a:
            continue
        sm.set_seq2(a)
        for j in range(i + 1, len(norm)):
            b = norm[j]
            if not b or abs(len(a) - len(b)) > max(2, 0.25 * max(len(a), len(b))):
                continue
            sm.set_seq1(b)
            if sm.real_quick_ratio() < threshold or sm.quick_ratio() < threshold:
                continue
            r = sm.ratio()
            if r >= threshold:
                out.append((vals[i], vals[j], round(100 * r, 1), int(counts.iloc[i]), int(counts.iloc[j])))
                if len(out) >= max_pairs:
                    break
        if len(out) >= max_pairs:
            break
    res = pd.DataFrame(out, columns=["Keep", "Replace", "Similarity %", "Keep count", "Replace count"])
    return res.sort_values("Similarity %", ascending=False).reset_index(drop=True)


# ================================================================== join
def _norm_key(s):
    def f(v):
        if pd.isna(v):
            return None
        if isinstance(v, float) and v.is_integer():
            v = int(v)
        return str(v).strip().lower()
    return s.map(f)


def join(left, right, left_on, right_on, how="left", right_cols=None,
         first_match_only=True, add_status=True):
    """Excel-style lookup/merge. Keys are matched ignoring spaces, case and 1 vs 1.0.
    Returns (merged_df, stats_dict)."""
    left_on, right_on = _as_list(left_on), _as_list(right_on)
    if not left_on or len(left_on) != len(right_on):
        raise ValueError("Pick the same number of key columns on both sides")
    _need(left, left_on)
    _need(right, right_on)
    keep = list(dict.fromkeys(right_on + (_as_list(right_cols) if right_cols else list(right.columns))))
    r = right[keep].copy()
    L = left.reset_index(drop=True).copy()
    tl = [f"__kl{i}" for i in range(len(left_on))]
    tr = [f"__kr{i}" for i in range(len(right_on))]
    for i, (a, b) in enumerate(zip(left_on, right_on)):
        L[tl[i]], r[tr[i]] = _norm_key(L[a]), _norm_key(r[b])
    r = r.dropna(subset=tr)
    if first_match_only:
        r = r.drop_duplicates(subset=tr, keep="first")
    m = L.merge(r, how=how, left_on=tl, right_on=tr, suffixes=("", "__r"), indicator=True)
    for a, b in zip(left_on, right_on):
        if a == b and a + "__r" in m.columns:
            m[a] = m[a].where(m[a].notna(), m[a + "__r"])
            m = m.drop(columns=[a + "__r"])
    stats = {"Matched": int((m["_merge"] == "both").sum()),
             "Not found in file 2": int((m["_merge"] == "left_only").sum()),
             "Only in file 2": int((m["_merge"] == "right_only").sum())}
    if add_status:
        m["Match status"] = m["_merge"].map({"both": "Matched", "left_only": "Not found in file 2",
                                             "right_only": "Only in file 2"}).astype(str)
    m = m.drop(columns=tl + tr + ["_merge"])
    m.columns = [c[:-3] + "_2" if str(c).endswith("__r") else c for c in m.columns]
    return m.reset_index(drop=True), stats


# ================================================== advanced lookup suite
LOOKUP_MODES = {
    "exact": "Exact match  (XLOOKUP / VLOOKUP)",
    "fuzzy": "Fuzzy match  (typos, different spelling, word order)",
    "approx": "Range / nearest  (tax slabs, price on a date)",
    "contains": "Keyword match  (cell contains a keyword)",
    "aggregate": "Summarize all matches  (SUMIFS / COUNTIFS)",
}
AGG_FUNCS = ["(skip)", "sum", "mean", "count", "min", "max", "first", "last", "nunique", "join text"]


def _norm_text(v, case_sensitive=False, ignore_symbols=False, ignore_order=False):
    """Normalize a lookup key so '  ALI  khan', 'ali khan' and 'Khan Ali' can match."""
    if v is None or (not isinstance(v, str) and pd.isna(v)):
        return None
    if isinstance(v, (float, np.floating)) and float(v).is_integer():
        v = int(v)
    s = re.sub(r"\s+", " ", str(v)).strip()
    if not case_sensitive:
        s = s.lower()
    if ignore_order:
        s = " ".join(sorted(re.findall(r"\w+", s)))
    if ignore_symbols:
        s = re.sub(r"[\W_]+", "", s)
    return s or None


def _blank(x):
    return x is None or x != x          # None or NaN (pandas 3 turns None into NaN)


def _keys(df, cols, **norm):
    parts = [[_norm_text(v, **norm) for v in df[c].tolist()] for c in cols]
    return [None if any(_blank(x) for x in t) else t for t in zip(*parts)]


def _bigrams(s):
    s = f" {s} "
    return {s[i:i + 2] for i in range(len(s) - 1)}


def fuzzy_map(lefts, rights, threshold=0.85, max_pairs=25_000_000, top=200):
    """Best fuzzy match for every distinct string in `lefts`.
    Returns {left: (right, score 0-1)} for matches >= threshold.
    Uses a bigram index, so thousands of distinct values stay fast."""
    lefts = list(dict.fromkeys(x for x in lefts if x))
    rights = list(dict.fromkeys(x for x in rights if x))
    if len(lefts) * len(rights) > max_pairs:
        raise ValueError(f"Too many distinct values to compare ({len(lefts):,} x {len(rights):,}). "
                         "Use Exact match, or filter the data first.")
    rset, index = set(rights), {}
    for r in rights:
        for g in _bigrams(r):
            index.setdefault(g, []).append(r)
    out, sm = {}, difflib.SequenceMatcher(autojunk=False)
    for l in lefts:
        if l in rset:
            out[l] = (l, 1.0)
            continue
        grams = _bigrams(l)
        cnt = collections.Counter()
        for g in grams:
            for r in index.get(g, ()):
                cnt[r] += 1
        need = max(1, int(len(grams) * max(threshold - 0.25, 0.1)))
        best, score = None, 0.0
        sm.set_seq2(l)
        for r, c in cnt.most_common(top):
            if c < need:
                break
            floor = max(threshold, score)
            sm.set_seq1(r)
            if sm.real_quick_ratio() < floor or sm.quick_ratio() < floor:
                continue
            rr = sm.ratio()
            if rr >= threshold and rr > score:
                best, score = r, rr
        if best is not None:
            out[l] = (best, score)
    return out


def _as_comparable(s, dayfirst=False):
    """Series -> float or datetime64[ns] for range lookups."""
    if pd.api.types.is_datetime64_any_dtype(s):
        return s.astype("datetime64[ns]"), "date"
    if pd.api.types.is_numeric_dtype(s):
        return s.astype(float), "number"
    nn = s.dropna().astype(str).str.strip()
    nn = nn[nn != ""]
    if len(nn) and nn.str.match(_DATE_RE).mean() >= 0.9:
        return _parse_dates(s, dayfirst).astype("datetime64[ns]"), "date"
    return s.map(_to_number), "number"


def _agg_text(x):
    return ", ".join(dict.fromkeys(str(v) for v in x.dropna() if str(v).strip() != ""))


def lookup(left, right, left_on, right_on, return_cols=None, mode="exact", *, match="first",
           not_found=None, threshold=0.85, direction="backward", aggs=None,
           case_sensitive=False, ignore_symbols=False, ignore_order=False, add_status=True,
           dayfirst=False):
    """Advanced lookup of columns from `right` into `left`. All rows of `left` are kept.

    mode      exact | fuzzy | approx | contains | aggregate
    match     (exact) which row if several match: first | last | all (all values joined with '; ')
    threshold (fuzzy) 0-1 similarity needed
    direction (approx) backward = biggest value <= yours (VLOOKUP TRUE) | forward | nearest
    dayfirst  (approx) text dates are day/month/year
    aggs      (aggregate) {column: 'sum'|'mean'|'count'|'min'|'max'|'first'|'last'|'nunique'|'join text'}
    Returns (result_df, stats_dict, unmatched_report_df).
    """
    left_on, right_on = _as_list(left_on), _as_list(right_on)
    if not left_on or len(left_on) != len(right_on):
        raise ValueError("Pick the same number of key columns in both files")
    _need(left, left_on)
    _need(right, right_on)
    if mode not in LOOKUP_MODES:
        raise ValueError(f"Unknown lookup mode: {mode}")
    L, R = left.reset_index(drop=True), right.reset_index(drop=True)
    ret = _as_list(return_cols) if return_cols else [c for c in R.columns if c not in right_on]
    _need(R, ret)
    if mode in ("approx", "contains") and len(left_on) != 1:
        raise ValueError("This method uses exactly one key column on each side")
    norm = dict(case_sensitive=case_sensitive, ignore_symbols=ignore_symbols,
                ignore_order=ignore_order and mode != "contains")
    lk, rk = _keys(L, left_on, **norm), _keys(R, right_on, **norm)

    # ------------------------------------------------ SUMIFS-style summary
    if mode == "aggregate":
        aggs = {c: f for c, f in (aggs or {}).items() if f and f != "(skip)"}
        if not aggs:
            raise ValueError("Choose at least one column and a calculation (sum, count, ...)")
        _need(R, list(aggs))
        W = R.copy()
        for c, f in aggs.items():
            if f in ("sum", "mean", "min", "max") and not pd.api.types.is_numeric_dtype(W[c]):
                W[c] = W[c].map(_to_number)
        W["__k"] = ["\x1f".join(k) if k else None for k in rk]
        W = W.dropna(subset=["__k"])
        spec = {f"{c} ({f})": (c, _agg_text if f == "join text" else f) for c, f in aggs.items()}
        g = W.groupby("__k")
        res = g.agg(**spec)
        res["Rows matched"] = g.size()
        out = L.copy()
        out["__k"] = ["\x1f".join(k) if k else None for k in lk]
        out = out.merge(res, how="left", left_on="__k", right_index=True).drop(columns="__k")
        found = out["Rows matched"].notna().to_numpy()
        zero = [f"{c} ({f})" for c, f in aggs.items() if f in ("sum", "count", "nunique")] + ["Rows matched"]
        for c in zero:
            out[c] = out[c].fillna(0)
        if not_found not in (None, ""):
            for c in res.columns:
                if c not in zero:
                    out[c] = out[c].astype(object).where(found, not_found)
        stats = {"Found": int(found.sum()), "Not found": int((~found).sum())}
        return out.reset_index(drop=True), stats, pd.DataFrame()

    # ----------------------------------------- row-matching modes
    n = len(L)
    pos = np.full(n, -1, dtype=int)
    score = np.full(n, np.nan)
    many = None
    pick = (lambda h: h[-1]) if match == "last" else (lambda h: h[0])

    if mode == "exact":
        index = {}
        for i, k in enumerate(rk):
            if k is not None:
                index.setdefault(k, []).append(i)
        hits = [index.get(k) if k is not None else None for k in lk]
        pos = np.array([pick(h) if h else -1 for h in hits], dtype=int)
        if match == "all":
            many = hits

    elif mode == "fuzzy":
        sj = lambda k: None if k is None else " ".join(k)
        ls, rs = [sj(k) for k in lk], [sj(k) for k in rk]
        fm = fuzzy_map(ls, rs, threshold)
        rindex = {}
        for i, r in enumerate(rs):
            if r:
                rindex.setdefault(r, []).append(i)
        for i, l in enumerate(ls):
            if l in fm:
                r, sc = fm[l]
                pos[i], score[i] = pick(rindex[r]), sc
        if match == "all":
            many = [rindex[fm[l][0]] if l in fm else None for l in ls]

    elif mode == "approx":
        lv, kind_l = _as_comparable(L[left_on[0]], dayfirst)
        rv, kind_r = _as_comparable(R[right_on[0]], dayfirst)
        if kind_l != kind_r:
            raise ValueError("The key columns must both be numbers or both be dates")
        if lv.notna().sum() < 0.5 * max(L[left_on[0]].notna().sum(), 1) or rv.notna().sum() == 0:
            raise ValueError("Range lookup needs numbers or dates in the key columns")
        Lt = pd.DataFrame({"__k": lv.to_numpy(), "__lp": np.arange(n)}).dropna(subset=["__k"]).sort_values("__k")
        Rt = pd.DataFrame({"__k": rv.to_numpy(), "__rp": np.arange(len(R))}).dropna(subset=["__k"]).sort_values("__k")
        if len(Lt) and len(Rt):
            m = pd.merge_asof(Lt, Rt, on="__k", direction=direction)
            pos[m["__lp"].to_numpy()] = m["__rp"].fillna(-1).astype(int).to_numpy()

    elif mode == "contains":
        kws = {}
        for i, k in enumerate(rk):
            if k:
                kws.setdefault(k[0], i)
        order = sorted(kws, key=len, reverse=True)
        uniq = {k[0] for k in lk if k}
        if len(uniq) * len(order) > 20_000_000:
            raise ValueError("Too many values to scan. Filter the data first.")
        cache = {}
        for i, k in enumerate(lk):
            if k:
                t = k[0]
                if t not in cache:
                    cache[t] = next((kw for kw in order if kw in t), None)
                if cache[t]:
                    pos[i] = kws[cache[t]]

    # ------------------------------------------------- build the result
    found = pos >= 0
    out = L.copy()

    def taken(c):
        if len(R) == 0:
            return pd.Series([np.nan] * n, index=range(n), dtype=object)
        return R[c].iloc[np.where(found, pos, 0)].reset_index(drop=True).where(found)

    def fill(t):
        if not_found in (None, ""):
            return t
        if pd.api.types.is_numeric_dtype(t) and _NUM_OK.fullmatch(str(not_found).replace(",", "").strip() or "x"):
            return t.where(found, float(str(not_found).replace(",", "")))
        return t.astype(object).where(found, not_found)

    def unique_name(c):
        name, i = (c if c not in out.columns else f"{c} (file 2)"), 2
        while name in out.columns:
            name, i = f"{c} (file 2 #{i})", i + 1
        return name

    if match == "all" and many is not None:
        for c in ret:
            cache = {}
            col = []
            for h in many:
                if not h:
                    col.append(np.nan if not_found in (None, "") else not_found)
                    continue
                key = tuple(h)
                if key not in cache:
                    cache[key] = "; ".join(dict.fromkeys(str(v) for v in R[c].iloc[list(h)].dropna())) or np.nan
                col.append(cache[key])
            out[unique_name(c)] = col
    else:
        for c in ret:
            out[unique_name(c)] = fill(taken(c))

    def raw_key(p):
        return " | ".join(str(R[c].iloc[p]) for c in right_on)

    if mode in ("fuzzy", "approx", "contains"):
        out[unique_name("Matched key")] = [raw_key(p) if p >= 0 else np.nan for p in pos]
    if mode == "fuzzy":
        out[unique_name("Match score %")] = np.round(score * 100, 1)
    if add_status:
        if mode == "fuzzy":
            st_ = np.where(~found, "Not found", np.where(score >= 0.9999, "Found (exact)", "Found (similar)"))
        else:
            st_ = np.where(found, "Found", "Not found")
        out[unique_name("Lookup status")] = st_
    stats = {"Found": int(found.sum()), "Not found": int((~found).sum())}
    if mode == "fuzzy":
        stats["Similar, not exact"] = int((found & (score < 0.9999)).sum())

    # -------------------------------------- why did some keys not match?
    report = pd.DataFrame()
    if mode in ("exact", "fuzzy") and len(left_on) == 1 and (~found).any():
        raw = L.loc[~found, left_on[0]].dropna().astype(str)
        raw = raw[raw.str.strip() != ""]
        counts = raw.value_counts().head(300)
        rmap = {}
        for i, k in enumerate(rk):
            if k:
                rmap.setdefault(" ".join(k), str(R[right_on[0]].iloc[i]))
        lnorm = {r: _norm_text(r, **norm) for r in counts.index}
        try:
            fm = fuzzy_map(list(lnorm.values()), list(rmap), 0.55)
        except ValueError:
            fm = {}
        rows = []
        for r, cnt in counts.items():
            m = fm.get(lnorm[r])
            rows.append({"Key in file 1": r, "Rows": int(cnt),
                         "Closest in file 2": rmap[m[0]] if m else "",
                         "Score %": round(100 * m[1], 1) if m else np.nan})
        report = pd.DataFrame(rows)
    return out, stats, report


# ============================================================ chart tables
def chart_table(df, x, ys, agg="sum", group=None, period=None, top=30):
    """Data for bar/line/area charts: group by x (optionally by date period), one column per y."""
    ys = _as_list(ys)
    _need(df, [x] + ys + ([group] if group else []))
    d = df.copy()
    xs = d[x]
    if period and period != "none":
        dt = xs if pd.api.types.is_datetime64_any_dtype(xs) else _parse_dates(xs)
        fmt = {"day": "D", "week": "W", "month": "M", "quarter": "Q", "year": "Y"}[period]
        d["__x"] = dt.dt.to_period(fmt).dt.to_timestamp()
    else:
        d["__x"] = xs
    for y in ys:
        if agg not in ("count", "nunique") and not pd.api.types.is_numeric_dtype(d[y]):
            d[y] = d[y].map(_to_number)
    d = d.dropna(subset=["__x"])
    keys = ["__x"] + ([group] if group else [])
    t = d.groupby(keys, dropna=True)[ys].agg(agg).reset_index()
    if group:
        t = t.pivot(index="__x", columns=group, values=ys[0]).fillna(0)
        t.columns = [str(c) for c in t.columns]
    else:
        t = t.set_index("__x")
    if not (period and period != "none") and len(t) > top:
        t = t.loc[t.sum(axis=1).sort_values(ascending=False).head(top).index]
    elif not (period and period != "none"):
        t = t.loc[t.sum(axis=1).sort_values(ascending=False).index]
    else:
        t = t.sort_index()
    t.index.name = x
    return t


def histogram_table(s, bins=20):
    v = s.map(_to_number).dropna()
    if v.empty:
        raise ValueError("No numbers in this column")
    counts, edges = np.histogram(v, bins=bins)
    labels = [f"{edges[i]:,.4g} to {edges[i + 1]:,.4g}" for i in range(len(counts))]
    return pd.DataFrame({"Rows": counts}, index=pd.Index(labels, name=str(s.name)))


# ================================================ edit the EXISTING workbook
PALETTES = {
    "Excel classic": ["4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47", "264478", "9E480E"],
    "Green": ["1E6B47", "2F9461", "7CC49A", "B7791F", "3B82A0", "8E6BBF", "C0504D", "7F7F7F"],
    "Blue": ["1F4E79", "2E75B6", "9DC3E6", "5B9BD5", "203864", "8FAADC", "BDD7EE", "44546A"],
    "Warm": ["C0504D", "ED7D31", "FFC000", "F4B183", "9E480E", "BF8F00", "7F6000", "FFD966"],
    "Pastel": ["8FAADC", "F4B183", "A9D18E", "FFD966", "C9A0DC", "9DC3E6", "F8CBAD", "C5E0B3"],
}
CHART_KINDS = ["column", "bar", "line", "area", "pie", "scatter"]
_FONT = "Arial"


def _py(v):
    """Value safe to put in an openpyxl cell (NaN -> None, numpy -> python, Timestamp -> datetime)."""
    if v is None:
        return None
    try:
        if pd.isna(v):
            return None
    except (TypeError, ValueError):
        pass
    if isinstance(v, pd.Timestamp):
        return v.to_pydatetime()
    if isinstance(v, np.generic):
        return v.item()
    return v


_FTOK = re.compile(r"\s*(?:(`[^`]+`)|([A-Za-z_]\w*)|(\d+\.?\d*|\.\d+)|(\*\*|[-+*/()]))")


def excel_formula_template(expr, letters):
    """Translate 'Qty * Price' into '=E{r}*F{r}' ({r} = row number).
    letters = {column name: column letter}.  Returns None if it can't be mirrored in Excel."""
    expr = str(expr).strip()
    if not expr or "//" in expr:
        return None
    pos, out = 0, []
    while pos < len(expr):
        m = _FTOK.match(expr, pos)
        if not m or m.end() == pos:
            return None
        bt, ident, num, op = m.groups()
        if bt or ident:
            name = bt[1:-1] if bt else ident
            if name not in letters:
                return None
            out.append(f"{letters[name]}{{r}}")
        elif num:
            out.append(num)
        else:
            out.append("^" if op == "**" else op)
        pos = m.end()
    return "=" + "".join(out)


def _step_columns(step):
    cols = set(_as_list(step.get("columns")) + _as_list(step.get("groups")) + _as_list(step.get("names")))
    for k_ in ("column", "name"):
        if step.get(k_):
            cols.add(step[k_])
    cols |= set((step.get("mapping") or {}).keys()) if step.get("op") == "rename" else set()
    return cols


def formula_columns(steps):
    """{new column: expression} for calculated columns that can stay live Excel formulas."""
    out = {}
    for i, s in enumerate(steps):
        op = s.get("op")
        if op == "add_column" and s.get("as_formula", True):
            out[str(s["name"]).strip()] = str(s["expression"]).strip()
        elif op in ("drop_columns",):
            for c in _as_list(s.get("columns")):
                out.pop(c, None)
        elif op == "keep_columns":
            keep = set(_as_list(s.get("columns")))
            out = {k_: v for k_, v in out.items() if k_ in keep}
        elif op == "rename":
            for a_, b_ in (s.get("mapping") or {}).items():
                if a_ in out:
                    out[b_] = out.pop(a_)
        elif op in ("fill_missing", "replace", "map_values", "convert", "fix_types", "title_case", "upper",
                    "lower", "split_column", "combine_columns", "extract", "group_calc", "date_parts", "lookup"):
            touched = _step_columns(s)
            if op in ("fill_missing", "fix_types", "lookup") and not _as_list(s.get("columns")):
                touched |= set(out)            # applies to every column
            for c in list(out):
                if c in touched:
                    out.pop(c)
    return out


def source_info(src_bytes):
    """What is inside an uploaded .xlsx: sheet names and things we cannot keep."""
    info = {"sheets": [], "warnings": []}
    try:
        wb = load_workbook(BytesIO(src_bytes), read_only=True)
        info["sheets"] = list(wb.sheetnames)
        wb.close()
        with zipfile.ZipFile(BytesIO(src_bytes)) as z:
            names = z.namelist()
            if any(n.startswith("xl/slicers/") for n in names):
                info["warnings"].append("slicers")
            for n in names:
                if n.startswith("xl/drawings/drawing") and n.endswith(".xml"):
                    if b"<xdr:sp " in z.read(n):
                        info["warnings"].append("shapes or text boxes")
                        break
    except Exception:
        info["warnings"].append("unreadable")
    return info


def _style_header(cell):
    from openpyxl.styles import Alignment, Font, PatternFill
    cell.font = Font(name=_FONT, bold=True, color="FFFFFF", size=10)
    cell.fill = PatternFill("solid", fgColor="1E6B47")
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _col_format(s):
    if pd.api.types.is_datetime64_any_dtype(s):
        return "yyyy-mm-dd"
    if pd.api.types.is_numeric_dtype(s) and not pd.api.types.is_bool_dtype(s):
        v = s.dropna()
        if v.empty:
            return None
        if (v % 1 != 0).any():
            return "#,##0.00"
        return "#,##0" if v.abs().max() >= 100000 else None
    return None


def _unique_sheet(wb, base):
    base = safe_name(base)
    name, i = base, 2
    while name in wb.sheetnames:
        suffix = f" ({i})"
        name, i = base[:31 - len(suffix)] + suffix, i + 1
    return name


def _write_table(ws, df, r0=1, c0=1, bold_last=False, widths=True):
    """Write df with a styled header at (r0, c0). Returns (last_row, last_col)."""
    from openpyxl.styles import Border, Font, Side
    df = _excel_safe(df)
    n, m = df.shape
    for j, c in enumerate(df.columns):
        _style_header(ws.cell(r0, c0 + j, str(c)))
    fonts = [_col_format(df.iloc[:, j]) for j in range(m)]
    cols = [df.iloc[:, j].tolist() for j in range(m)]
    f = Font(name=_FONT, size=10)
    for j in range(m):
        fmt = fonts[j]
        for i, v in enumerate(cols[j]):
            cell = ws.cell(r0 + 1 + i, c0 + j, _py(v))
            cell.font = f
            if fmt:
                cell.number_format = fmt
    if bold_last and n:
        top = Border(top=Side(style="thin"))
        for j in range(m):
            cell = ws.cell(r0 + n, c0 + j)
            cell.font = Font(name=_FONT, size=10, bold=True)
            cell.border = top
    if widths:
        for j, c in enumerate(df.columns):
            w = max([len(str(c))] + [len(str(v)) for v in cols[j][:300]]) + 2
            ws.column_dimensions[get_column_letter(c0 + j)].width = min(max(w, 9), 48)
    ws.freeze_panes = ws.cell(r0 + 1, c0) if (r0, c0) == (1, 1) else ws.freeze_panes
    return r0 + n, c0 + m - 1


def _add_chart(ws, spec, r0, c0, nrows, ncols, anchor):
    """Native Excel chart from the table at (r0, c0): first column = categories, others = series."""
    from openpyxl.chart import AreaChart, BarChart, LineChart, PieChart, Reference, ScatterChart, Series
    from openpyxl.chart.series import DataPoint
    kind = spec.get("kind", "column")
    colors = [c.lstrip("#").upper() for c in (spec.get("colors") or PALETTES["Excel classic"])]
    nser = ncols - 1
    if kind == "scatter":
        ch = ScatterChart()
        ch.style = 13
        xs = Reference(ws, min_col=c0, min_row=r0 + 1, max_row=r0 + nrows)
        for j in range(nser):
            ys = Reference(ws, min_col=c0 + 1 + j, min_row=r0, max_row=r0 + nrows)
            s = Series(ys, xs, title_from_data=True)
            s.marker.symbol = "circle"
            s.marker.size = 6
            col = colors[j % len(colors)]
            s.marker.graphicalProperties.solidFill = col
            s.marker.graphicalProperties.line.solidFill = col
            s.graphicalProperties.line.noFill = True
            ch.series.append(s)
    else:
        ch = {"column": BarChart, "bar": BarChart, "line": LineChart, "area": AreaChart, "pie": PieChart}[kind]()
        if kind in ("column", "bar"):
            ch.type = "col" if kind == "column" else "bar"
            if spec.get("stacked"):
                ch.grouping, ch.overlap = "stacked", 100
        if kind == "area" and spec.get("stacked"):
            ch.grouping = "stacked"
        data = Reference(ws, min_col=c0 + 1, max_col=c0 + nser, min_row=r0, max_row=r0 + nrows)
        ch.add_data(data, titles_from_data=True)
        ch.set_categories(Reference(ws, min_col=c0, min_row=r0 + 1, max_row=r0 + nrows))
        for j, s in enumerate(ch.series):
            col = colors[j % len(colors)]
            if kind == "line":
                s.graphicalProperties.line.solidFill = col
                s.graphicalProperties.line.width = 28575
                s.marker.symbol = "circle"
                s.marker.size = 6
                s.marker.graphicalProperties.solidFill = col
                s.marker.graphicalProperties.line.solidFill = col
                s.smooth = False
            elif kind == "pie" or (spec.get("vary") and nser == 1 and kind in ("column", "bar")):
                s.graphicalProperties.solidFill = col
                for i in range(nrows):
                    pt = DataPoint(idx=i)
                    pc = colors[i % len(colors)]
                    pt.graphicalProperties.solidFill = pc
                    pt.graphicalProperties.line.solidFill = pc
                    s.dPt.append(pt)
            else:
                s.graphicalProperties.solidFill = col
                s.graphicalProperties.line.solidFill = col
    if spec.get("title"):
        ch.title = spec["title"]
    if kind != "pie":
        if spec.get("x_title"):
            ch.x_axis.title = spec["x_title"]
        if spec.get("y_title"):
            ch.y_axis.title = spec["y_title"]
        ch.x_axis.delete = False
        ch.y_axis.delete = False
    if nser <= 1 and kind != "pie" and not spec.get("vary"):
        ch.legend = None
    elif ch.legend is not None:
        ch.legend.position = "b"
    ch.width, ch.height = spec.get("width", 20), spec.get("height", 10.5)
    ws.add_chart(ch, anchor)


def build_workbook(src_bytes, df, steps=(), outputs=(), data_sheet=None, header_row=0, totals=False,
                   zebra=False, scales=False, log=None, change_log=True, force_data=False):
    """Write the current data and every added output INTO the user's workbook.

    src_bytes   original .xlsx bytes (None -> a new workbook)
    data_sheet  name of the sheet that holds the data (new workbook: 'Data')
    outputs     [{sheet, df, place, chart, bold_last} | {highlight: [(row, col)]}]
    Returns bytes of the finished .xlsx."""
    from openpyxl.formatting.rule import ColorScaleRule, FormulaRule
    from openpyxl.styles import Border, Font, PatternFill, Side
    df = _excel_safe(df.reset_index(drop=True))
    notes = []
    if src_bytes:
        wb = load_workbook(BytesIO(src_bytes))
        ws = wb[data_sheet] if data_sheet in wb.sheetnames else wb.worksheets[0]
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = safe_name(data_sheet or "Data")
    hr = int(header_row) + 1
    n, m = df.shape
    changed = bool(steps) or not src_bytes or force_data

    if changed:
        if src_bytes:
            old_rows, old_cols = ws.max_row, ws.max_column
            nform = sum(1 for row in ws.iter_rows(min_row=hr, max_row=min(old_rows, hr + 5000))
                        for c in row if isinstance(c.value, str) and c.value.startswith("="))
            if nform:
                notes.append(f"Formulas in the data sheet '{ws.title}' were replaced by their values.")
            for name in list(ws.tables):
                del ws.tables[name]
            for rng in list(ws.merged_cells.ranges):
                if rng.max_row >= hr:
                    ws.unmerge_cells(str(rng))
            head_src = copy_style = ws.cell(hr, 1)._style if old_cols >= 1 else None
            for j, c in enumerate(df.columns):
                cell = ws.cell(hr, 1 + j)
                cell.value = str(c)
                if j >= old_cols and copy_style is not None:
                    cell._style = copy(copy_style)
                elif copy_style is None:
                    _style_header(cell)
            fmts = [_col_format(df.iloc[:, j]) for j in range(m)]
            cols = [df.iloc[:, j].tolist() for j in range(m)]
            for j in range(m):
                for i, v in enumerate(cols[j]):
                    cell = ws.cell(hr + 1 + i, 1 + j)
                    cell.value = _py(v)
                    if fmts[j] and (j >= old_cols or cell.number_format == "General"):
                        cell.number_format = fmts[j]
            if old_rows > hr + n:
                ws.delete_rows(hr + n + 1, old_rows - (hr + n))
            if old_cols > m:
                ws.delete_cols(m + 1, old_cols - m)
            if ws.auto_filter.ref:
                ws.auto_filter.ref = f"A{hr}:{get_column_letter(m)}{hr + n}"
            for j, c in enumerate(df.columns):
                letter = get_column_letter(1 + j)
                if j >= old_cols:
                    w = max([len(str(c))] + [len(str(v)) for v in cols[j][:300]]) + 2
                    ws.column_dimensions[letter].width = min(max(w, 9), 48)
        else:
            _write_table(ws, df, 1, 1)

        # live Excel formulas for calculated columns
        letters = {str(c): get_column_letter(1 + j) for j, c in enumerate(df.columns)}
        for name, expr in formula_columns(list(steps)).items():
            if name in letters and n:
                tpl = excel_formula_template(expr, letters)
                if tpl:
                    j = list(df.columns).index(name)
                    fmt = _col_format(df.iloc[:, j]) or "General"
                    for i in range(n):
                        cell = ws.cell(hr + 1 + i, 1 + j)
                        cell.value = tpl.format(r=hr + 1 + i)
                        cell.number_format = fmt if fmt != "General" else "#,##0.00"
                    notes.append(f"Column '{name}' is a live formula: {tpl.format(r=hr + 1)}")

    # totals / zebra / color scales on the data range
    last = hr + n
    num_idx = [j for j in range(m) if pd.api.types.is_numeric_dtype(df.iloc[:, j])
               and not pd.api.types.is_bool_dtype(df.iloc[:, j])]
    if totals and n and num_idx:
        tr = last + 1
        lab = next((j for j in range(m) if j not in num_idx), None)
        if lab is not None:
            ws.cell(tr, 1 + lab, "Total").font = Font(name=_FONT, bold=True, size=10)
        for j in num_idx:
            L = get_column_letter(1 + j)
            c = ws.cell(tr, 1 + j, f"=SUBTOTAL(109,{L}{hr + 1}:{L}{last})")
            c.font = Font(name=_FONT, bold=True, size=10)
            c.border = Border(top=Side(style="thin"))
            c.number_format = "#,##0.00" if (df.iloc[:, j].dropna() % 1 != 0).any() else "#,##0"
    if zebra and n:
        ws.conditional_formatting.add(f"A{hr + 1}:{get_column_letter(max(m, 1))}{last}", FormulaRule(
            formula=["MOD(ROW(),2)=0"], fill=PatternFill(start_color="F1F6F3", end_color="F1F6F3", fill_type="solid")))
    if scales and n:
        for j in num_idx:
            L = get_column_letter(1 + j)
            ws.conditional_formatting.add(f"{L}{hr + 1}:{L}{last}", ColorScaleRule(
                start_type="min", start_color="FFFFFF", end_type="max", end_color="7CC49A"))

    # added outputs: tables, pivots, charts, highlights
    for spec in outputs:
        if spec.get("highlight"):
            red = PatternFill("solid", fgColor="FFC7CE")
            fcol = Font(name=_FONT, size=10, color="9C0006")
            names = list(df.columns)
            for (ri, cname) in spec["highlight"]:
                if cname in names and 0 <= ri < n:
                    cell = ws.cell(hr + 1 + ri, 1 + names.index(cname))
                    cell.fill, cell.font = red, fcol
            continue
        if spec.get("multi"):
            for nm, tdf in spec["multi"].items():
                mws = wb.create_sheet(_unique_sheet(wb, nm))
                _write_table(mws, tdf.reset_index(drop=True))
            continue
        t = _excel_safe(spec["df"].reset_index(drop=True))
        place = spec.get("place", "new")
        if place == "new" or (place != "data" and place not in wb.sheetnames):
            tws = wb.create_sheet(_unique_sheet(wb, spec["sheet"]))
            r0 = c0 = 1
            _write_table(tws, t, r0, c0, spec.get("bold_last", False))
            anchor = f"{get_column_letter(len(t.columns) + 2)}2"
        else:
            tws = ws if place == "data" else wb[place]
            c0, r0 = tws.max_column + 2, 1
            _write_table(tws, t, r0, c0, spec.get("bold_last", False), widths=True)
            anchor = f"{get_column_letter(c0)}{len(t) + 4}"
        if spec.get("chart") and len(t) and len(t.columns) >= 2:
            nr, nc = len(t), len(t.columns)
            if spec.get("bold_last") and str(t.iloc[-1, 0]) == "Total":      # never chart the pivot totals
                nr -= 1
            if spec.get("bold_last") and nc > 2 and str(t.columns[-1]).endswith("Total"):
                nc -= 1
            if nr:
                _add_chart(tws, spec["chart"], r0, c0, nr, nc, anchor)

    # change log
    if change_log and (log or notes):
        lws = wb.create_sheet(_unique_sheet(wb, "Change log"))
        rows = [("Excel Studio change log", ""), ("Created", datetime.now().strftime("%Y-%m-%d %H:%M"))]
        rows += [("", "")] + [("Step", s_) for s_ in (log or [])] + [("", "")] + [("Note", x) for x in notes]
        for i, (a_, b_) in enumerate(rows, 1):
            lws.cell(i, 1, a_).font = Font(name=_FONT, size=10, bold=(i == 1 or a_ in ("Created",)))
            lws.cell(i, 2, b_).font = Font(name=_FONT, size=10)
        lws.column_dimensions["A"].width = 24
        lws.column_dimensions["B"].width = 110
    wb.calculation.fullCalcOnLoad = True
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


def save_in_place(path, data, backup_of=None):
    """Write bytes over the original file. Makes a time-stamped backup first (once per session).
    Returns the backup path (or None)."""
    p = clean_path(path)
    backup = None
    if p.exists() and backup_of is None:
        backup = p.with_name(f"{p.stem}_backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}{p.suffix}")
        backup.write_bytes(p.read_bytes())
    tmp = p.with_name(f".{p.name}.tmp")
    try:
        tmp.write_bytes(data)
        os.replace(tmp, p)
    except PermissionError:
        try:
            tmp.unlink()
        except OSError:
            pass
        raise PermissionError(f"Cannot write {p.name}. Close it in Excel and try again.")
    return str(backup) if backup else backup_of


# ======================================================= recipe library
APP_DIR = Path(__file__).resolve().parent
RECIPES_DIR = APP_DIR / "recipes"


def _slug(name):
    out = re.sub(r"[^\w\- ]+", "", str(name), flags=re.UNICODE).strip().replace(" ", "_")
    return out[:60] or "recipe"


def save_recipe(name, steps, note=""):
    """Save steps under a name in the recipes folder. Returns the file path."""
    RECIPES_DIR.mkdir(exist_ok=True)
    path = RECIPES_DIR / f"{_slug(name)}.json"
    path.write_text(json.dumps({"name": str(name).strip(), "saved": datetime.now().strftime("%Y-%m-%d %H:%M"),
                                "note": note, "steps": steps}, indent=2, ensure_ascii=False), encoding="utf-8")
    return path


def load_recipe_file(path):
    """Read a recipe file. Accepts the new format and a plain list of steps."""
    data = json.loads(Path(path).read_text(encoding="utf-8"))
    steps = data["steps"] if isinstance(data, dict) else data
    if not isinstance(steps, list) or not all(isinstance(x, dict) and "op" in x for x in steps):
        raise ValueError("This is not a recipe file")
    return steps


def list_recipes():
    out = []
    for p in sorted(RECIPES_DIR.glob("*.json")) if RECIPES_DIR.is_dir() else []:
        try:
            d = json.loads(p.read_text(encoding="utf-8"))
            steps = d["steps"] if isinstance(d, dict) else d
            out.append({"name": d.get("name", p.stem) if isinstance(d, dict) else p.stem, "path": str(p),
                        "steps": len(steps), "saved": d.get("saved", "") if isinstance(d, dict) else ""})
        except Exception:
            continue
    return sorted(out, key=lambda r: r["saved"], reverse=True)


def delete_recipe(path):
    try:
        Path(path).unlink()
    except FileNotFoundError:
        pass


# ===================================================== batch / folder runs
def _bytes_of(f):
    if isinstance(f, (str, Path)):
        return Path(f).read_bytes()
    _rewind(f)
    b = f.read()
    _rewind(f)
    return b


def process_files(items, steps, merge=False, header_row=0, sheet=0, totals=False,
                  zebra=False, scales=False, progress=None):
    """Run a recipe on several files.  items = [(display_name, path_or_file), ...]
    Returns a list of dicts: name, ok, rows, message, output_name, data."""
    results = []
    jobs = [("merged", items)] if merge else [(Path(n).stem, [(n, f)]) for n, f in items]
    for i, (stem, group) in enumerate(jobs):
        names = ", ".join(n for n, _ in group)
        try:
            frames = [read_file(f, sheet, header_row) for _, f in group]
            df = merge_frames(frames, [n for n, _ in group]) if len(frames) > 1 else frames[0]
            out, log = run_recipe(df, steps)
            data = None
            if not merge and str(group[0][0]).lower().endswith(".xlsx"):
                try:       # update the user's own workbook: other sheets stay, data sheet is updated
                    src = _bytes_of(group[0][1])
                    names_ = source_info(src)["sheets"]
                    dsheet = sheet if isinstance(sheet, str) else (names_[sheet] if names_ else None)
                    data = build_workbook(src, out, steps, [], dsheet, header_row, totals, zebra, scales, log=log)
                except Exception:
                    data = None
            if data is None:
                data = to_excel_bytes({"Result": out}, log=log, totals=totals, zebra=zebra, scales=scales)
            results.append({"name": names, "ok": True, "rows": len(out), "message": "Processed",
                            "output_name": f"{stem}_processed.xlsx", "data": data})
        except Exception as e:
            results.append({"name": names, "ok": False, "rows": 0, "message": str(e),
                            "output_name": "", "data": b""})
        if progress:
            progress((i + 1) / len(jobs), names)
    return results


def results_zip(results):
    return zip_bytes({r["output_name"]: r["data"] for r in results if r["ok"]})


# --------------------------------------------------------- folder watcher
_WATCH = {}


def _flags(merge, totals):
    return (["--merge"] if merge else []) + (["--totals"] if totals else [])


def start_watcher(recipe_path, in_dir, out_dir, interval=10, merge=False, totals=False):
    """Run run_batch.py --watch in the background. Returns the watcher key."""
    in_dir, out_dir = clean_path(in_dir), clean_path(out_dir)
    if not in_dir.is_dir():
        raise ValueError(f"Input folder not found: {in_dir}")
    out_dir.mkdir(parents=True, exist_ok=True)
    key = str(in_dir.resolve())
    stop_watcher(key)
    RECIPES_DIR.mkdir(exist_ok=True)
    log = RECIPES_DIR / f"watch_{_slug(in_dir.name)}.log"
    logf = open(log, "a", encoding="utf-8")
    cmd = [sys.executable, "-u", str(APP_DIR / "run_batch.py"), str(recipe_path), "--input", str(in_dir),
           "--output", str(out_dir), "--watch", "--interval", str(int(interval))] + _flags(merge, totals)
    env = dict(os.environ, PYTHONIOENCODING="utf-8")
    proc = subprocess.Popen(cmd, stdout=logf, stderr=subprocess.STDOUT, cwd=str(APP_DIR), env=env,
                            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    _WATCH[key] = {"proc": proc, "log": log, "logf": logf, "started": datetime.now().strftime("%Y-%m-%d %H:%M"),
                   "in": str(in_dir), "out": str(out_dir), "recipe": str(recipe_path)}
    return key


def stop_watcher(key):
    w = _WATCH.pop(key, None)
    if w:
        if w["proc"].poll() is None:
            w["proc"].terminate()
            try:
                w["proc"].wait(timeout=5)
            except Exception:
                w["proc"].kill()
        w["logf"].close()


def watchers():
    """[{key, running, started, in, out, recipe, log}] for every watcher started by this app."""
    return [{"key": k_, "running": w["proc"].poll() is None, "started": w["started"], "in": w["in"],
             "out": w["out"], "recipe": w["recipe"], "log": str(w["log"])} for k_, w in _WATCH.items()]


def tail_log(path, n=15):
    try:
        return "\n".join(Path(path).read_text(encoding="utf-8", errors="replace").splitlines()[-n:])
    except FileNotFoundError:
        return ""


def process_folder_once(recipe_path, in_dir, out_dir, merge=False, totals=False):
    """Process every Excel/CSV in a folder right now. Returns results (see process_files)."""
    in_dir, out_dir = clean_path(in_dir), clean_path(out_dir)
    if not in_dir.is_dir():
        raise ValueError(f"Input folder not found: {in_dir}")
    files = sorted(p for p in in_dir.iterdir() if p.suffix.lower() in (".xlsx", ".xls", ".csv")
                   and not p.name.startswith("~$") and not p.stem.endswith("_processed"))
    if not files:
        raise ValueError("No Excel or CSV files in that folder")
    res = process_files([(p.name, p) for p in files], load_recipe_file(recipe_path), merge, totals=totals)
    out_dir.mkdir(parents=True, exist_ok=True)
    for r in res:
        if r["ok"]:
            (out_dir / r["output_name"]).write_bytes(r["data"])
    return res


def schedule_files(name, recipe_path, in_dir, out_dir, when="08:00", freq="Daily", merge=False, totals=False):
    """Text for a Windows scheduled task. Returns dict(bat_name, bat, command, cron)."""
    slug = _slug(name)
    flags = " ".join(_flags(merge, totals))
    flags = (" " + flags) if flags else ""
    py = sys.executable
    log = APP_DIR / "recipes" / f"schedule_{slug}.log"
    bat_name = f"run_{slug}.bat"
    bat = ("@echo off\r\n"
           f'cd /d "{APP_DIR}"\r\n'
           f'"{py}" run_batch.py "{recipe_path}" --input "{in_dir}" --output "{out_dir}"{flags} >> "{log}" 2>&1\r\n')
    bat_path = APP_DIR / bat_name
    sched = {"Daily": f"/SC DAILY /ST {when}", "Weekdays (Mon-Fri)": f"/SC WEEKLY /D MON,TUE,WED,THU,FRI /ST {when}",
             "Every hour": "/SC HOURLY"}[freq]
    command = f'schtasks /Create {sched} /TN "Excel Studio - {name}" /TR "\\"{bat_path}\\"" /F'
    hh, mm = (when.split(":") + ["0"])[:2]
    dow = "1-5" if freq.startswith("Weekdays") else "*"
    cron = (f'{int(mm)} {"*" if freq == "Every hour" else int(hh)} * * {dow} cd "{APP_DIR}" && "{py}" run_batch.py '
            f'"{recipe_path}" --input "{in_dir}" --output "{out_dir}"{flags}')
    return {"bat_name": bat_name, "bat": bat, "command": command, "cron": cron}


# ================================================================ settings
SETTINGS_FILE = Path(__file__).with_name("settings.json")


def load_settings():
    try:
        return json.loads(SETTINGS_FILE.read_text(encoding="utf-8"))
    except Exception:
        return {}


def save_settings(data):
    SETTINGS_FILE.write_text(json.dumps(data, indent=2), encoding="utf-8")


def clear_settings():
    try:
        SETTINGS_FILE.unlink()
    except FileNotFoundError:
        pass


def get_api_key():
    import os
    return load_settings().get("api_key") or os.environ.get("ANTHROPIC_API_KEY", "")


def test_api_key(api_key, model="claude-sonnet-5-5"):
    """Returns (ok, message)."""
    try:
        ai_call("Reply with the single word OK.", "ping", api_key, model, max_tokens=10)
        return True, "Connected. Your key works."
    except Exception as e:
        msg = str(e)
        if "401" in msg or "authentication" in msg.lower():
            return False, "The key was rejected. Check that you copied all of it."
        return False, msg[:300]


_FILE_CACHE = {}


def clean_path(p):
    return Path(str(p).strip().strip('"').strip("'")).expanduser()


def read_cached(path, sheet=None, header_row=0):
    """Read a file from disk; re-read only if it changed (so batch runs stay fast)."""
    p = clean_path(path)
    if not p.is_file():
        raise ValueError(f"File not found: {p}")
    key = (str(p), p.stat().st_mtime_ns, p.stat().st_size, sheet, header_row)
    if key not in _FILE_CACHE:
        if len(_FILE_CACHE) >= 8:
            _FILE_CACHE.pop(next(iter(_FILE_CACHE)))
        _FILE_CACHE[key] = read_file(p, 0 if sheet in (None, "") else sheet, header_row)
    return _FILE_CACHE[key]


def store_lookup_file(name, data):
    """Keep a copy of an uploaded lookup file, so a lookup on it can be saved in a recipe."""
    d = RECIPES_DIR / "files"
    d.mkdir(parents=True, exist_ok=True)
    nm = Path(name)
    p = d / f"{_slug(nm.stem)}{nm.suffix.lower()}"
    p.write_bytes(data)
    return str(p)


def run_lookup_spec(left, right, spec):
    """spec = {mode, left_on, right_on, return_cols, options}. mode 'join' or any lookup() mode.
    Returns (result, stats, unmatched_report)."""
    mode = spec.get("mode", "exact")
    lo, ro = spec["left_on"], spec["right_on"]
    ret = spec.get("return_cols") or None
    opt = dict(spec.get("options") or {})
    if mode == "join":
        res, stats = join(left, right, lo, ro, opt.get("how", "left"), ret,
                          opt.get("first_match_only", True), True)
        return res, stats, pd.DataFrame()
    return lookup(left, right, lo, ro, ret, mode, **opt)


# ====================================================== pivot/split/etc
def summarize(df, group_cols, value_cols, how="sum"):
    return df.groupby(group_cols, dropna=False)[value_cols].agg(how).reset_index()


def pivot(df, index, columns, values, how="sum", totals=True):
    index, columns, values = _as_list(index), _as_list(columns), _as_list(values)
    if not index or not values:
        raise ValueError("Pick at least one row field and one value field")
    pt = pd.pivot_table(df, index=index, columns=columns or None, values=values,
                        aggfunc=how, margins=totals, margins_name="Total",
                        fill_value=0, observed=True)
    if isinstance(pt.columns, pd.MultiIndex):
        pt.columns = [" | ".join(map(str, c)) for c in pt.columns]
    pt.columns = [str(c) for c in pt.columns]
    return pt.reset_index()


def safe_name(name, used=None, limit=31):
    n = re.sub(r"[\[\]\:\*\?\/\\]", "_", str(name)).strip("' ") or "Sheet"
    n = n[:limit]
    if used is not None:
        base, i = n, 2
        while n.lower() in used:
            suffix = f"_{i}"
            n, i = base[:limit - len(suffix)] + suffix, i + 1
        used.add(n.lower())
    return n


def split_by(df, col):
    """{value: DataFrame} for every distinct value in `col`."""
    _need(df, [col])
    out = {}
    for k, g in df.groupby(col, dropna=False):
        label = "(blank)" if (not isinstance(k, str) and pd.isna(k)) else str(k)
        out[label] = g.reset_index(drop=True)
    return out


def zip_bytes(files):
    """{filename: bytes} -> zip file bytes."""
    buf = BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in files.items():
            z.writestr(name, data)
    return buf.getvalue()


def split_files(df, col, **writer_kw):
    """{'North.xlsx': bytes, ...} one workbook per value."""
    used, files = set(), {}
    for label, g in split_by(df, col).items():
        fname = safe_name(re.sub(r"[<>\"|]", "_", label), used, limit=100) + ".xlsx"
        files[fname] = to_excel_bytes({label: g}, **writer_kw)
    return files


# ============================================================== compare
def _show(v):
    """Readable text for a cell value (used in the 'changed' report)."""
    if pd.isna(v):
        return ""
    if isinstance(v, pd.Timestamp):
        return v.strftime("%Y-%m-%d") if v == v.normalize() else v.strftime("%Y-%m-%d %H:%M")
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


def compare(old, new, key):
    """Compare two tables by key column(s). Returns (added, removed, changed)."""
    key = _as_list(key)
    _need(old, key)
    _need(new, key)
    old = old.drop_duplicates(subset=key).set_index(key)
    new = new.drop_duplicates(subset=key).set_index(key)
    added = new.loc[new.index.difference(old.index, sort=False)].reset_index()
    removed = old.loc[old.index.difference(new.index, sort=False)].reset_index()
    common = old.index.intersection(new.index, sort=False)
    cols = [c for c in old.columns if c in new.columns]
    o, n = old.loc[common, cols], new.loc[common, cols]
    parts = []
    for c in cols:
        a, b = o[c], n[c]
        diff = ~((a == b).fillna(False).astype(bool) | (a.isna() & b.isna()))
        if diff.any():
            t = pd.DataFrame({"Old value": a[diff], "New value": b[diff]}).reset_index()
            t.insert(len(key), "Column", c)
            parts.append(t)
    changed = (pd.concat(parts, ignore_index=True) if parts
               else pd.DataFrame(columns=key + ["Column", "Old value", "New value"]))
    for c in ("Old value", "New value"):
        changed[c] = changed[c].map(_show)
    return added, removed, changed


# ============================================================= validate
EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")


def validate(df, required=(), numeric=(), email=(), unique=(), ranges=None,
             dates=(), allowed=None, dayfirst=False, outliers=(), outlier_k=1.5):
    """Data-quality check. 'Excel Row' = row number in the Data sheet of the report."""
    df = df.reset_index(drop=True)
    issues = []

    def add(idx, col, problem):
        v = df.at[idx, col]
        issues.append({"Excel Row": idx + 2, "Column": col, "Problem": problem,
                       "Value": "" if pd.isna(v) else v})

    for c in required:
        blank = df[c].isna() | df[c].map(lambda v: isinstance(v, str) and v.strip() == "").astype(bool)
        for i in df.index[blank]:
            add(i, c, "Missing value")
    for c in numeric:
        bad = df[c].notna() & df[c].map(_to_number).isna()
        for i in df.index[bad]:
            add(i, c, "Not a number")
    for c in email:
        bad = df[c].notna() & ~df[c].astype(str).str.strip().str.match(EMAIL_RE)
        for i in df.index[bad]:
            add(i, c, "Invalid email")
    for c in dates:
        if pd.api.types.is_datetime64_any_dtype(df[c]):
            continue
        bad = df[c].notna() & _parse_dates(df[c], dayfirst).isna()
        for i in df.index[bad]:
            add(i, c, "Not a valid date")
    for c in unique:
        dup = df[c].notna() & df.duplicated(subset=c, keep=False)
        for i in df.index[dup]:
            add(i, c, "Duplicate value")
    for c, (lo, hi) in (ranges or {}).items():
        s = df[c].map(_to_number)
        bad = s.notna() & ((s < lo) | (s > hi))
        for i in df.index[bad]:
            add(i, c, f"Outside range {lo:g} to {hi:g}")
    for c, ok in (allowed or {}).items():
        okset = {str(x).strip().lower() for x in ok}
        bad = df[c].notna() & ~_text_of(df[c]).isin(okset)
        for i in df.index[bad]:
            add(i, c, "Not an allowed value")
    for c in outliers:
        s = df[c].map(_to_number)
        q1, q3 = s.quantile(0.25), s.quantile(0.75)
        lo, hi = q1 - outlier_k * (q3 - q1), q3 + outlier_k * (q3 - q1)
        bad = s.notna() & ((s < lo) | (s > hi))
        for i in df.index[bad]:
            add(i, c, f"Unusual value (normal range {lo:,.4g} to {hi:,.4g})")
    return pd.DataFrame(issues, columns=["Excel Row", "Column", "Problem", "Value"])


# ============================================================== writing
def _excel_safe(df):
    df = df.copy()
    df.columns = [str(c) for c in df.columns]
    for c in df.columns:
        if isinstance(df[c].dtype, pd.DatetimeTZDtype):
            df[c] = df[c].dt.tz_localize(None)
    return df


def to_excel_bytes(sheets, highlights=None, log=None, totals=False, charts=None,
                   zebra=False, scales=False):
    """{sheet: DataFrame} -> formatted .xlsx bytes.

    highlights: {sheet: [(row_index, column_name), ...]}  cells painted red
    totals:     add a Total row with live =SUBTOTAL(109, ...) formulas
    charts:     {sheet: 'column'|'bar'|'line'|'pie'}  chart from first column + numeric columns
    log:        list of text lines -> extra 'Log' sheet
    zebra:      light banded rows      scales: green colour scale on number columns
    """
    from xlsxwriter.utility import xl_col_to_name
    buf = BytesIO()
    used = set()
    with pd.ExcelWriter(buf, engine="xlsxwriter", datetime_format="yyyy-mm-dd",
                        engine_kwargs={"options": {"strings_to_formulas": False,
                                                   "strings_to_urls": False}}) as xw:
        wb = xw.book
        head = wb.add_format({"bold": True, "font_color": "white", "bg_color": "#1F4E78",
                              "border": 1, "font_name": "Arial", "text_wrap": True,
                              "valign": "vcenter"})
        red = wb.add_format({"bg_color": "#FFC7CE", "font_color": "#9C0006"})
        red_date = wb.add_format({"bg_color": "#FFC7CE", "font_color": "#9C0006",
                                  "num_format": "yyyy-mm-dd"})
        f_int = wb.add_format({"num_format": "#,##0"})
        f_num = wb.add_format({"num_format": "#,##0.00"})
        tot_int = wb.add_format({"bold": True, "top": 1, "num_format": "#,##0"})
        tot_num = wb.add_format({"bold": True, "top": 1, "num_format": "#,##0.00"})
        tot_txt = wb.add_format({"bold": True, "top": 1})

        for raw, df in sheets.items():
            name = safe_name(raw, used)
            df = _excel_safe(df)
            df.to_excel(xw, sheet_name=name, index=False)
            ws = xw.sheets[name]
            nrows, ncols = len(df), len(df.columns)
            numeric_idx = []
            for j, col in enumerate(df.columns):
                ws.write(0, j, col, head)
                s = df[col]
                width = max([len(col)] + [len(str(v)) for v in s.head(300)]) + 2
                fmt = None
                if pd.api.types.is_numeric_dtype(s) and not pd.api.types.is_bool_dtype(s):
                    numeric_idx.append(j)
                    whole = bool((s.dropna() % 1 == 0).all()) and not s.dropna().empty
                    fmt = f_int if whole else f_num
                ws.set_column(j, j, min(max(width, 8), 50), fmt)
            ws.freeze_panes(1, 0)
            if ncols:
                ws.autofilter(0, 0, max(nrows, 1), ncols - 1)

            for (r, col) in (highlights or {}).get(raw, []):
                j = list(df.columns).index(col)
                v = df.iat[r, j]
                if pd.isna(v):
                    ws.write_blank(r + 1, j, None, red)
                elif isinstance(v, pd.Timestamp):
                    ws.write_datetime(r + 1, j, v.to_pydatetime(), red_date)
                else:
                    ws.write(r + 1, j, v, red)

            if totals and nrows and numeric_idx:
                tr = nrows + 1
                label_col = next((j for j in range(ncols) if j not in numeric_idx), None)
                if label_col is not None:
                    ws.write(tr, label_col, "Total", tot_txt)
                for j in numeric_idx:
                    s = df.iloc[:, j]
                    whole = bool((s.dropna() % 1 == 0).all())
                    c = xl_col_to_name(j)
                    ws.write_formula(tr, j, f"=SUBTOTAL(109,{c}2:{c}{nrows + 1})",
                                     tot_int if whole else tot_num, float(s.sum()))

            if nrows and zebra:
                ws.conditional_format(1, 0, nrows, ncols - 1, {
                    "type": "formula", "criteria": "=MOD(ROW(),2)=0",
                    "format": wb.add_format({"bg_color": "#F1F6F3"})})
            if nrows and scales:
                for j in numeric_idx:
                    ws.conditional_format(1, j, nrows, j, {"type": "2_color_scale",
                                                           "min_color": "#FFFFFF", "max_color": "#7CC49A"})

            ctype = (charts or {}).get(raw)
            if ctype and nrows and numeric_idx:
                n = nrows
                if str(df.iloc[-1, 0]) == "Total":
                    n -= 1
                n = min(n, 40)
                cols_ = [j for j in numeric_idx if j > 0 and not df.columns[j].endswith("Total")]
                if n and cols_:
                    ch = wb.add_chart({"type": ctype})
                    for j in cols_[: (1 if ctype == "pie" else 8)]:
                        ch.add_series({"name": [name, 0, j], "categories": [name, 1, 0, n, 0],
                                       "values": [name, 1, j, n, j]})
                    ch.set_title({"name": str(raw)})
                    ch.set_size({"width": 720, "height": 400})
                    ws.insert_chart(1, ncols + 1, ch)

        if log:
            pd.DataFrame({"Log": log}).to_excel(xw, sheet_name="Log", index=False)
            xw.sheets["Log"].set_column(0, 0, 90)
    return buf.getvalue()


# ================================================================ email
def send_email(host, port, user, password, to, subject, body, attachments=None):
    """Send an email via SMTP. attachments = {filename: bytes}."""
    msg = EmailMessage()
    msg["Subject"], msg["From"] = subject, user
    msg["To"] = ", ".join(x.strip() for x in re.split(r"[;,]", to) if x.strip())
    msg.set_content(body or "")
    for fname, data in (attachments or {}).items():
        msg.add_attachment(data, maintype="application",
                           subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                           if fname.endswith(".xlsx") else "octet-stream", filename=fname)
    port = int(port)
    if port == 465:
        with smtplib.SMTP_SSL(host, port, timeout=30) as s:
            s.login(user, password)
            s.send_message(msg)
    else:
        with smtplib.SMTP(host, port, timeout=30) as s:
            s.starttls()
            s.login(user, password)
            s.send_message(msg)


# ==================================================================== AI
AI_SYSTEM = """You write short pandas code that transforms a DataFrame.
Rules:
- The input DataFrame is named df. Put the final DataFrame in a variable named result.
- Use only pandas (pd), numpy (np) and re. Do NOT write import statements.
- No file, network or system access. No print statements.
- Use the exact column names provided. Handle missing values safely.
- Keep all original columns unless the user asks otherwise.
- Reply with ONLY one ```python code block, no explanation."""

_BLOCKED = [r"\bimport\b", r"__", r"\bopen\s*\(", r"(?<!\.)\bexec\s*\(", r"(?<!\.)\beval\s*\(",
            r"\bcompile\s*\(", r"\bglobals\b", r"\blocals\b", r"\bgetattr\b", r"\bsetattr\b",
            r"\bdelattr\b", r"\bos\.", r"\bsys\.", r"subprocess", r"\bsocket\b", r"\brequests\b",
            r"\bpd\.read_\w+", r"\binput\s*\(",
            r"\.to_(csv|excel|pickle|json|parquet|html|sql|clipboard|feather|hdf|stata|xml|latex|markdown|orc)\b"]
_SAFE_BUILTINS = {n: getattr(builtins, n) for n in (
    "len range min max sum sorted str int float round abs enumerate zip list dict set tuple "
    "bool any all isinstance map filter reversed slice Exception ValueError KeyError "
    "TypeError IndexError").split()}
_SAFE_BUILTINS["print"] = lambda *a, **k: None


def check_code(code):
    """Return a list of problems (empty = looks OK). A basic guard, not a true sandbox."""
    return [f"Blocked pattern: {p}" for p in _BLOCKED if re.search(p, code)]


def extract_code(text):
    m = re.search(r"```(?:python)?\s*\n(.*?)```", text, re.S)
    return (m.group(1) if m else text).strip()


def run_ai_code(code, df):
    problems = check_code(code)
    if problems:
        raise ValueError("Code not allowed: " + "; ".join(problems))
    ns = {"__builtins__": _SAFE_BUILTINS, "pd": pd, "np": np, "re": re, "df": df.copy()}
    exec(code, ns)
    res = ns.get("result")
    if isinstance(res, pd.Series):
        res = res.to_frame()
    if not isinstance(res, pd.DataFrame):
        raise ValueError("The code must create a DataFrame named 'result'")
    return res.reset_index(drop=True)


def ai_call(system, user, api_key, model="claude-sonnet-5-5", max_tokens=2000):
    try:
        import anthropic
    except ImportError:
        raise RuntimeError("The AI features need one extra library. Run:  python -m pip install anthropic")
    client = anthropic.Anthropic(api_key=api_key)
    resp = client.messages.create(model=model, max_tokens=max_tokens, system=system,
                                  messages=[{"role": "user", "content": user}])
    return "".join(b.text for b in resp.content if getattr(b, "type", "") == "text")


def describe_for_ai(df, send_samples=False):
    lines = [f"Rows: {len(df)}", "Columns:"]
    lines += [f"- {c} ({kind_of(df[c])})" for c in df.columns]
    if send_samples:
        lines += ["First 5 rows (CSV):", df.head(5).to_csv(index=False)]
    return "\n".join(lines)


def ai_generate_code(request, df, api_key, model="claude-sonnet-5-5", send_samples=False):
    user = f"{describe_for_ai(df, send_samples)}\n\nTask: {request}"
    return extract_code(ai_call(AI_SYSTEM, user, api_key, model))


def ai_suggest_cleaning(df, api_key, model="claude-sonnet-5-5", send_samples=False):
    system = ("You are a data-cleaning advisor for Excel users. Given a table profile, list the "
              "most likely data-quality problems and concrete fixes, as a short numbered list.")
    user = describe_for_ai(df, send_samples) + "\n\nProfile:\n" + profile(df).to_csv(index=False)
    return ai_call(system, user, api_key, model, max_tokens=1200)


# ========================================================== demo data
def sample_data():
    import random
    rnd = random.Random(7)
    names = ["Muhammad Ali", "Mohammad Ali", "Sara Khan", "ahmed raza", "Ahmed  Raza", "Bilal Hussain",
             "Ayesha Noor", "Usman Tariq", "Fatima Zahra", "Hassan Javed"]
    cities = ["Faisalabad", "Lahore", "Karachi", "Islamabad", "faisalabad ", "LAHORE"]
    rows = []
    for i in range(1, 61):
        n = rnd.choice(names)
        rows.append({
            "Order ID": f"ORD{1000 + i}",
            "Customer": ("  " + n) if i % 7 == 0 else n,
            "City": rnd.choice(cities),
            "Order Date": f"{rnd.randint(1, 28):02d}/{rnd.randint(1, 12):02d}/2026",
            "Qty": f"{rnd.randint(1, 9)}" if i % 11 else "1,000",
            "Price": f"Rs. {rnd.randint(5, 90) * 100:,}",
            "Email": f"user{i}@example.com" if i % 9 else "not-an-email",
            "Status": rnd.choice(["Paid", "Pending", "paid", "PENDING"]),
        })
    df = pd.DataFrame(rows)
    df.loc[5, ["Customer", "City"]] = np.nan
    df.loc[20, "Qty"] = np.nan
    df = pd.concat([df, df.iloc[[2, 8]], pd.DataFrame([{}] * 2)], ignore_index=True)
    return df