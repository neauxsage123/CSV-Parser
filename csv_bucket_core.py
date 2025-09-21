#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
csv_bucket_core.py
Core parsing / CSV reading / numeric cleaning / summary mask utilities
Used by csv_bucket_app.py

NEW:
 - sum_columns_in_csv(...) now returns (col_sums, col_counts, col_notes)
 - process_file_for_columns(...) returns (meta_dict, col_sums, col_counts, col_notes)
"""
import os
import re
import csv
import math
from collections import Counter, defaultdict

# ---- Buckets ---------------------------------------------------------------
BUCKETS = [
    ("Under 500", None, 499),
    ("500-749", 500, 749),
    ("750-999", 750, 999),
    ("1000-1499", 1000, 1499),
    ("1500-1999", 1500, 1999),
    ("2000-2499", 2000, 2499),
    ("2500-2999", 2500, 2999),
    ("3000-3999", 3000, 3999),
    ("4000+", 4000, None),
]
BUCKET_LABELS = [b[0] for b in BUCKETS]
BUCKET_INDEX = {label: idx for idx, (label, _, _) in enumerate(BUCKETS)}
BUCKET_SHORT = {
    "Under 500": "<500",
    "500-749": "500",
    "750-999": "750",
    "1000-1499": "1000",
    "1500-1999": "1500",
    "2000-2499": "2000",
    "2500-2999": "2500",
    "3000-3999": "3000",
    "4000+": "4000+",
}

# ---- Regexes ---------------------------------------------------------------
# Accept multiple possible file-prefixes (add more e.g. 'sf', 'sql', etc.)
PREFIXES = ["sql", "sf"]  # Add others if needed
_PREFIX_RE = r"(?:{})".format("|".join(re.escape(p) for p in PREFIXES))

# Year range right after prefix (various separators)
YEAR_RANGE_RE = re.compile(
    rf'^\s*{_PREFIX_RE}[_\-\s]*(\d{{2,4}})\s*[_\-\s]*(?:to|_|\-|\s)\s*(\d{{2,4}})',
    re.IGNORECASE
)
YEAR_CONCAT_RE = re.compile(
    rf'^\s*{_PREFIX_RE}[_\-\s]*(\d{{2,4}})[_\-\s]*(\d{{2,4}})',
    re.IGNORECASE
)

PREFIX_ONLY_RE = re.compile(rf'^\s*{_PREFIX_RE}[_\-\s]*', re.IGNORECASE)

RANGE_PAT = re.compile(r'(?<!\d)(\d{3,4})\s*[-_]\s*(\d{3,4})(?!\d)')
UNDER_PAT = re.compile(r'under[_\-\s]*500|u500', re.IGNORECASE)


# ---- Numeric cleaning -----------------------------------------------------
def numeric_clean(s):
    if s is None:
        return None
    if isinstance(s, (int, float)):
        try:
            f = float(s)
            return f if math.isfinite(f) else None
        except Exception:
            return None
    ss = str(s).strip()
    if not ss:
        return None
    ss = ss.replace("$", "").replace(",", "").replace("\u200b", "").replace("\xa0", "")
    if ss.endswith("%"):
        try:
            f = float(ss[:-1])
            return f if math.isfinite(f) else None
        except Exception:
            return None
    try:
        f = float(ss)
        return f if math.isfinite(f) else None
    except Exception:
        return None


def within_bucket(value, bucket):
    label, lo, hi = bucket
    if isinstance(value, tuple):
        start, end = value
        if start is None or end is None:
            return False
        if lo is None and hi is not None:
            return end <= hi
        if lo is not None and hi is None:
            return start >= lo
        if lo is not None and hi is not None:
            return start >= lo and end <= hi
        return False
    if value is None:
        return False
    if lo is None and hi is not None:
        return value <= hi
    if lo is not None and hi is None:
        return value >= lo
    if lo is not None and hi is not None:
        return lo <= value <= hi
    return False


# ---- Helper to strip leading prefix + optional year-range -----------------
def _strip_prefix_and_year(name):
    """
    Remove leading prefix (sql, sf, etc.) and any immediate year-range tokens
    so downstream CZ / bucket detection isn't confused by them.
    """
    if not name:
        return name
    m = YEAR_RANGE_RE.search(name)
    if m:
        start, end = m.span()
        return name[end:].lstrip('_- ').strip()
    m2 = YEAR_CONCAT_RE.search(name)
    if m2:
        start, end = m2.span()
        return name[end:].lstrip('_- ').strip()
    m3 = PREFIX_ONLY_RE.search(name)
    if m3:
        start, end = m3.span()
        return name[end:].lstrip('_- ').strip()
    return name


# ---- Filename parsing -----------------------------------------------------
def _expand_yy(y):
    y = int(y)
    if y < 100:
        return 2000 + y if y <= 49 else 1900 + y
    return y


def parse_year_range_from_filename(fname):
    base = os.path.basename(fname)
    name = os.path.splitext(base)[0]
    m = YEAR_RANGE_RE.search(name)
    if m:
        a, b = _expand_yy(m.group(1)), _expand_yy(m.group(2))
        lo, hi = sorted((a, b))
        return f"{lo}-{hi}"
    m2 = YEAR_CONCAT_RE.search(name)
    if m2:
        a, b = _expand_yy(m2.group(1)), _expand_yy(m2.group(2))
        lo, hi = sorted((a, b))
        return f"{lo}-{hi}"
    m3 = re.search(r'(\d{4})\s*[-_]\s*(\d{4})', name)
    if m3:
        a, b = int(m3.group(1)), int(m3.group(2))
        lo, hi = sorted((a, b))
        return f"{lo}-{hi}"
    m4 = re.search(r'(\d{2})\s*[_-]\s*(\d{2})', name)
    if m4:
        a, b = _expand_yy(m4.group(1)), _expand_yy(m4.group(2))
        lo, hi = sorted((a, b))
        return f"{lo}-{hi}"
    return None


def parse_cz_from_filename(fname):
    base = os.path.basename(fname)
    name = os.path.splitext(base)[0]
    s = _strip_prefix_and_year(name)
    m = re.search(r'cz\s*([0-9]{1,2})', s, flags=re.IGNORECASE)
    if m:
        return f"CZ{int(m.group(1))}"
    return None


def parse_bucket_from_filename(fname):
    base = os.path.basename(fname)
    name = os.path.splitext(base)[0].lower()
    name = _strip_prefix_and_year(name).lower()

    for m in RANGE_PAT.finditer(name):
        try:
            a = int(m.group(1)); b = int(m.group(2))
            start, end = min(a, b), max(a, b)
            rng = (start, end)
            for label, lo, hi in BUCKETS:
                if within_bucket(rng, (label, lo, hi)):
                    return label
            for label, lo, hi in BUCKETS:
                if within_bucket(start, (label, lo, hi)):
                    return label
        except Exception:
            pass

    for _m in re.finditer(r'(?<!\d)(4000)(?:\+)?(?!\d)', name):
        return "4000+"
    for m in re.finditer(r'(?<!\d)(\d{4})(?!\d)', name):
        n = int(m.group(1))
        if n >= 4000:
            return "4000+"

    if UNDER_PAT.search(name):
        return "Under 500"

    tokens = re.split(r'[^0-9]+', name)
    nums = [int(t) for t in tokens if t.isdigit()]
    for n in nums:
        for label, lo, hi in BUCKETS:
            if within_bucket(n, (label, lo, hi)):
                return label

    return None


# ---- File discovery & CSV summation --------------------------------------
def find_csv_files(root_dirs, recursive=True):
    seen = set()
    for rd in root_dirs:
        if not rd:
            continue
        rd = os.path.abspath(rd)
        if not os.path.isdir(rd):
            continue
        if recursive:
            for base, _dirs, files in os.walk(rd):
                for fn in files:
                    if fn.lower().endswith(".csv"):
                        full = os.path.join(base, fn)
                        if full not in seen:
                            seen.add(full)
                            yield full
        else:
            for fn in os.listdir(rd):
                if fn.lower().endswith(".csv"):
                    full = os.path.join(rd, fn)
                    if os.path.isfile(full) and full not in seen:
                        seen.add(full)
                        yield full


def sum_columns_in_csv(filepath, requested_columns, treat_as_indices=False, case_insensitive=True, have_pandas=False):
    """
    requested_columns: list of ints (1-based indices) or strings (column names)
    Returns (col_sums: dict(column_name -> float), col_counts: dict(column_name -> int), col_notes: dict(display_key -> note_str))
    """
    col_sums = {}
    col_counts = {}
    col_notes = {}
    try:
        if have_pandas:
            import pandas as pd
            df = pd.read_csv(filepath, low_memory=False)
            headers = list(df.columns)
            header_map = {h.lower().strip(): h for h in headers} if case_insensitive else {h: h for h in headers}
            for req in requested_columns:
                display = str(req)
                if treat_as_indices:
                    if isinstance(req, int):
                        idx = req - 1
                        if 0 <= idx < len(headers):
                            col = headers[idx]
                            vals = df[col].apply(numeric_clean)
                            col_sums[col] = float(vals.dropna().sum())
                            col_counts[col] = int(vals.dropna().shape[0])
                        else:
                            col_notes[display] = f"Index {req} out of range (has {len(headers)} columns)."
                    else:
                        col_notes[display] = f"'{req}' ignored (indices-only mode)."
                else:
                    if isinstance(req, int):
                        idx = req - 1
                        if 0 <= idx < len(headers):
                            col = headers[idx]
                            vals = df[col].apply(numeric_clean)
                            col_sums[col] = float(vals.dropna().sum())
                            col_counts[col] = int(vals.dropna().shape[0])
                        else:
                            col_notes[display] = f"Index {req} out of range (has {len(headers)} columns)."
                    else:
                        key = req.lower().strip() if case_insensitive else req
                        if key in header_map:
                            col = header_map[key]
                            vals = df[col].apply(numeric_clean)
                            col_sums[col] = float(vals.dropna().sum())
                            col_counts[col] = int(vals.dropna().shape[0])
                        else:
                            trimmed_map = {h.strip(): h for h in headers}
                            if req.strip() in trimmed_map:
                                col = trimmed_map[req.strip()]
                                vals = df[col].apply(numeric_clean)
                                col_sums[col] = float(vals.dropna().sum())
                                col_counts[col] = int(vals.dropna().shape[0])
                            else:
                                col_notes[display] = f"Column '{req}' not found."
        else:
            with open(filepath, "r", newline="", encoding="utf-8", errors="replace") as f:
                reader = csv.reader(f)
                rows = list(reader)
            if not rows:
                for req in requested_columns:
                    col_notes[str(req)] = "Empty file."
                return col_sums, col_counts, col_notes
            headers = rows[0]
            data = rows[1:]
            header_map = {h.lower().strip(): i for i, h in enumerate(headers)} if case_insensitive else {h: i for i, h in enumerate(headers)}
            for req in requested_columns:
                display = str(req)
                if treat_as_indices:
                    if isinstance(req, int):
                        idx = req - 1
                        if 0 <= idx < len(headers):
                            s = 0.0
                            cnt = 0
                            for r in data:
                                if idx < len(r):
                                    v = numeric_clean(r[idx])
                                    if v is not None:
                                        s += v
                                        cnt += 1
                            col_sums[headers[idx]] = float(s)
                            col_counts[headers[idx]] = int(cnt)
                        else:
                            col_notes[display] = f"Index {req} out of range (has {len(headers)} columns)."
                    else:
                        col_notes[display] = f"'{req}' ignored (indices-only mode)."
                else:
                    if isinstance(req, int):
                        idx = req - 1
                        if 0 <= idx < len(headers):
                            s = 0.0
                            cnt = 0
                            for r in data:
                                if idx < len(r):
                                    v = numeric_clean(r[idx])
                                    if v is not None:
                                        s += v
                                        cnt += 1
                            col_sums[headers[idx]] = float(s)
                            col_counts[headers[idx]] = int(cnt)
                        else:
                            col_notes[display] = f"Index {req} out of range (has {len(headers)} columns)."
                    else:
                        key = req.lower().strip() if case_insensitive else req
                        if key in header_map:
                            idx = header_map[key]
                            s = 0.0
                            cnt = 0
                            for r in data:
                                if idx < len(r):
                                    v = numeric_clean(r[idx])
                                    if v is not None:
                                        s += v
                                        cnt += 1
                            col_sums[headers[idx]] = float(s)
                            col_counts[headers[idx]] = int(cnt)
                        else:
                            trimmed_map = {h.strip(): i for i, h in enumerate(headers)}
                            if req.strip() in trimmed_map:
                                idx = trimmed_map[req.strip()]
                                s = 0.0
                                cnt = 0
                                for r in data:
                                    if idx < len(r):
                                        v = numeric_clean(r[idx])
                                        if v is not None:
                                            s += v
                                            cnt += 1
                                col_sums[headers[idx]] = float(s)
                                col_counts[headers[idx]] = int(cnt)
                            else:
                                col_notes[display] = f"Column '{req}' not found."
        return col_sums, col_counts, col_notes
    except Exception as e:
        err = f"Error reading '{os.path.basename(filepath)}': {e}"
        for req in requested_columns:
            col_notes[str(req)] = err
        return col_sums, col_counts, col_notes


# ---- Summary masks --------------------------------------------------------
def compute_duplicate_mask(data, round_places=6, ignore_zero=True):
    """
    data: list of rows (per cz) where each row is list of floats per bucket
    Returns (mask, total_pairs, repeated_values_map)
    """
    flat = []
    pos = []
    for r, row in enumerate(data):
        for c, v in enumerate(row):
            vv = 0.0 if v is None else float(v)
            if ignore_zero and abs(vv) < 1e-12:
                continue
            key = round(vv, round_places)
            flat.append(key)
            pos.append((r, c, key))
    counts = Counter(flat)
    mask = [[0]*len(data[0]) for _ in range(len(data))] if data else []
    repeated_values_map = defaultdict(list)
    total_pairs = 0
    for val, cnt in counts.items():
        if cnt > 1:
            total_pairs += cnt*(cnt-1)//2
    for r, c, key in pos:
        if counts.get(key, 0) > 1:
            mask[r][c] = 1
            repeated_values_map[key].append((r, c))
    return mask, total_pairs, dict(repeated_values_map)


def compute_decrease_mask(data):
    if not data:
        return [], 0
    R = len(data)
    C = len(data[0])
    mask = [[0]*C for _ in range(R)]
    total = 0
    for r in range(R):
        for c in range(1, C):
            v = float(data[r][c])
            prev = float(data[r][c-1])
            if v < prev:
                mask[r][c] = 1
                total += 1
    return mask, total


# ---- Worker-safe wrapper ---------------------------------------------------
def process_file_for_columns(filepath, requested_columns, treat_as_indices=False, case_insensitive=True, have_pandas=False):
    """
    Worker-safe function called by ProcessPoolExecutor.
    Returns (meta_dict, col_sums, col_counts, col_notes)
      meta_dict: {
         filename, filepath, cz, bucket_label, year, unmatched(bool), error(optional)
      }
    """
    meta = {
        "filename": os.path.basename(filepath),
        "filepath": filepath,
        "cz": None,
        "bucket_label": None,
        "year": None,
        "unmatched": False
    }
    try:
        cz = parse_cz_from_filename(filepath)
        bucket_label = parse_bucket_from_filename(filepath)
        year = parse_year_range_from_filename(filepath)
        meta["cz"] = cz
        meta["bucket_label"] = bucket_label
        meta["year"] = year
        if cz is None or bucket_label is None:
            meta["unmatched"] = True
            # Still attempt to read to produce notes (keeps behavior consistent)
            col_sums, col_counts, col_notes = sum_columns_in_csv(
                filepath, requested_columns,
                treat_as_indices=treat_as_indices,
                case_insensitive=case_insensitive,
                have_pandas=have_pandas
            )
            return meta, col_sums, col_counts, col_notes

        col_sums, col_counts, col_notes = sum_columns_in_csv(
            filepath, requested_columns,
            treat_as_indices=treat_as_indices,
            case_insensitive=case_insensitive,
            have_pandas=have_pandas
        )
        return meta, col_sums, col_counts, col_notes

    except Exception as e:
        meta["unmatched"] = True
        meta["error"] = str(e)
        return meta, {}, {}, {"*": f"Worker error: {e}"}
