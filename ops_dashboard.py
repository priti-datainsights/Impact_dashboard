# -*- coding: utf-8 -*-
"""
ops_dashboard.py
================
Operations & Impact Command Center  —  eVidyaloka VRM
Data source: auto-detected monthly workbooks for VRM, DRM, Topic & SubTopic,
and Baseline assessments from the application directory.
"""

from __future__ import annotations

from typing import Optional
import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import os
import re
from datetime import datetime

# ─────────────────────────────────────────────────────────────────────────────
# CONFIG
# ─────────────────────────────────────────────────────────────────────────────
DATA_DIR = os.path.dirname(os.path.abspath(__file__))

# Matches VRM_April_2026.xlsx, DRM_May_2026.xlsx, VRM__May__2026.xlsx, etc.
MONTH_FILE_RE = re.compile(r"^(VRM|DRM)_+([A-Za-z]+)_+(\d{4})\s*\.xlsx$", re.IGNORECASE)

# Matches all Topic workbook naming variations in the repository
TOPIC_FILE_RE = re.compile(
    r"^Topics?.*?(January|February|March|April|May|June|July|August|September|October|November|December|"
    r"Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)[_\-\s]*(\d{2}|\d{4})\s*\.xlsx$",
    re.IGNORECASE,
)

# Matches pure Baseline workbooks in DATA_DIR (e.g., BL-Data-1Jun-26Oct26.xlsx, BL_July_2026.xlsx)
BASELINE_ONLY_FILE_RE = re.compile(r"^(BL|Baseline)([_\-\s\.]|$)", re.IGNORECASE)
ENDLINE_COMBINED_RE   = re.compile(r"(^|[_\-\s])(EL|Endline)([_\-\s\.]|$)", re.IGNORECASE)

SHEET_ACTIVE  = "Active VT"
SHEET_DROPPED = "Dropped VT"
SHEET_NEW_REG = "Newly Registered VT "   # trailing space is in the file


def _canonical_month_name(month_name: str) -> str:
    """Normalize 'Jul', 'Sept', or 'JULY' to full month title ('July', 'September')."""
    cleaned = month_name.strip()
    if cleaned.lower() == "sept":
        return "September"
    for fmt in ("%B", "%b"):
        try:
            return datetime.strptime(cleaned, fmt).strftime("%B")
        except ValueError:
            continue
    return cleaned.title()


def _canonical_year(year_str: str) -> str:
    """Normalize 2-digit years ('26') to 4-digit years ('2026')."""
    y = year_str.strip()
    if len(y) == 2 and y.isdigit():
        return f"20{y}"
    return y


def _month_sort_key(month_name: str) -> int:
    """Map a month name ('April', 'Apr', ...) to its calendar number (1-12)."""
    cleaned = month_name.strip()
    if cleaned.lower() == "sept":
        return 9
    for fmt in ("%B", "%b"):
        try:
            return datetime.strptime(cleaned, fmt).month
        except ValueError:
            continue
    return 0


def discover_monthly_files(data_dir: str) -> dict:
    """
    Scan `data_dir` for monthly VRM, DRM, and Topic workbooks and group them
    by reporting month ('Month Year').
    """
    months: dict[str, dict] = {}
    try:
        filenames = os.listdir(data_dir)
    except OSError:
        filenames = []

    for fname in filenames:
        if fname.startswith("~$"):
            continue

        match = MONTH_FILE_RE.match(fname)
        if match:
            kind = match.group(1).upper()
            month_name = _canonical_month_name(match.group(2))
            year = _canonical_year(match.group(3))
            label = f"{month_name} {year}"
            entry = months.setdefault(label, {"vrm": None, "drm": None, "topic": None})
            entry["vrm" if kind == "VRM" else "drm"] = os.path.join(data_dir, fname)
            continue

        t_match = TOPIC_FILE_RE.match(fname)
        if t_match:
            month_name = _canonical_month_name(t_match.group(1))
            year = _canonical_year(t_match.group(2))
            label = f"{month_name} {year}"
            entry = months.setdefault(label, {"vrm": None, "drm": None, "topic": None})
            entry["topic"] = os.path.join(data_dir, fname)

    months = {
        label: paths
        for label, paths in months.items()
        if paths["vrm"] or paths["drm"] or paths["topic"]
    }

    def _sort_key(label: str):
        month_name, year = label.rsplit(" ", 1)
        return (int(year), _month_sort_key(month_name))

    return dict(sorted(months.items(), key=lambda kv: _sort_key(kv[0])))


def discover_baseline_files(data_dir: str) -> dict[str, str]:
    """Return {filename: full_path} for Baseline-only Excel workbooks in `data_dir`."""
    try:
        filenames = os.listdir(data_dir)
    except OSError:
        return {}

    found = {}
    for fname in sorted(filenames):
        if fname.startswith("~$"):
            continue
        if not fname.lower().endswith((".xlsx", ".xls")):
            continue
        if BASELINE_ONLY_FILE_RE.search(fname) and not ENDLINE_COMBINED_RE.search(fname):
            found[fname] = os.path.join(data_dir, fname)
    return found


OPS_WORKBOOK_RE = re.compile(
    r"(^|[_\-\s\.])(drm|vrm|topic(?:s|[\s_\-]*sub[\s_\-]*topic)?|sub[\s_\-]*topic)([_\-\s\.]|$)",
    re.IGNORECASE,
)


def is_ops_workbook(filename: str) -> bool:
    """Return True if `filename` is a VRM, DRM, or Topic/SubTopic workbook."""
    stem = os.path.splitext(os.path.basename(str(filename)))[0]
    return bool(
        MONTH_FILE_RE.match(filename)
        or TOPIC_FILE_RE.match(filename)
        or OPS_WORKBOOK_RE.search(stem)
    )


def discover_excel_files(data_dir: str, exclude_vrm_drm: bool = True) -> list[str]:
    """Return sorted list of Impact Analytics .xlsx/.xls filenames in `data_dir`."""
    try:
        filenames = os.listdir(data_dir)
    except OSError:
        return []

    results = []
    for fname in filenames:
        if fname.startswith("~$"):
            continue
        if not fname.lower().endswith((".xlsx", ".xls")):
            continue
        if exclude_vrm_drm and is_ops_workbook(fname):
            continue
        results.append(fname)
    return sorted(results)


# ─────────────────────────────────────────────────────────────────────────────
# QUARTERLY & HALF-YEARLY REPORTING HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def get_quarter_label(month_num: int, year: int) -> str:
    if month_num in (4, 5, 6):
        return f"Q1 {year} (Apr–Jun)"
    elif month_num in (7, 8, 9):
        return f"Q2 {year} (Jul–Sep)"
    elif month_num in (10, 11, 12):
        return f"Q3 {year} (Oct–Dec)"
    else:
        return f"Q4 {year - 1}-{year} (Jan–Mar)"


def discover_quarterly_files(data_dir: str) -> dict:
    monthly = discover_monthly_files(data_dir)
    quarters = {}

    for label, paths in monthly.items():
        month_name, year = label.rsplit(" ", 1)
        month_num = _month_sort_key(month_name)
        year = int(year)

        if month_num == 0:
            continue

        quarter = get_quarter_label(month_num, year)
        quarters.setdefault(quarter, []).append({
            "label": label,
            "month": month_num,
            "year": year,
            "vrm": paths["vrm"],
            "drm": paths["drm"],
            "topic": paths["topic"],
        })

    for quarter in quarters:
        quarters[quarter] = sorted(quarters[quarter], key=lambda x: (x["year"], x["month"]))

    return quarters


def get_half_yearly_label(month_num: int, year: int) -> str:
    if month_num in (4, 5, 6, 7, 8, 9):
        return f"H1 {year} (Apr–Sep)"
    else:
        fy_year = year if month_num in (10, 11, 12) else year - 1
        return f"H2 {fy_year}-{fy_year + 1} (Oct–Mar)"


def discover_half_yearly_files(data_dir: str) -> dict:
    monthly = discover_monthly_files(data_dir)
    half_years = {}

    for label, paths in monthly.items():
        month_name, year = label.rsplit(" ", 1)
        month_num = _month_sort_key(month_name)
        year = int(year)

        if month_num == 0:
            continue

        hy_label = get_half_yearly_label(month_num, year)
        half_years.setdefault(hy_label, []).append({
            "label": label,
            "month": month_num,
            "year": year,
            "vrm": paths["vrm"],
            "drm": paths["drm"],
            "topic": paths["topic"],
        })

    for hy in half_years:
        half_years[hy] = sorted(half_years[hy], key=lambda x: (x["year"], x["month"]))

    return half_years


# ─────────────────────────────────────────────────────────────────────────────
# TOPIC & GENERIC COLUMN NORMALIZATION / DONOR BACKFILL HELPERS
# ─────────────────────────────────────────────────────────────────────────────

_NULL_TEXT_TOKENS = {"", "nan", "none", "null", "n/a", "na"}


def _norm_header_text(s: str) -> str:
    """Normalize a column header or sheet name for alias matching."""
    cleaned = re.sub(r"\(s\)", "", str(s).strip().lower())
    cleaned = re.sub(r"[^a-z0-9\s]+", " ", cleaned)
    return " ".join(cleaned.split())


def _blank_to_na(series: pd.Series) -> pd.Series:
    """Strip string series and convert blank/'nan'/'none'/'n/a' tokens to None."""
    if pd.api.types.is_numeric_dtype(series) or pd.api.types.is_datetime64_any_dtype(series):
        return series
    is_na = series.isna()
    text = series.astype(str).str.strip()
    bad = is_na | text.str.lower().isin(_NULL_TEXT_TOKENS)
    return text.where(~bad, other=None)


def _clean_series_values(series: pd.Series) -> pd.Series:
    """Return a clean Series of non-empty stripped strings (drops blanks & null tokens)."""
    if series is None or series.empty:
        return pd.Series(dtype="object")
    cleaned = series.dropna().astype(str).str.strip()
    return cleaned[~cleaned.str.lower().isin(_NULL_TEXT_TOKENS)]


def _dedupe_coalesce_columns(df_s: pd.DataFrame) -> pd.DataFrame:
    """Deduplicate identical column labels by coalescing values left to right."""
    if df_s.empty or not df_s.columns.duplicated().any():
        return df_s
    keep_cols: dict[str, pd.Series] = {}
    for idx, col in enumerate(df_s.columns):
        s = _blank_to_na(df_s.iloc[:, idx])
        if col not in keep_cols:
            keep_cols[col] = s.copy()
        else:
            keep_cols[col] = keep_cols[col].combine_first(s)
    return pd.DataFrame(keep_cols, index=df_s.index)


def _pick_col_fuzzy(
    frame: pd.DataFrame,
    candidates: tuple[str, ...],
    exclude: tuple[str, ...] = (),
):
    """
    Find the best matching column name in `frame`.
    Exact normalized matches take priority; substring fallback respects `exclude`
    so e.g. 'topic' never falsely matches 'subtopic'.
    """
    if frame is None or frame.empty:
        return None
    norm_map = {
        re.sub(r"[^a-z0-9]+", "", str(c).lower()): c
        for c in frame.columns
    }
    excl_keys = tuple(re.sub(r"[^a-z0-9]+", "", e.lower()) for e in exclude)
    for cand in candidates:
        key = re.sub(r"[^a-z0-9]+", "", cand.lower())
        if key in norm_map:
            return norm_map[key]
    for cand in candidates:
        key = re.sub(r"[^a-z0-9]+", "", cand.lower())
        for k, orig in norm_map.items():
            if key in k and not any(ek in k for ek in excl_keys):
                return orig
    return None


# Order matters: SubTopic is standardized BEFORE Topic to prevent collisions.
_TOPIC_CANONICAL_RULES: list[tuple[str, tuple[str, ...], tuple[str, ...], tuple[str, ...]]] = [
    (
        "Donor",
        (
            "donor", "donor name", "donors", "donors name", "donor s name",
            "funding partner", "sponsor", "partner", "corporate partner", "csr partner",
        ),
        ("donor",),
        ("donor id", "donor code", "donor type"),
    ),
    (
        "State",
        ("state", "center state", "centre state", "school state", "location state", "state name"),
        (),
        ("volunteer", "residence", "teacher", "student", "vt"),
    ),
    (
        "Center Name",
        (
            "center name", "centre name", "center", "centre",
            "school", "school name", "center school", "centre school",
            "centername", "centrename",
        ),
        (),
        ("state", "id", "code", "type", "coordinator", "address", "district", "block", "city", "taluk", "village", "pincode"),
    ),
    (
        "Subject",
        (
            "subject", "subject name", "subjects", "course", "course name",
            "offering subject", "programme subject", "program subject",
        ),
        ("subject",),
        ("id", "code", "type", "status", "count", "topic", "subtopic", "sub topic"),
    ),
    (
        "Grade",
        ("grade", "grade name", "grades", "class", "class name", "std", "standard", "level"),
        (),
        ("id", "code", "status", "upgrade"),
    ),
    (
        "SubTopic",
        (
            "subtopic", "sub topic", "subtopics", "sub topics",
            "subtopic name", "sub topic name", "subtopic covered", "sub topic covered",
            "subtopics covered", "sub topics covered", "sub chapter", "subchapter",
            "micro topic", "microtopic",
        ),
        ("subtopic", "sub topic", "subchapter", "microtopic"),
        ("id", "code", "count", "number"),
    ),
    (
        "Topic",
        (
            "topic", "topic name", "topics", "topic covered", "topics covered",
            "session topic", "lesson", "lesson name", "chapter", "chapter name",
            "module", "unit",
        ),
        ("topic", "chapter", "lesson"),
        (
            "subtopic", "sub topic", "subchapter", "sub chapter",
            "microtopic", "micro topic", "id", "code", "count", "number",
            "status", "date", "type", "remark", "comment", "note", "feedback",
        ),
    ),
]


def _standardize_topic_columns(df_s: pd.DataFrame) -> pd.DataFrame:
    """
    Canonicalize and coalesce variant column names across monthly Topic workbooks
    (Donor, State, Center Name, Subject, Grade, Topic, SubTopic) so pd.concat aligns
    every month into single non-split columns.
    """
    if df_s is None or df_s.empty:
        return df_s if df_s is not None else pd.DataFrame()

    out = _dedupe_coalesce_columns(df_s.copy())
    claimed: set[str] = set()

    for canonical, exact_aliases, contains_tokens, exclude_tokens in _TOPIC_CANONICAL_RULES:
        exact_matches: list[str] = []
        partial_matches: list[str] = []

        for col in out.columns:
            if col in claimed:
                continue
            norm_c = _norm_header_text(col)
            if any(ex in norm_c for ex in exclude_tokens):
                continue
            if norm_c in exact_aliases:
                exact_matches.append(col)
            elif contains_tokens and any(tok in norm_c for tok in contains_tokens):
                partial_matches.append(col)

        # Keep exact canonical name first, then other exact aliases, then partial matches
        matches = sorted(
            exact_matches,
            key=lambda c: (0 if _norm_header_text(c) == _norm_header_text(canonical) else 1, c != canonical),
        ) + partial_matches

        if not matches:
            continue

        combined = _blank_to_na(out[matches[0]])
        for alt in matches[1:]:
            combined = combined.combine_first(_blank_to_na(out[alt]))

        # Drop non-canonical alias columns before assigning canonical column
        drop_cols = [c for c in matches if c != canonical]
        if drop_cols:
            out = out.drop(columns=drop_cols)
        out[canonical] = combined
        claimed.add(canonical)

    return out


def _read_excel_smart(xl: pd.ExcelFile, sheet_name: str) -> pd.DataFrame:
    """Read an Excel sheet, auto-recovering header rows if top rows are title banners."""
    df_s = pd.read_excel(xl, sheet_name=sheet_name)
    df_s.columns = [str(c).strip() for c in df_s.columns]

    if len(df_s.columns) > 0 and sum(c.lower().startswith("unnamed") for c in df_s.columns) >= len(df_s.columns) * 0.5:
        raw = pd.read_excel(xl, sheet_name=sheet_name, header=None, nrows=10)
        header_keywords = {"donor", "state", "center", "centre", "school", "subject", "grade", "topic", "subtopic", "session"}
        best_row, best_score = None, 0
        for r_idx in range(min(6, len(raw))):
            vals = [_norm_header_text(v) for v in raw.iloc[r_idx].tolist() if pd.notna(v)]
            score = sum(1 for v in vals if any(k in v.split() for k in header_keywords))
            if score > best_score:
                best_score, best_row = score, r_idx
        if best_row is not None and best_score >= 2:
            df_s = pd.read_excel(xl, sheet_name=sheet_name, header=best_row)
            df_s.columns = [str(c).strip() for c in df_s.columns]

    df_s = _standardize_topic_columns(df_s)
    df_s = _clean_state_columns(df_s)
    return df_s


def _norm_center_key_ws(val) -> str:
    return " ".join(str(val).strip().lower().split())


def _norm_center_key_alnum(val) -> str:
    return re.sub(r"[^a-z0-9]+", "", str(val).lower())


def _build_center_donor_map(
    vrm_df: pd.DataFrame,
    drm_dict: dict,
    *extra_dfs: pd.DataFrame,
) -> tuple[dict[str, str], dict[str, str]]:
    """Build {normalized_center: donor} lookups from VRM, DRM, and related Topic sheets."""
    exact_map: dict[str, str] = {}
    alnum_map: dict[str, str] = {}

    sources: list[pd.DataFrame] = [vrm_df]
    if drm_dict:
        for k in ("drm", "sess", "od", "ac"):
            sources.append(drm_dict.get(k, pd.DataFrame()))
    sources.extend(extra_dfs)

    for src in sources:
        if src is None or src.empty:
            continue
        c_col = _pick_col_fuzzy(
            src,
            ("Center Name", "Centre Name", "Center", "Centre", "School", "School Name"),
            exclude=("state", "id", "code", "type", "district", "address"),
        )
        d_col = _pick_col_fuzzy(
            src,
            ("Donor", "Donor Name"),
            exclude=("id", "code", "type"),
        )
        if not c_col or not d_col:
            continue
        pairs = src[[c_col, d_col]].dropna()
        for c_val, d_val in zip(pairs[c_col], pairs[d_col]):
            d_clean = str(d_val).strip()
            if not d_clean or d_clean.lower() in _NULL_TEXT_TOKENS or d_clean.lower() == "unknown":
                continue
            ws_key = _norm_center_key_ws(c_val)
            al_key = _norm_center_key_alnum(c_val)
            if ws_key:
                exact_map.setdefault(ws_key, d_clean)
            if al_key:
                alnum_map.setdefault(al_key, d_clean)

    return exact_map, alnum_map


def _ensure_donor_column(
    sheet_df: pd.DataFrame,
    exact_map: dict[str, str],
    alnum_map: dict[str, str],
    fill_unmatched: str = "Unknown",
) -> pd.DataFrame:
    """Create or backfill the Donor column using normalized Center Name lookups."""
    if sheet_df is None or sheet_df.empty:
        return sheet_df if sheet_df is not None else pd.DataFrame()
    out = sheet_df.copy()
    if "Donor" in out.columns:
        out["Donor"] = _blank_to_na(out["Donor"])

    c_col = _pick_col_fuzzy(
        out,
        ("Center Name", "Centre Name", "Center", "Centre", "School", "School Name"),
        exclude=("state", "id", "code", "type", "district", "address"),
    )

    if c_col and (exact_map or alnum_map):
        mapped = out[c_col].astype(str).map(_norm_center_key_ws).map(exact_map)
        mapped = mapped.combine_first(
            out[c_col].astype(str).map(_norm_center_key_alnum).map(alnum_map)
        )
    else:
        mapped = pd.Series([None] * len(out), index=out.index)

    if "Donor" not in out.columns:
        if mapped.notna().any():
            out["Donor"] = mapped.fillna(fill_unmatched)
    else:
        missing_mask = (
            out["Donor"].isna()
            | out["Donor"].astype(str).str.strip().str.lower().isin(_NULL_TEXT_TOKENS | {"unknown"})
        )
        out.loc[missing_mask, "Donor"] = mapped[missing_mask]
        if fill_unmatched:
            still_missing = (
                out["Donor"].isna()
                | out["Donor"].astype(str).str.strip().str.lower().isin(_NULL_TEXT_TOKENS)
            )
            out.loc[still_missing, "Donor"] = fill_unmatched

    return out


# ─────────────────────────────────────────────────────────────────────────────
# MULTI-MONTH VRM, DRM & TOPIC COMBINE LOADERS
# ─────────────────────────────────────────────────────────────────────────────

def load_selected_vrm_data(selected_entries: list) -> dict:
    active_dfs, dropped_dfs, new_reg_dfs = [], [], []

    for entry in selected_entries:
        vrm_path = entry.get("vrm")
        if vrm_path and os.path.exists(vrm_path):
            month_data = load_data(vrm_path)
            if month_data:
                if "active" in month_data and not month_data["active"].empty:
                    df_act = month_data["active"].copy()
                    df_act["Reporting Period"] = entry["label"]
                    active_dfs.append(df_act)

                if "dropped" in month_data and not month_data["dropped"].empty:
                    df_drp = month_data["dropped"].copy()
                    df_drp["Reporting Period"] = entry["label"]
                    dropped_dfs.append(df_drp)

                if "new_reg" in month_data and not month_data["new_reg"].empty:
                    df_nr = month_data["new_reg"].copy()
                    df_nr["Reporting Period"] = entry["label"]
                    new_reg_dfs.append(df_nr)

    return {
        "active":  pd.concat(active_dfs, ignore_index=True) if active_dfs else pd.DataFrame(),
        "dropped": pd.concat(dropped_dfs, ignore_index=True) if dropped_dfs else pd.DataFrame(),
        "new_reg": pd.concat(new_reg_dfs, ignore_index=True) if new_reg_dfs else pd.DataFrame(),
    }


def load_selected_drm_data(selected_entries: list) -> dict:
    sess_dfs, drm_dfs, ac_dfs, od_dfs, ne_dfs = [], [], [], [], []

    for entry in selected_entries:
        drm_path = entry.get("drm")
        if drm_path and os.path.exists(drm_path):
            m_drm = load_drm_data(drm_path)
            if m_drm:
                for key, container in [
                    ("sess", sess_dfs),
                    ("drm", drm_dfs),
                    ("ac", ac_dfs),
                    ("od", od_dfs),
                    ("ne", ne_dfs),
                ]:
                    if key in m_drm and not m_drm[key].empty:
                        df_sheet = m_drm[key].copy()
                        df_sheet["Reporting Period"] = entry["label"]
                        container.append(df_sheet)

    return {
        "sess": pd.concat(sess_dfs, ignore_index=True) if sess_dfs else pd.DataFrame(),
        "drm":  pd.concat(drm_dfs, ignore_index=True) if drm_dfs else pd.DataFrame(),
        "ac":   pd.concat(ac_dfs, ignore_index=True) if ac_dfs else pd.DataFrame(),
        "od":   pd.concat(od_dfs, ignore_index=True) if od_dfs else pd.DataFrame(),
        "ne":   pd.concat(ne_dfs, ignore_index=True) if ne_dfs else pd.DataFrame(),
    }


@st.cache_data(show_spinner=False)
def load_topic_workbook(path: str) -> dict:
    """
    Load Topic/SubTopic, Cancelled, and Offline sheets from one monthly workbook.
    Excludes cancel/offline sheets when selecting the Topic sheet, detects banner
    headers, and normalizes/coalesces alias columns before multi-month concat.
    """
    if not os.path.exists(path):
        return {"topic": pd.DataFrame(), "cancelled": pd.DataFrame(), "offline": pd.DataFrame()}

    with pd.ExcelFile(path) as xl:
        norm_sheets = [( _norm_header_text(s), s) for s in xl.sheet_names]

        def _read_by_keyword(keywords: tuple[str, ...]) -> pd.DataFrame:
            for norm_name, orig_name in norm_sheets:
                if any(k in norm_name for k in keywords):
                    return _read_excel_smart(xl, orig_name)
            return pd.DataFrame()

        def _score_topic_df(df_s: pd.DataFrame) -> int:
            if df_s.empty:
                return 0
            weights = {
                "Topic": 4,
                "SubTopic": 4,
                "Subject": 3,
                "Donor": 2,
                "Center Name": 1,
                "State": 1,
                "Grade": 1,
            }
            return sum(
                w for col, w in weights.items()
                if col in df_s.columns and not _clean_series_values(df_s[col]).empty
            )

        topic_keywords = ("topic", "subtopic", "sub topic", "curriculum", "syllabus", "lesson")
        skip_keywords = ("cancel", "offline")
        non_special = [
            (n, o) for n, o in norm_sheets
            if not any(sk in n for sk in skip_keywords)
        ]

        # 1) Prefer non-cancel/non-offline sheets whose name signals topic content
        named_candidates = [
            (n, o) for n, o in non_special
            if any(tk in n for tk in topic_keywords)
        ]

        topic_df = pd.DataFrame()
        if named_candidates:
            best_score = -1
            for _, orig_name in named_candidates:
                cand_df = _read_excel_smart(xl, orig_name)
                sc = _score_topic_df(cand_df)
                if sc > best_score:
                    best_score = sc
                    topic_df = cand_df
        elif non_special:
            # 2) Fallback: score non-cancel/non-offline sheets by populated canonical columns
            best_score = -1
            for norm_name, orig_name in non_special:
                if any(skip_w in norm_name for skip_w in ("readme", "instruction", "pivot")) and len(non_special) > 1:
                    continue
                cand_df = _read_excel_smart(xl, orig_name)
                sc = _score_topic_df(cand_df)
                if sc > best_score:
                    best_score = sc
                    topic_df = cand_df
        elif xl.sheet_names:
            topic_df = _read_excel_smart(xl, xl.sheet_names[0])

        cancelled_df = _read_by_keyword(("cancel",))
        offline_df   = _read_by_keyword(("offline",))

    return {
        "topic":     topic_df,
        "cancelled": cancelled_df,
        "offline":   offline_df,
    }


def load_selected_topic_data(selected_entries: list) -> dict:
    topic_dfs, cancelled_dfs, offline_dfs = [], [], []
    matched_months = []
    missing_months = []

    for entry in selected_entries:
        topic_path = entry.get("topic")
        if topic_path and os.path.exists(topic_path):
            matched_months.append(entry["label"])
            wb_data = load_topic_workbook(topic_path)
            for key, container in [
                ("topic", topic_dfs),
                ("cancelled", cancelled_dfs),
                ("offline", offline_dfs),
            ]:
                df_s = wb_data.get(key, pd.DataFrame())
                if not df_s.empty:
                    df_copy = df_s.copy()
                    df_copy["Source Month"] = entry["label"]
                    container.append(df_copy)
        else:
            missing_months.append(entry["label"])

    topic_cat = _clean_state_columns(_standardize_topic_columns(
        pd.concat(topic_dfs, ignore_index=True) if topic_dfs else pd.DataFrame()
    ))
    canc_cat = _clean_state_columns(_standardize_topic_columns(
        pd.concat(cancelled_dfs, ignore_index=True) if cancelled_dfs else pd.DataFrame()
    ))
    off_cat = _clean_state_columns(_standardize_topic_columns(
        pd.concat(offline_dfs, ignore_index=True) if offline_dfs else pd.DataFrame()
    ))

    return {
        "topic":          topic_cat,
        "cancelled":      canc_cat,
        "offline":        off_cat,
        "matched_months": matched_months,
        "missing_months": missing_months,
    }


@st.cache_data(show_spinner=False)
def load_baseline_workbook(path: str) -> pd.DataFrame:
    """Load Baseline sheet from a workbook on disk."""
    if not os.path.exists(path):
        return pd.DataFrame()
    with pd.ExcelFile(path) as xl:
        target_sheet = xl.sheet_names[0]
        for s in xl.sheet_names:
            if any(k in s.lower() for k in ("baseline", "bl", "score", "data")):
                target_sheet = s
                break
        df_b = pd.read_excel(xl, sheet_name=target_sheet)
    df_b.columns = df_b.columns.str.strip()
    return _clean_state_columns(df_b)


def _find_sheet(xl: pd.ExcelFile, target: str) -> str:
    def _norm(s: str) -> str:
        return " ".join(str(s).strip().lower().split())

    target_norm = _norm(target)
    for name in xl.sheet_names:
        if _norm(name) == target_norm:
            return name
    return target


def _apply_aliases(df: pd.DataFrame, aliases: dict) -> pd.DataFrame:
    rename_map = {}
    for canonical, alternates in aliases.items():
        if canonical in df.columns:
            continue
        for alt in alternates:
            if alt in df.columns:
                rename_map[alt] = canonical
                break
    return df.rename(columns=rename_map) if rename_map else df


_STATE_CANONICAL_MAP = {
    "jammu and kashmir": "Jammu and Kashmir",
    "jammu & kashmir": "Jammu and Kashmir",
    "j&k": "Jammu and Kashmir",
    "j & k": "Jammu and Kashmir",
    "andaman and nicobar islands": "Andaman and Nicobar Islands",
    "andaman & nicobar islands": "Andaman and Nicobar Islands",
    "andaman and nicobar": "Andaman and Nicobar Islands",
    "dadra and nagar haveli and daman and diu": "Dadra and Nagar Haveli and Daman and Diu",
    "dadra & nagar haveli and daman & diu": "Dadra and Nagar Haveli and Daman and Diu",
    "daman and diu": "Daman and Diu",
    "daman & diu": "Daman and Diu",
    "dadra and nagar haveli": "Dadra and Nagar Haveli",
    "dadra & nagar haveli": "Dadra and Nagar Haveli",
}


def _normalize_state_name(val) -> str:
    """Clean stray symbols, normalize spacing/casing, and unify state-name variations."""
    cleaned = re.sub(r"[^A-Za-z&\-\.\s]", " ", str(val))
    cleaned = re.sub(r"\s+", " ", cleaned).strip()
    if not cleaned or cleaned.lower() == "nan":
        return "Unknown"
    low = cleaned.lower()
    if low in _STATE_CANONICAL_MAP:
        return _STATE_CANONICAL_MAP[low]
    words = cleaned.split(" ")
    normalized = " ".join(
        "and" if w.lower() == "and" else w.capitalize()
        for w in words
    )
    return _STATE_CANONICAL_MAP.get(normalized.lower(), normalized)


def _clean_state_series(s: pd.Series) -> pd.Series:
    """Apply _normalize_state_name to a pandas Series of state names."""
    return s.map(_normalize_state_name)


def _clean_state_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Apply _clean_state_series to any column in `df` whose name refers to a state."""
    if df.empty:
        return df
    for col in df.columns:
        if "state" in str(col).lower():
            mask = df[col].notna()
            df.loc[mask, col] = _clean_state_series(df.loc[mask, col])
    return df


# ── Colour palette ────────────────────────────────────────────────────────────
P = {
    "teal":    "#0094c9",
    "green":   "#00964d",
    "orange":  "#f27c48",
    "red":     "#ed1c2d",
    "violet":  "#6c5ce7",
    "amber":   "#fdcb6e",
    "sky":     "#74b9ff",
    "mint":    "#00b894",
    "coral":   "#e17055",
    "lavender":"#a29bfe",
    "salmon":  "#fab1a0",
    "aqua":    "#55efc4",
}
SEQ  = list(P.values())
BG   = "rgba(0,0,0,0)"
GRID = "#e9ecef"

D = {
    "teal":   "#0f8a6e",
    "blue":   "#185fa5",
    "amber":  "#ba7517",
    "coral":  "#993c1d",
    "purple": "#534ab7",
    "green":  "#3b6d11",
    "red":    "#a32d2d",
    "gray":   "#5f5e5a",
}

SUBJECT_MAP = {
    "Conceptual Learning - Math":     "Math",
    "Conceptual Learning Math-HM":    "Math",
    "Maths - Worksheet":              "Math",
    "Conceptual Learning - Science":  "Science",
    "Conceptual Learning Science-HM": "Science",
    "English":                        "English",
    "English - Worksheet":            "English",
    "Spoken English: Level 1":        "Spoken English",
    "Spoken English: Level 2":        "Spoken English",
    "Basic Digital Literacy":         "Digital Literacy",
    "Artificial Intelligence (AI)":   "AI",
    "Explore Coding":                 "Coding",
    "Concise content 1":              "Concise Content",
    "Concise Content 1":              "Concise Content",
    "Concise content 2":              "Concise Content",
    "Guest Sessions":                 "Guest Sessions",
    "Scholarship":                    "Scholarship",
    "Reading Program":                "Reading Program",
}

PROFESSION_MAP = {
    "corporates":                              "Corporate Professional",
    "others":                                  "Others",
    "student_ug":                              "Student (UG)",
    "home_makers":                             "Home Maker",
    "Housewife":                               "Home Maker",
    "house wife":                              "Home Maker",
    "Home Maker":                              "Home Maker",
    "Home maker":                              "Home Maker",
    "teacher_school":                          "School Teacher",
    "teacher_university":                      "University Teacher",
    "Teaching":                                "School Teacher",
    "teaching":                                "School Teacher",
    "Educator":                                "School Teacher",
    "Principal of a Primary school":           "School Teacher",
    "retired teacher":                         "Retired Professional",
    "student_pg":                              "Student (PG)",
    "Student":                                 "Student (UG)",
    "Student - PG":                            "Student (PG)",
    "business/self_employed":                  "Business / Self-Employed",
    "Self-employed":                           "Business / Self-Employed",
    "self employed":                           "Business / Self-Employed",
    "Service":                                 "Business / Self-Employed",
    "retired_professional":                    "Retired Professional",
    "Retd. Professional":                      "Retired Professional",
    "top_managemenet":                         "Management",
    "Management":                              "Management",
    "finance":                                 "Finance",
    "legal":                                   "Legal",
    "Legal":                                   "Legal",
    "Education, Training, and Library":        "School Teacher",
    "Computer and Mathematical":               "Corporate Professional",
    "Business and Financial Operations":       "Finance",
    "Healthcare Practitioners and Technical":  "Healthcare",
    "Medical Professional":                    "Healthcare",
    "Life, Physical, and Social Science":      "Others",
    "Office and Administrative Support":       "Others",
    "Production/Manufacturing":                "Others",
    "Sales and Related":                       "Business / Self-Employed",
    "Community and Social Service":            "Others",
    "Farming, Fishing, and Forestry":          "Others",
    "Trainer, manufacturers":                  "Others",
}


def _group_ref(ref: str) -> str:
    r = str(ref).strip()
    if r in ("Internet Search", "Facebook", "Community Outreach"):
        return "Online / Direct"
    if r in ("Emailer", "DCP Campaign", "eVidyaloka", "eVidyaloka Trust"):
        return "eVidyaloka Campaign"
    if r in ("Word of Mouth",):
        return "Word of Mouth"
    if any(k in r for k in (
        "KPMG", "Infosys", "Tech Mahindra", "HPInc", "HPE", "L&T",
        "HSBC", "EY", "Adobe", "Brillio", "Broadridge", "Accenture",
        "CISCO", "Fidelity", "ConnectFor", "Microsoft", "Cognizant",
        "Firstsource", "Pricewaterhousecoopers", "Reliance Foundation",
        "Scaler", "Joy of Reading",
    )):
        return "Corporate / Partner Referral"
    if any(k in r for k in ("College", "University", "BMS", "NIT", "IIT", "IIM")):
        return "Academic Institution"
    if any(k in r for k in ("Bhumi", "Udaan", "Swabhiman", "Foundation", "NGO")):
        return "NGO / Community Org"
    return "Other"


# ─────────────────────────────────────────────────────────────────────────────
# VRM DATA LOADING
# ─────────────────────────────────────────────────────────────────────────────
@st.cache_data(show_spinner=False)
def load_data(path: str) -> dict:
    if not os.path.exists(path):
        return {}

    with pd.ExcelFile(path) as xl:
        active = pd.read_excel(xl, sheet_name=_find_sheet(xl, SHEET_ACTIVE))
        dropped = pd.read_excel(xl, sheet_name=_find_sheet(xl, SHEET_DROPPED))
        new_reg = pd.read_excel(xl, sheet_name=_find_sheet(xl, SHEET_NEW_REG))

    active.columns = active.columns.str.strip()
    active.rename(columns={
        "Volunteer ID":                 "Volunteer id",
        "Volunteer Name":               "Volunteer name",
        "EV Joined Date":               "Joined(ev)",
        "Volunteer State":              "Residence state",
        "Volunteer City":               "Residence city",
        "Center Name":                  "Center name",
        "Center State":                 "State",
        "Offering Status":              "Offering status",
        "Total Hours (Comp + Offline)": "Total hours(Comp+Offline)",
        "Attendance %":                 "Attendance%",
    }, inplace=True)

    active = _clean_state_columns(active)
    active["Attendance%"] = pd.to_numeric(active["Attendance%"], errors="coerce")
    active["Joined(ev)"]  = pd.to_datetime(active["Joined(ev)"], errors="coerce")
    active["Subject_clean"]    = active["Subject"].map(SUBJECT_MAP).fillna(active["Subject"])
    active["Profession_clean"] = active["Profession"].map(PROFESSION_MAP).fillna("Others")
    active["Ref_group"]        = active["Reference"].apply(_group_ref)

    for col in ["Donor", "State", "Subject_clean", "Center name",
                "Residence state", "Residence city", "Ref_group"]:
        if col in active.columns:
            active[col] = active[col].fillna("Unknown")

    for col in ["Registered", "Reg Boys", "Reg Girls",
                "Enrolled",   "En Boys",  "En Girls",
                "Planned",    "Scheduled", "Completed",
                "Offline",    "Cancelled",
                "Total hours(Comp+Offline)", "CLH"]:
        if col in active.columns:
            active[col] = pd.to_numeric(active[col], errors="coerce").fillna(0).astype(int)

    dropped.columns = dropped.columns.str.strip()
    dropped = _clean_state_columns(dropped)

    new_reg.columns = new_reg.columns.str.strip()
    new_reg["Date Joined"] = pd.to_datetime(new_reg["Date Joined"], errors="coerce")
    new_reg["Ref_group"]   = new_reg["Reference"].apply(_group_ref)
    new_reg = _clean_state_columns(new_reg)
    if "Gender" in new_reg.columns:
        new_reg["Gender"] = new_reg["Gender"].astype(str).str.strip().str.title()

    return {"active": active, "dropped": dropped, "new_reg": new_reg}


# ─────────────────────────────────────────────────────────────────────────────
# DRM DATA LOADING
# ─────────────────────────────────────────────────────────────────────────────
SUBJECT_NORM_DRM = {
    "Conceptual Learning - Math":     "Math",
    "Conceptual Learning Math-HM":    "Math",
    "Conceptual Learning - Science":  "Science",
    "Conceptual Learning Science-HM": "Science",
    "Concise Content 1":              "Concise Content",
    "Concise content 1":              "Concise Content",
    "English":                        "English",
    "Spoken English: Level 1":        "Spoken English",
    "Guest Sessions":                 "Guest Sessions",
}

DRM_SHEET_ALIASES = {
    "Donor Name":   ["Donor"],
    "Live_CLH":     ["Live CLH"],
    "Attendance %": ["Live Attendance %"],
}


@st.cache_data(show_spinner=False)
def load_drm_data(path: str) -> dict:
    if not os.path.exists(path):
        return {}

    with pd.ExcelFile(path) as xl:
        sess = pd.read_excel(xl, sheet_name=_find_sheet(xl, "SESSION DUMP"))
        drm  = pd.read_excel(xl, sheet_name=_find_sheet(xl, "DRM"))
        ac   = pd.read_excel(xl, sheet_name=_find_sheet(xl, "Active centers"))
        od   = pd.read_excel(xl, sheet_name=_find_sheet(xl, "Offering Details"))
        ne   = pd.read_excel(xl, sheet_name=_find_sheet(xl, "New Enrolled student"))

    sess.columns = sess.columns.str.strip()
    sess["Session_start"] = pd.to_datetime(sess["Session_start"], errors="coerce")
    sess["Attendance%"]   = pd.to_numeric(sess["Attendance%"], errors="coerce")
    sess["State"]         = sess["State"].apply(_normalize_state_name)
    sess["Donor"]         = sess["Donor"].fillna("Unknown")
    sess["Subject_clean"] = sess["Subject"].str.strip().map(SUBJECT_NORM_DRM).fillna(sess["Subject"])
    for col in ["Present/CLH", "Total students", "Boys", "Girls"]:
        if col in sess.columns:
            sess[col] = pd.to_numeric(sess[col], errors="coerce").fillna(0).astype(int)
    sess["week"] = sess["Session_start"].dt.to_period("W").astype(str)
    sess["dow"]  = sess["Session_start"].dt.day_name()
    sess["hour"] = sess["Session_start"].dt.hour

    drm.columns = drm.columns.str.strip()
    drm = _apply_aliases(drm, DRM_SHEET_ALIASES)
    drm["State"]      = drm["State"].apply(_normalize_state_name)
    drm["Donor Name"] = drm["Donor Name"].fillna("Unknown")
    for col in ["Planned", "Scheduled", "Completed", "Offline", "Cancelled",
                "Live Volunteers", "Live_CLH", "Registered", "Reg Boys", "Reg Girls",
                "Enrolled", "En Boys", "En Girls"]:
        if col in drm.columns:
            drm[col] = pd.to_numeric(drm[col], errors="coerce").fillna(0)
    drm["Attendance %"]  = pd.to_numeric(drm["Attendance %"], errors="coerce")
    drm["Completion%"]   = ((drm["Completed"] + drm["Offline"])
                            / drm["Planned"].replace(0, float("nan")) * 100).round(1)
    drm["Cancellation%"] = (drm["Cancelled"]
                            / drm["Planned"].replace(0, float("nan")) * 100).round(1)
    drm["Dropout%"]      = ((drm["Registered"] - drm["Enrolled"])
                            / drm["Registered"].replace(0, float("nan")) * 100).round(1)
    drm["Girl%"]         = (drm["En Girls"]
                            / (drm["En Boys"] + drm["En Girls"]).replace(0, float("nan")) * 100).round(1)

    ac.columns = ac.columns.str.strip()
    od.columns = od.columns.str.strip()
    od["Subject_clean"] = od["Subject"].str.strip().map(SUBJECT_NORM_DRM).fillna(od["Subject"])
    ne.columns = ne.columns.str.strip()

    sess = _clean_state_columns(sess)
    drm  = _clean_state_columns(drm)
    ac   = _clean_state_columns(ac)
    od   = _clean_state_columns(od)
    ne   = _clean_state_columns(ne)

    return {"sess": sess, "drm": drm, "ac": ac, "od": od, "ne": ne}


# ─────────────────────────────────────────────────────────────────────────────
# SHARED HELPERS
# ─────────────────────────────────────────────────────────────────────────────
def _layout(fig, height=380, legend_bottom=False, margin=None):
    m = margin or dict(l=0, r=0, t=40, b=0)
    fig.update_layout(
        height=height,
        plot_bgcolor=BG, paper_bgcolor=BG,
        font=dict(family="Inter, Helvetica, sans-serif", size=12, color="#2d3436"),
        margin=m,
    )
    fig.update_xaxes(showgrid=False, linecolor="#dee2e6", linewidth=1)
    fig.update_yaxes(showgrid=True, gridcolor=GRID, zeroline=False)
    if legend_bottom:
        fig.update_layout(legend=dict(
            orientation="h", yanchor="top", y=-0.18,
            xanchor="center", x=0.5, title_text="",
        ))
    return fig


def _kpi(label: str, value: str, color: str, sub: str = "") -> str:
    return (
        f"<div style='background:#f8f9fa;border-radius:10px;padding:14px 10px;"
        f"border-left:4px solid {color};text-align:center;'>"
        f"<div style='font-size:0.72em;color:#636e72;font-weight:600;"
        f"letter-spacing:0.05em;text-transform:uppercase;margin-bottom:4px;'>{label}</div>"
        f"<div style='font-size:1.7rem;font-weight:800;color:{color};"
        f"line-height:1.15;'>{value}</div>"
        f"<div style='font-size:0.7em;color:#b2bec3;margin-top:3px;'>{sub}</div>"
        f"</div>"
    )


def _drm_kpi(label: str, value: str, color: str, sub: str = "") -> str:
    return (
        f"<div style='background:white;border-radius:12px;padding:18px 14px;"
        f"border-left:5px solid {color};text-align:center;"
        f"box-shadow:0 2px 8px rgba(0,0,0,0.06);'>"
        f"<div style='font-size:0.68em;color:#636e72;font-weight:700;"
        f"letter-spacing:0.07em;text-transform:uppercase;margin-bottom:5px;'>{label}</div>"
        f"<div style='font-size:1.9rem;font-weight:800;color:{color};"
        f"line-height:1.1;font-family:\"DM Mono\",monospace;'>{value}</div>"
        f"<div style='font-size:0.68em;color:#b2bec3;margin-top:4px;'>{sub}</div>"
        f"</div>"
    )


def _insight_box(text: str, color: str = "#ba7517", bg: str = "#faeeda") -> str:
    return (
        f"<div style='background:{bg};border-left:4px solid {color};"
        f"border-radius:8px;padding:12px 16px;margin-top:12px;'>"
        f"<span style='color:{color};font-weight:700;font-size:0.8em;'>KEY INSIGHT&nbsp;&nbsp;</span>"
        f"<span style='color:#2d3436;font-size:0.82em;'>{text}</span>"
        f"</div>"
    )


def _apply_dropdown_multiselect_filters(
    frame: pd.DataFrame,
    filter_specs: list[tuple[str, Optional[str]]],
    key_prefix: str,
) -> tuple[pd.DataFrame, dict[str, list[str]]]:
    """
    Render cascading dropdown multi-select filters (case-insensitive matching,
    stale session-state pruning when switching reporting periods).
    Leaving a dropdown empty includes all values.
    """
    active_specs = [(lbl, col) for lbl, col in filter_specs if col and col in frame.columns]
    if not active_specs or frame.empty:
        return frame, {}

    filtered = frame.copy()
    selections: dict[str, list[str]] = {}

    st.caption("🔍 Use the dropdown multi-select filters below (leave empty to include all; filters cascade left to right).")
    cols_per_row = min(3, len(active_specs))
    for start in range(0, len(active_specs), cols_per_row):
        row_specs = active_specs[start : start + cols_per_row]
        ui_cols = st.columns(len(row_specs))
        for ui_col, (label, col_name) in zip(ui_cols, row_specs):
            opts = sorted(_clean_series_values(filtered[col_name]).unique())
            widget_key = f"{key_prefix}_{re.sub(r'[^a-z0-9]+', '_', label.lower())}"
            if widget_key not in st.session_state:
                st.session_state[widget_key] = []
            else:
                current_vals = list(st.session_state[widget_key])
                pruned_vals = [v for v in current_vals if v in opts]
                if pruned_vals != current_vals:
                    st.session_state[widget_key] = pruned_vals
            chosen = ui_col.multiselect(
                label,
                options=opts,
                placeholder=f"All {label}s (select one or more…)",
                key=widget_key,
            )
            selections[label] = chosen
            if chosen:
                chosen_norm = {str(v).strip().lower() for v in chosen}
                filtered = filtered[
                    filtered[col_name].astype(str).str.strip().str.lower().isin(chosen_norm)
                ]

    return filtered, selections


def _filter_related_sheet(
    sheet_df: pd.DataFrame,
    label_selections: dict[str, list[str]],
    label_candidates: dict[str, tuple[tuple[str, ...], tuple[str, ...]]],
) -> pd.DataFrame:
    """Apply active Topic tab dropdown selections to Cancelled/Offline sheets."""
    if sheet_df.empty or not label_selections:
        return sheet_df
    out = sheet_df.copy()
    for label, chosen in label_selections.items():
        if not chosen:
            continue
        spec = label_candidates.get(label)
        if not spec:
            continue
        cand_tuple, excl_tuple = spec
        match_col = _pick_col_fuzzy(out, cand_tuple, exclude=excl_tuple)
        if match_col and match_col in out.columns:
            chosen_norm = {str(v).strip().lower() for v in chosen}
            out = out[out[match_col].astype(str).str.strip().str.lower().isin(chosen_norm)]
    return out


# ─────────────────────────────────────────────────────────────────────────────
# MAIN RENDER
# ─────────────────────────────────────────────────────────────────────────────
def render_ops_dashboard():
    st.markdown(
        """
        <style>
        div[data-testid="stTabs"] [role="tablist"] {
            flex-wrap: wrap;
            gap: 6px;
        }
        div[data-testid="stTabs"] [role="tab"] {
            padding-left: 12px;
            padding-right: 12px;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )

    st.title("🏢 Operations & Impact Command Center")

    available_months = discover_monthly_files(DATA_DIR)

    if not available_months:
        st.markdown(
            "<p style='color:gray;font-size:1.05em;margin-top:-12px;'>"
            "Volunteer Relationship Management  ·  Centre Operations  ·  Academic Health</p>",
            unsafe_allow_html=True,
        )
        st.markdown("---")
        st.error(
            "⚠️ No monthly data files found. Place files named like "
            "`VRM_April_2026.xlsx`, `DRM_April_2026.xlsx`, or `Topic_April_2026.xlsx` "
            f"in `{DATA_DIR}`."
        )
        return

    # ─────────────────────────────────────────────────────────────────────────
    # REPORTING PERIOD (MONTHLY VS QUARTERLY VS HALF-YEARLY MULTI-SELECT)
    # ─────────────────────────────────────────────────────────────────────────
    reporting_type = st.radio(
        "📊 Reporting Type",
        ["Monthly", "Quarterly", "Half-Yearly"],
        horizontal=True,
        key="reporting_type",
    )

    selected_entries = []
    period_label = ""

    if reporting_type == "Monthly":
        month_labels = list(available_months.keys())
        selected_months = st.multiselect(
            "📅 Select Reporting Months",
            options=month_labels,
            default=[month_labels[-1]] if month_labels else [],
            key="selected_months",
            placeholder="Select one or more months",
        )
        if not selected_months:
            st.warning("⚠️ Please select at least one month.")
            return
        selected_entries = [
            {
                "label": month,
                "vrm":   available_months[month]["vrm"],
                "drm":   available_months[month]["drm"],
                "topic": available_months[month]["topic"],
            }
            for month in selected_months
        ]
        period_label = ", ".join(selected_months)

    elif reporting_type == "Quarterly":
        available_quarters = discover_quarterly_files(DATA_DIR)
        if not available_quarters:
            st.error("⚠️ No quarterly data available.")
            return
        quarter_labels = list(available_quarters.keys())
        selected_quarter = st.selectbox(
            "📅 Reporting Quarter",
            options=quarter_labels,
            index=len(quarter_labels) - 1,
            key="selected_quarter",
        )
        quarter_entries = available_quarters[selected_quarter]
        month_options = [item["label"] for item in quarter_entries]
        selected_months = st.multiselect(
            "📅 Select Months",
            options=month_options,
            default=month_options,
            key="selected_quarter_months",
            placeholder="Select one or more months",
        )
        if not selected_months:
            st.warning("⚠️ Please select at least one month.")
            return
        selected_entries = [item for item in quarter_entries if item["label"] in selected_months]
        period_label = f"{selected_quarter} — " + ", ".join(selected_months)

    else:
        available_half_years = discover_half_yearly_files(DATA_DIR)
        if not available_half_years:
            st.error("⚠️ No half-yearly data available.")
            return
        hy_labels = list(available_half_years.keys())
        selected_hy = st.selectbox(
            "📅 Reporting Half-Year",
            options=hy_labels,
            index=len(hy_labels) - 1,
            key="selected_half_year",
        )
        hy_entries = available_half_years[selected_hy]
        month_options = [item["label"] for item in hy_entries]
        selected_months = st.multiselect(
            "📅 Select Months",
            options=month_options,
            default=month_options,
            key="selected_hy_months",
            placeholder="Select one or more months",
        )
        if not selected_months:
            st.warning("⚠️ Please select at least one month.")
            return
        selected_entries = [item for item in hy_entries if item["label"] in selected_months]
        period_label = f"{selected_hy} — " + ", ".join(selected_months)

    st.markdown(
        "<p style='color:gray;font-size:1.05em;margin-top:-12px;'>"
        "Volunteer Relationship Management  ·  Centre Operations  ·  Academic Health"
        f"  —  {period_label}</p>",
        unsafe_allow_html=True,
    )
    st.markdown("---")

    # ═════════════════════════════════════════════════════════════════════════
    # LOAD VRM, DRM & TOPIC DATA FOR THE SELECTED REPORTING PERIOD
    # ═════════════════════════════════════════════════════════════════════════
    with st.spinner(f"Loading VRM data for {period_label}…"):
        data = load_selected_vrm_data(selected_entries)

    df_raw  = data.get("active", pd.DataFrame())
    dropped = data.get("dropped", pd.DataFrame())
    new_reg = data.get("new_reg", pd.DataFrame())

    if "active_tab" not in st.session_state:
        st.session_state.active_tab = "vrm"

    with st.spinner(f"Loading DRM data for {period_label}…"):
        drm_data_raw = load_selected_drm_data(selected_entries)

    with st.spinner(f"Loading Topic & SubTopic data for {period_label}…"):
        topic_data_raw = load_selected_topic_data(selected_entries)

    # ── Build sidebar — content switches based on active_tab flag ─────────────
    with st.sidebar:
        st.markdown("---")

        tog1, tog2 = st.columns(2)
        if tog1.button("📋 VRM Filters", use_container_width=True,
                       type="primary" if st.session_state.active_tab == "vrm" else "secondary"):
            st.session_state.active_tab = "vrm"
            st.rerun()
        if tog2.button("📊 DRM Filters", use_container_width=True,
                       type="primary" if st.session_state.active_tab == "drm" else "secondary"):
            st.session_state.active_tab = "drm"
            st.rerun()

        st.markdown("<br>", unsafe_allow_html=True)

        if st.session_state.active_tab == "vrm":
            st.markdown(
                "<div style='font-size:0.75em;font-weight:700;text-transform:uppercase;"
                "letter-spacing:0.07em;color:#0094c9;margin-bottom:8px;'>🎯 VRM Filters</div>",
                unsafe_allow_html=True,
            )

            if not df_raw.empty:
                _vrm_all_donors = sorted(df_raw["Donor"].dropna().unique())
                _vrm_all_states = sorted(df_raw["State"].dropna().unique())

                chosen_vrm_donors = st.multiselect(
                    "Donor",
                    options=_vrm_all_donors,
                    default=[],
                    placeholder="All Donors (select one or more…)",
                    key="ops_donor",
                )
                sel_donors = chosen_vrm_donors if chosen_vrm_donors else _vrm_all_donors

                _linked_states = (
                    sorted(df_raw[df_raw["Donor"].isin(chosen_vrm_donors)]["State"].dropna().unique())
                    if chosen_vrm_donors else _vrm_all_states
                )

                chosen_vrm_states = st.multiselect(
                    "State (Centre)",
                    options=_linked_states,
                    default=[],
                    placeholder="All States (select one or more…)",
                    key="ops_state",
                )
                sel_states = chosen_vrm_states if chosen_vrm_states else _linked_states

                _vmask = pd.Series([True] * len(df_raw), index=df_raw.index)
                if chosen_vrm_donors:
                    _vmask &= df_raw["Donor"].isin(chosen_vrm_donors)
                if chosen_vrm_states:
                    _vmask &= df_raw["State"].isin(chosen_vrm_states)
                _linked_subjects = sorted(df_raw[_vmask]["Subject_clean"].dropna().unique())

                chosen_vrm_subjects = st.multiselect(
                    "Subject",
                    options=_linked_subjects,
                    default=[],
                    placeholder="All Subjects (select one or more…)",
                    key="ops_subject",
                )
                sel_subjects = chosen_vrm_subjects if chosen_vrm_subjects else _linked_subjects

                st.caption(
                    "Leave a dropdown empty to include all values. Filters cascade top to bottom. "
                    "Applies to Volunteers, Centres and Academic Health tabs."
                )
            else:
                st.warning("VRM file not found for selected period.")
                sel_donors = sel_states = sel_subjects = []

            if drm_data_raw and "sess" in drm_data_raw and not drm_data_raw["sess"].empty:
                sel_drm_donors   = sorted(drm_data_raw["sess"]["Donor"].dropna().unique())
                sel_drm_states   = sorted(drm_data_raw["sess"]["State"].dropna().unique())
                sel_drm_subjects = sorted(drm_data_raw["sess"]["Subject_clean"].dropna().unique())
            else:
                sel_drm_donors = sel_drm_states = sel_drm_subjects = []

        else:
            st.markdown(
                "<div style='font-size:0.75em;font-weight:700;text-transform:uppercase;"
                "letter-spacing:0.07em;color:#0f8a6e;margin-bottom:8px;'>📊 DRM Filters</div>",
                unsafe_allow_html=True,
            )

            if drm_data_raw and "sess" in drm_data_raw and not drm_data_raw["sess"].empty:
                _sr = drm_data_raw["sess"]
                _drm_all_donors = sorted(_sr["Donor"].dropna().unique())
                _drm_all_states = sorted(_sr["State"].dropna().unique())

                chosen_drm_donors = st.multiselect(
                    "Donor",
                    options=_drm_all_donors,
                    default=[],
                    placeholder="All Donors (select one or more…)",
                    key="drm_donor",
                )
                sel_drm_donors = chosen_drm_donors if chosen_drm_donors else _drm_all_donors

                _drm_linked_states = (
                    sorted(_sr[_sr["Donor"].isin(chosen_drm_donors)]["State"].dropna().unique())
                    if chosen_drm_donors else _drm_all_states
                )

                chosen_drm_states = st.multiselect(
                    "State",
                    options=_drm_linked_states,
                    default=[],
                    placeholder="All States (select one or more…)",
                    key="drm_state",
                )
                sel_drm_states = chosen_drm_states if chosen_drm_states else _drm_linked_states

                _dmask = pd.Series([True] * len(_sr), index=_sr.index)
                if chosen_drm_donors:
                    _dmask &= _sr["Donor"].isin(chosen_drm_donors)
                if chosen_drm_states:
                    _dmask &= _sr["State"].isin(chosen_drm_states)
                _drm_linked_subjects = sorted(_sr[_dmask]["Subject_clean"].dropna().unique())

                chosen_drm_subjects = st.multiselect(
                    "Subject",
                    options=_drm_linked_subjects,
                    default=[],
                    placeholder="All Subjects (select one or more…)",
                    key="drm_subject",
                )
                sel_drm_subjects = chosen_drm_subjects if chosen_drm_subjects else _drm_linked_subjects

                st.caption(
                    "Leave a dropdown empty to include all values. Filters cascade top to bottom. "
                    "Applies to the DRM Client Report tab only."
                )
            else:
                st.warning("DRM file not found — filters unavailable.")
                sel_drm_donors = sel_drm_states = sel_drm_subjects = []

            if not df_raw.empty:
                sel_donors   = sorted(df_raw["Donor"].dropna().unique())
                sel_states   = sorted(df_raw["State"].dropna().unique())
                sel_subjects = sorted(df_raw["Subject_clean"].dropna().unique())
            else:
                sel_donors = sel_states = sel_subjects = []

    if not df_raw.empty:
        df = df_raw[
            df_raw["Donor"].isin(sel_donors) &
            df_raw["State"].isin(sel_states) &
            df_raw["Subject_clean"].isin(sel_subjects)
        ].copy()
        vol_df = df.drop_duplicates(subset="Volunteer id").copy() if not df.empty else df.copy()
    else:
        df = pd.DataFrame()
        vol_df = pd.DataFrame()

    # ─────────────────────────────────────────────────────────────────────────
    # TABS
    # ─────────────────────────────────────────────────────────────────────────
    tab_vol, tab_ctr, tab_aca, tab_drm, tab_top, tab_bl = st.tabs([
        "🙋 Volunteers",
        "🏫 Centres",
        "📚 Academic Health",
        "📊 DRM Report",
        "📑 Topic & SubTopic",
        "🎯 Baseline Only",
    ])

    # ═════════════════════════════════════════════════════════════════════════
    # TAB 1 — VOLUNTEERS
    # ═════════════════════════════════════════════════════════════════════════
    with tab_vol:
        if df_raw.empty:
            st.error(f"⚠️ No VRM workbook found for **{period_label}**.")
        elif df.empty:
            st.info(
                "🔍 No data available for the selected filters.\n\n"
                "Try broadening your Donor, State, or Subject selection in the sidebar."
            )
        else:
            total_vols_offering = len(df)
            unique_vols         = vol_df["Volunteer id"].nunique()
            dropped_vols        = len(dropped)
            new_vols            = new_reg["User ID"].nunique() if "User ID" in new_reg.columns else 0
            active_centres      = df["Center name"].nunique()
            total_enrolled      = int(df.drop_duplicates(subset=["Center name"], keep="last")["Enrolled"].sum())
            total_vol_hrs       = int(df["Total hours(Comp+Offline)"].sum())
            total_clh           = int(df["CLH"].sum())
            avg_att             = df["Attendance%"].mean()
            avg_att_display     = f"{avg_att:.1f}%" if pd.notna(avg_att) else "N/A"
            completion_rt       = df["Completed"].sum() / df["Planned"].sum() * 100 if df["Planned"].sum() > 0 else 0

            st.markdown("#### Volunteer Overview")
            kc1, kc2, kc3, kc4 = st.columns(4)
            kc1.markdown(_kpi("Total Volunteers",   f"{total_vols_offering:,}", P["teal"],   "vol-offering rows"),        unsafe_allow_html=True)
            kc2.markdown(_kpi("Unique Volunteers",  f"{unique_vols:,}",         P["green"],  "deduplicated"),             unsafe_allow_html=True)
            kc3.markdown(_kpi("Newly Registered",   f"{new_vols:,}",            P["violet"], "from registrations sheet"), unsafe_allow_html=True)
            kc4.markdown(_kpi("Dropped Volunteers", f"{dropped_vols:,}",        P["coral"],  "from dropped sheet"),       unsafe_allow_html=True)

            st.markdown("<br>", unsafe_allow_html=True)

            ki1, ki2, ki3, ki4, ki5, ki6 = st.columns(6)
            ki1.markdown(_kpi("Active Centres",    f"{active_centres:,}",   P["teal"],   "unique"),              unsafe_allow_html=True)
            ki2.markdown(_kpi("Enrolled Students", f"{total_enrolled:,}",   P["green"],  "latest per centre"),   unsafe_allow_html=True)
            ki3.markdown(_kpi("Total Vol Hrs",     f"{total_vol_hrs:,}",    P["orange"], "Comp + Offline hrs"),  unsafe_allow_html=True)
            ki4.markdown(_kpi("Total CLH",         f"{total_clh:,}",        P["violet"], "child learning hrs"),  unsafe_allow_html=True)
            ki5.markdown(_kpi("Avg Attendance",    avg_att_display,         P["amber"],  "across sessions"),     unsafe_allow_html=True)
            ki6.markdown(_kpi("Class Completion",  f"{completion_rt:.1f}%", P["mint"],   "completed / planned"), unsafe_allow_html=True)

            st.markdown("---")
            st.markdown("#### Volunteer Distribution")
            col_b1, col_b2 = st.columns(2)

            with col_b1:
                st.markdown("##### By Reference / Acquisition Channel")
                ref_data = (
                    vol_df.groupby("Ref_group")["Volunteer id"].nunique()
                    .reset_index().rename(columns={"Volunteer id": "Volunteers"})
                    .sort_values("Volunteers", ascending=True)
                )
                fig_ref = px.bar(
                    ref_data, x="Volunteers", y="Ref_group",
                    orientation="h", text="Volunteers",
                    color="Ref_group", color_discrete_sequence=SEQ,
                )
                fig_ref.update_traces(
                    textposition="outside", showlegend=False, marker_line_width=0,
                    hovertemplate="<b>%{y}</b><br>Volunteers: %{x:,}<extra></extra>",
                )
                _layout(fig_ref, height=320)
                fig_ref.update_layout(xaxis_title="Volunteers", yaxis_title="", showlegend=False)
                fig_ref.update_xaxes(showgrid=True, gridcolor=GRID)
                fig_ref.update_yaxes(showgrid=False)
                st.plotly_chart(fig_ref, use_container_width=True)

            with col_b2:
                st.markdown("##### By Profession (Top 6)")
                prof_data = (
                    vol_df.groupby("Profession_clean")["Volunteer id"].nunique()
                    .reset_index().rename(columns={"Volunteer id": "Volunteers"})
                    .sort_values("Volunteers", ascending=False).head(6)
                )
                top6_prof_total = int(prof_data["Volunteers"].sum())
                fig_prof = px.pie(
                    prof_data, names="Profession_clean", values="Volunteers",
                    hole=0.45, color_discrete_sequence=SEQ,
                )
                fig_prof.update_traces(
                    textposition="outside",
                    texttemplate="<b>%{label}</b><br>%{percent:.1%}",
                    hovertemplate="<b>%{label}</b><br>Volunteers: %{value:,}<extra></extra>",
                    pull=[0.02] * len(prof_data),
                )
                fig_prof.update_layout(
                    height=320, showlegend=False,
                    plot_bgcolor=BG, paper_bgcolor=BG,
                    margin=dict(l=10, r=10, t=40, b=10),
                    annotations=[dict(
                        text=f"<b>{top6_prof_total:,}</b><br>Top 6 Vols",
                        x=0.5, y=0.5, font_size=14, showarrow=False,
                        font=dict(color="#2d3436"),
                    )],
                )
                st.plotly_chart(fig_prof, use_container_width=True)

            st.markdown("---")
            st.markdown("#### Volunteer Residence — Top 10 States")
            res_state = (
                vol_df.groupby("Residence state")["Volunteer id"].nunique()
                .reset_index().rename(columns={"Volunteer id": "Volunteers"})
                .nlargest(10, "Volunteers").sort_values("Volunteers", ascending=True)
            )
            fig_res = px.bar(
                res_state, x="Volunteers", y="Residence state",
                orientation="h", text="Volunteers",
                color="Volunteers", color_continuous_scale=[P["sky"], P["teal"]],
            )
            fig_res.update_traces(
                textposition="outside", marker_line_width=0,
                hovertemplate="<b>%{y}</b><br>Volunteers: %{x:,}<extra></extra>",
            )
            fig_res.update_coloraxes(showscale=False)
            _layout(fig_res, height=max(300, len(res_state) * 32), margin=dict(l=0, r=60, t=20, b=0))
            fig_res.update_layout(xaxis_title="Volunteers", yaxis_title="")
            fig_res.update_xaxes(showgrid=True, gridcolor=GRID)
            fig_res.update_yaxes(showgrid=False)
            st.plotly_chart(fig_res, use_container_width=True)

            st.markdown("---")
            st.markdown("#### New Volunteer Registrations — Monthly Trend")
            st.caption("Source: Newly Registered VT sheet — all registrations regardless of sidebar filters.")
            if "Date Joined" in new_reg.columns and "User ID" in new_reg.columns:
                trend_df = new_reg.dropna(subset=["Date Joined"]).copy()
                trend_df["YM"] = trend_df["Date Joined"].dt.to_period("M").astype(str)
                monthly = (
                    trend_df.groupby("YM")["User ID"].nunique()
                    .reset_index().rename(columns={"User ID": "New Vols"}).sort_values("YM")
                )
                fig_trend = px.area(monthly, x="YM", y="New Vols", markers=True, color_discrete_sequence=[P["teal"]])
                fig_trend.update_traces(
                    line=dict(width=2.5), marker=dict(size=6, color=P["teal"]),
                    fillcolor="rgba(0,148,201,0.12)",
                    hovertemplate="<b>%{x}</b><br>New Vols: %{y:,}<extra></extra>",
                )
                _layout(fig_trend, height=240, margin=dict(l=0, r=0, t=20, b=60))
                fig_trend.update_layout(xaxis_title="", yaxis_title="New Volunteers")
                fig_trend.update_xaxes(tickangle=-45, showgrid=False)
                st.plotly_chart(fig_trend, use_container_width=True)

            st.markdown("---")
            st.markdown("#### Newly Registered Volunteers — Gender Split")
            if "Gender" in new_reg.columns and "User ID" in new_reg.columns:
                gen_new = (
                    new_reg[new_reg["Gender"].isin(["Male", "Female"])]
                    .groupby("Gender")["User ID"].nunique()
                    .reset_index().rename(columns={"User ID": "Volunteers"})
                )
                col_g1, col_g2 = st.columns([1, 2])
                with col_g1:
                    fig_gen = px.pie(
                        gen_new, names="Gender", values="Volunteers", hole=0.5,
                        color="Gender", color_discrete_map={"Male": P["teal"], "Female": P["coral"]},
                    )
                    fig_gen.update_traces(
                        texttemplate="<b>%{label}</b><br>%{percent:.1%}", textposition="outside",
                        hovertemplate="<b>%{label}</b><br>Volunteers: %{value:,}<extra></extra>",
                    )
                    fig_gen.update_layout(
                        height=280, showlegend=False, plot_bgcolor=BG, paper_bgcolor=BG,
                        margin=dict(l=10, r=10, t=30, b=10),
                    )
                    st.plotly_chart(fig_gen, use_container_width=True)
                with col_g2:
                    gen_ref = (
                        new_reg[new_reg["Gender"].isin(["Male", "Female"])]
                        .assign(Ref_group=lambda x: x["Reference"].apply(_group_ref))
                        .groupby(["Ref_group", "Gender"])["User ID"].nunique()
                        .reset_index().rename(columns={"User ID": "Volunteers"})
                    )
                    fig_gen_ref = px.bar(
                        gen_ref, x="Volunteers", y="Ref_group", color="Gender",
                        orientation="h", barmode="stack",
                        color_discrete_map={"Male": P["teal"], "Female": P["coral"]},
                        text="Volunteers",
                    )
                    fig_gen_ref.update_traces(
                        textposition="inside", texttemplate="%{text}",
                        hovertemplate="<b>%{y}</b> · %{fullData.name}: %{x}<extra></extra>",
                    )
                    _layout(fig_gen_ref, height=280, legend_bottom=False, margin=dict(l=0, r=0, t=30, b=0))
                    fig_gen_ref.update_layout(
                        xaxis_title="Volunteers", yaxis_title="",
                        legend=dict(orientation="h", yanchor="top", y=-0.15, xanchor="center", x=0.5, title_text=""),
                    )
                    fig_gen_ref.update_xaxes(showgrid=True, gridcolor=GRID)
                    fig_gen_ref.update_yaxes(showgrid=False)
                    st.plotly_chart(fig_gen_ref, use_container_width=True)
            else:
                st.info("Gender data not available in the Newly Registered sheet.")

            st.markdown("---")
            st.markdown("#### Dropped Volunteers — Top 6 Reasons Breakdown")
            st.caption("Source: Dropped VT sheet — top 6 reasons why volunteers exited their offering(s).")
            if not dropped.empty and "Reasons" in dropped.columns:
                reason_counts = dropped["Reasons"].fillna("Not specified").value_counts().head(6).reset_index()
                reason_counts.columns = ["Reason", "Count"]
                reason_counts = reason_counts.sort_values("Count", ascending=True)
                fig_drop = px.bar(
                    reason_counts, x="Count", y="Reason", orientation="h", text="Count",
                    color="Count", color_continuous_scale=[P["salmon"], P["red"]],
                )
                fig_drop.update_traces(
                    textposition="outside", marker_line_width=0,
                    hovertemplate="<b>%{y}</b><br>Count: %{x}<extra></extra>",
                )
                fig_drop.update_coloraxes(showscale=False)
                _layout(fig_drop, height=max(240, len(reason_counts) * 44), margin=dict(l=0, r=60, t=20, b=0))
                fig_drop.update_layout(xaxis_title="Volunteers", yaxis_title="")
                fig_drop.update_xaxes(showgrid=True, gridcolor=GRID)
                fig_drop.update_yaxes(showgrid=False)
                st.plotly_chart(fig_drop, use_container_width=True)
            else:
                st.info("No dropped volunteer records in the current data.")

    # ═════════════════════════════════════════════════════════════════════════
    # TAB 2 — CENTRES
    # ═════════════════════════════════════════════════════════════════════════
    with tab_ctr:
        if df_raw.empty:
            st.error(f"⚠️ No VRM workbook found for **{period_label}**.")
        elif df.empty:
            st.info(
                "🔍 No data available for the selected filters.\n\n"
                "Try broadening your Donor, State, or Subject selection in the sidebar."
            )
        else:
            st.markdown("#### Centres & Volunteers by Donor")
            has_vrm_gender = {"En Boys", "En Girls"}.issubset(df.columns)
            agg_dict = dict(
                Centres=("Center name", "nunique"),
                Enrolled=("Enrolled", "sum"),
                CLH=("CLH", "sum"),
                Volunteers=("Volunteer id", "nunique"),
                Completed=("Completed", "sum"),
                Planned=("Planned", "sum"),
            )
            if has_vrm_gender:
                agg_dict["En_Boys"]  = ("En Boys", "sum")
                agg_dict["En_Girls"] = ("En Girls", "sum")
            donor_summary = df.groupby("Donor").agg(**agg_dict).reset_index()
            donor_summary["Completion %"] = (
                donor_summary["Completed"] / donor_summary["Planned"].replace(0, pd.NA) * 100
            ).fillna(0).round(1)
            donor_summary = donor_summary.sort_values("Centres", ascending=False)

            fig_donor = go.Figure()
            fig_donor.add_trace(go.Bar(
                name="Centres", x=donor_summary["Donor"], y=donor_summary["Centres"],
                marker_color=P["teal"], text=donor_summary["Centres"], textposition="outside",
                hovertemplate="<b>%{x}</b><br>Centres: %{y}<extra></extra>",
            ))
            fig_donor.add_trace(go.Bar(
                name="Volunteers", x=donor_summary["Donor"], y=donor_summary["Volunteers"],
                marker_color=P["green"], text=donor_summary["Volunteers"], textposition="outside",
                hovertemplate="<b>%{x}</b><br>Volunteers: %{y}<extra></extra>",
            ))
            fig_donor.update_layout(
                barmode="group", height=380, plot_bgcolor=BG, paper_bgcolor=BG,
                margin=dict(l=0, r=0, t=30, b=80),
                legend=dict(orientation="h", yanchor="top", y=-0.22, xanchor="center", x=0.5, title_text=""),
                xaxis=dict(tickangle=-20, showgrid=False, linecolor="#dee2e6"),
                yaxis=dict(showgrid=True, gridcolor=GRID, zeroline=False),
                font=dict(family="Inter, Helvetica, sans-serif", size=12),
            )
            st.plotly_chart(fig_donor, use_container_width=True)

            st.markdown("---")
            st.markdown("#### Enrolled Students — Gender Split by Donor")
            if has_vrm_gender:
                st.caption("En Boys and En Girls columns are available in this dataset.")
                gen_donor_melt = donor_summary[["Donor", "En_Boys", "En_Girls"]].melt(
                    id_vars="Donor", value_vars=["En_Boys", "En_Girls"],
                    var_name="Gender", value_name="Students",
                )
                gen_donor_melt["Gender"] = gen_donor_melt["Gender"].map({"En_Boys": "Boys", "En_Girls": "Girls"})
                fig_gen_enr = px.bar(
                    gen_donor_melt, x="Donor", y="Students", color="Gender", barmode="group",
                    text="Students", color_discrete_map={"Boys": P["teal"], "Girls": P["coral"]},
                )
                fig_gen_enr.update_traces(
                    textposition="outside", texttemplate="%{text:,}",
                    hovertemplate="<b>%{x}</b> · %{fullData.name}: %{y:,}<extra></extra>",
                )
                _layout(fig_gen_enr, height=340, legend_bottom=True, margin=dict(l=0, r=0, t=20, b=60))
                fig_gen_enr.update_layout(xaxis_title="", yaxis_title="Enrolled Students")
                fig_gen_enr.update_xaxes(tickangle=-15, showgrid=False)
                st.plotly_chart(fig_gen_enr, use_container_width=True)
            else:
                st.info("🔍 Gender breakdown (En Boys / En Girls) isn't available in this export.")

            st.markdown("---")
            st.markdown("#### Top States by Active Centres")
            state_centres = (
                df.groupby("State").agg(
                    Centres=("Center name", "nunique"),
                    Enrolled=("Enrolled", "sum"),
                    CLH=("CLH", "sum"),
                    Volunteers=("Volunteer id", "nunique"),
                ).reset_index().sort_values("Centres", ascending=True)
            )
            fig_sc = px.bar(
                state_centres, x="Centres", y="State", orientation="h", text="Centres",
                color="Centres", color_continuous_scale=[P["sky"], P["teal"]],
                hover_data={"Enrolled": ":,", "CLH": ":,", "Volunteers": True},
            )
            fig_sc.update_traces(textposition="outside", marker_line_width=0)
            fig_sc.update_coloraxes(showscale=False)
            _layout(fig_sc, height=max(260, len(state_centres) * 42), margin=dict(l=0, r=60, t=20, b=0))
            fig_sc.update_layout(xaxis_title="Active Centres", yaxis_title="")
            fig_sc.update_xaxes(showgrid=True, gridcolor=GRID)
            fig_sc.update_yaxes(showgrid=False)
            st.plotly_chart(fig_sc, use_container_width=True)

            st.markdown("---")
            st.markdown("#### Class Completion Split by Subject")
            st.caption("🟢 Completed  🟡 Offline (rescheduled / async)  🔴 Cancelled")
            exec_df = (
                df.groupby("Subject_clean")[["Completed", "Offline", "Cancelled"]]
                .sum().reset_index().sort_values("Completed", ascending=False)
            )
            exec_melt = exec_df.melt(
                id_vars="Subject_clean",
                value_vars=["Completed", "Offline", "Cancelled"],
                var_name="Status", value_name="Sessions",
            )
            fig_exec = px.bar(
                exec_melt, x="Sessions", y="Subject_clean", color="Status",
                orientation="h", barmode="stack", text="Sessions",
                color_discrete_map={"Completed": P["green"], "Offline": P["amber"], "Cancelled": P["red"]},
            )
            fig_exec.update_traces(
                textposition="inside", texttemplate="%{text:,}",
                hovertemplate="<b>%{y}</b><br>%{fullData.name}: %{x:,}<extra></extra>",
            )
            _layout(fig_exec, height=max(320, len(exec_df) * 42), legend_bottom=True, margin=dict(l=0, r=0, t=20, b=60))
            fig_exec.update_layout(xaxis_title="Sessions", yaxis_title="")
            fig_exec.update_xaxes(showgrid=True, gridcolor=GRID)
            fig_exec.update_yaxes(showgrid=False)
            st.plotly_chart(fig_exec, use_container_width=True)

    # ═════════════════════════════════════════════════════════════════════════
    # TAB 3 — ACADEMIC HEALTH
    # ═════════════════════════════════════════════════════════════════════════
    with tab_aca:
        if df_raw.empty:
            st.error(f"⚠️ No VRM workbook found for **{period_label}**.")
        elif df.empty:
            st.info(
                "🔍 No data available for the selected filters.\n\n"
                "Try broadening your Donor, State, or Subject selection in the sidebar."
            )
        else:
            st.markdown("#### CLH by Subject")
            clh_subj = df.groupby("Subject_clean")["CLH"].sum().reset_index().sort_values("CLH", ascending=True)
            fig_clh = px.bar(
                clh_subj, x="CLH", y="Subject_clean", orientation="h", text="CLH",
                color="CLH", color_continuous_scale=[P["salmon"], P["coral"]],
            )
            fig_clh.update_traces(
                textposition="outside", texttemplate="%{text:,}", marker_line_width=0,
                hovertemplate="<b>%{y}</b><br>CLH: %{x:,}<extra></extra>",
            )
            fig_clh.update_coloraxes(showscale=False)
            _layout(fig_clh, height=max(300, len(clh_subj) * 40), margin=dict(l=0, r=70, t=20, b=0))
            fig_clh.update_layout(xaxis_title="Child Learning Hours", yaxis_title="")
            fig_clh.update_xaxes(showgrid=True, gridcolor=GRID)
            fig_clh.update_yaxes(showgrid=False)
            st.plotly_chart(fig_clh, use_container_width=True)

            st.markdown("---")
            st.markdown("#### Average Attendance % — State × Subject Heatmap")
            st.caption("Scale clamped 50–100%. White = no sessions for that pairing.")
            heat_df = df.groupby(["State", "Subject_clean"])["Attendance%"].mean().reset_index()
            heat_pivot = heat_df.pivot(index="State", columns="Subject_clean", values="Attendance%").fillna(0)
            sort_order = heat_pivot.replace(0, pd.NA).mean(axis=1).sort_values(ascending=False).index
            heat_pivot = heat_pivot.loc[sort_order]

            fig_heat = px.imshow(
                heat_pivot, color_continuous_scale=["#dfe6e9", P["teal"]],
                aspect="auto", text_auto=".0f", zmin=50, zmax=100,
            )
            fig_heat.update_traces(
                hovertemplate="<b>%{y}</b> · <b>%{x}</b><br>Avg Attendance: %{z:.1f}%<extra></extra>"
            )
            fig_heat.update_layout(
                height=max(300, len(heat_pivot) * 50), plot_bgcolor=BG, paper_bgcolor=BG,
                margin=dict(l=0, r=0, t=20, b=120),
                coloraxis_colorbar=dict(title="Att%", ticksuffix="%", len=0.6, thickness=12),
                font=dict(family="Inter, Helvetica, sans-serif", size=12),
            )
            fig_heat.update_xaxes(tickangle=-40, side="bottom", showgrid=False)
            fig_heat.update_yaxes(showgrid=False)
            st.plotly_chart(fig_heat, use_container_width=True)

            st.markdown("---")
            st.markdown("#### Attendance Distribution Across All Sessions")
            fig_hist = px.histogram(df, x="Attendance%", nbins=25, color_discrete_sequence=[P["violet"]], opacity=0.82)
            fig_hist.update_layout(
                xaxis_title="Attendance %", yaxis_title="Number of Sessions",
                height=240, plot_bgcolor=BG, paper_bgcolor=BG,
                margin=dict(l=0, r=0, t=20, b=0), bargap=0.05,
                font=dict(family="Inter, Helvetica, sans-serif", size=12),
            )
            fig_hist.update_xaxes(showgrid=False)
            fig_hist.update_yaxes(showgrid=True, gridcolor=GRID)
            st.plotly_chart(fig_hist, use_container_width=True)

            st.markdown("---")
            st.markdown("#### 🗂️ Filtered Operational Data")
            st.caption(
                f"**{len(df):,} rows** match current filters · sorted by CLH · "
                "click any column header to re-sort."
            )
            display_cols = [
                "Volunteer name", "Center name", "State", "Donor",
                "Subject_clean", "Registered", "Reg Boys", "Reg Girls",
                "Enrolled", "En Boys", "En Girls",
                "Attendance%", "CLH", "Total hours(Comp+Offline)",
                "Planned", "Completed", "Offline", "Cancelled",
            ]
            available_display = [c for c in display_cols if c in df.columns]
            display_df = df[available_display].rename(columns={
                "Subject_clean":             "Subject",
                "Total hours(Comp+Offline)": "Vol Hrs",
            }).copy()
            display_df["Attendance%"] = display_df["Attendance%"].round(1)
            st.dataframe(
                display_df.sort_values("CLH", ascending=False),
                use_container_width=True, hide_index=True, height=420,
            )

    # ═════════════════════════════════════════════════════════════════════════
    # TAB 4 — DRM CLIENT REPORT
    # ═════════════════════════════════════════════════════════════════════════
    with tab_drm:
        if not drm_data_raw or "sess" not in drm_data_raw or drm_data_raw["sess"].empty:
            st.error(f"⚠️ No DRM file found or DRM data is empty for **{period_label}**.")
        else:
            sess_raw = drm_data_raw["sess"]
            drm_raw  = drm_data_raw["drm"]
            od_raw   = drm_data_raw["od"]

            sess = sess_raw[
                sess_raw["Donor"].isin(sel_drm_donors) &
                sess_raw["State"].isin(sel_drm_states) &
                sess_raw["Subject_clean"].isin(sel_drm_subjects)
            ].copy()
            drm = drm_raw[
                drm_raw["Donor Name"].isin(sel_drm_donors) &
                drm_raw["State"].isin(sel_drm_states)
            ].copy()
            od = od_raw[
                od_raw["Donor"].isin(sel_drm_donors) &
                od_raw["State"].isin(sel_drm_states) &
                od_raw["Subject_clean"].isin(sel_drm_subjects)
            ].copy()

            if sess.empty or drm.empty:
                st.markdown("<br>", unsafe_allow_html=True)
                st.info(
                    "🔍 **No data available for the selected filters.**\n\n"
                    "The combination of Donor, State, and Subject you selected returned no sessions "
                    "or no active centres. Try broadening your selection in the sidebar."
                )
            else:
                drm_unique_centres = drm.drop_duplicates(subset=["Center Name"], keep="last")
                num_states_live    = drm_unique_centres["State"].nunique()
                num_centres_live   = drm_unique_centres["Center Name"].nunique()
                num_donors_live    = drm_unique_centres["Donor Name"].nunique()
                st.markdown(
                    f"""
                    <div style='background:linear-gradient(135deg,#0f8a6e 0%,#185fa5 100%);
                                border-radius:14px;padding:26px 32px;margin-bottom:24px;'>
                        <div style='display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:12px;'>
                            <div>
                                <h2 style='color:white;margin:0;font-size:1.7rem;font-weight:700;letter-spacing:-0.02em;'>
                                    📊 eVidyaloka — Programme Impact Report
                                </h2>
                                <p style='color:rgba(255,255,255,0.82);margin:6px 0 0 0;font-size:0.95em;'>
                                    Donor Relationship Management &nbsp;·&nbsp; Session Analytics
                                    &nbsp;·&nbsp; Centre Performance &nbsp;·&nbsp; {period_label}
                                </p>
                            </div>
                            <div style='display:flex;gap:8px;flex-wrap:wrap;'>
                                <span style='background:rgba(255,255,255,0.15);color:white;border-radius:20px;
                                             padding:5px 14px;font-size:0.78em;font-weight:600;'>{num_centres_live} Centres</span>
                                <span style='background:rgba(255,255,255,0.15);color:white;border-radius:20px;
                                             padding:5px 14px;font-size:0.78em;font-weight:600;'>{num_states_live} States</span>
                                <span style='background:rgba(255,255,255,0.15);color:white;border-radius:20px;
                                             padding:5px 14px;font-size:0.78em;font-weight:600;'>{num_donors_live} Donors</span>
                            </div>
                        </div>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

                total_sessions     = len(sess)
                comp_sessions      = int((sess["Session_status"] == "Completed").sum())
                off_sessions       = int((sess["Session_status"] == "Offline").sum())
                canc_sessions      = int((sess["Session_status"] == "Cancelled").sum())
                total_clh_drm      = int(sess["Present/CLH"].sum())
                avg_att_drm        = sess["Attendance%"].mean()
                total_centres      = drm_unique_centres["Center Name"].nunique()
                drm_total_vols     = sess["Volunteer_id"].nunique() if "Volunteer_id" in sess.columns else 0
                comp_rate          = (comp_sessions + off_sessions) / total_sessions * 100 if total_sessions else 0
                canc_rate          = canc_sessions / total_sessions * 100 if total_sessions else 0
                total_girls        = int(drm_unique_centres["En Girls"].sum())
                total_boys         = int(drm_unique_centres["En Boys"].sum())
                total_enrolled_all = total_boys + total_girls
                girl_pct           = total_girls / total_enrolled_all * 100 if total_enrolled_all else 0
                boy_pct            = 100 - girl_pct
                num_states         = drm_unique_centres["State"].nunique()

                st.markdown("#### 🎯 Programme Snapshot")
                r1c1, r1c2, r1c3, r1c4, r1c5 = st.columns(5)
                r2c1, r2c2, r2c3, r2c4, r2c5 = st.columns(5)

                for col_w, lbl, val, color, sub in [
                    (r1c1, "Active Centres",    f"{total_centres}",    D["teal"],  f"across {num_states} states"),
                    (r1c2, "Active Volunteers", f"{drm_total_vols}",   D["green"], "unique active"),
                    (r1c3, "Total Sessions",    f"{total_sessions:,}", D["blue"],  "planned in period"),
                    (r1c4, "Completed",         f"{comp_sessions:,}",  D["teal"],  f"{comp_rate:.1f}% rate"),
                    (r1c5, "Cancelled",         f"{canc_sessions}",    D["coral"], f"{canc_rate:.1f}% of planned"),
                ]:
                    col_w.markdown(_drm_kpi(lbl, val, color, sub), unsafe_allow_html=True)

                st.markdown("<br>", unsafe_allow_html=True)
                boy_bar, girl_bar = int(boy_pct), int(girl_pct)
                _c_teal, _c_blue, _c_coral = D["teal"], D["blue"], D["coral"]
                gender_card = (
                    f"<div style='background:white;border-radius:12px;padding:18px 14px;"
                    f"border-left:5px solid {_c_teal};text-align:center;"
                    f"box-shadow:0 2px 8px rgba(0,0,0,0.06);'>"
                    f"<div style='font-size:0.68em;color:#636e72;font-weight:700;"
                    f"letter-spacing:0.07em;text-transform:uppercase;margin-bottom:5px;'>Enrolled Students</div>"
                    f"<div style='font-size:1.9rem;font-weight:800;color:{_c_teal};"
                    f"line-height:1.1;font-family:DM Mono,monospace;'>{total_enrolled_all:,}</div>"
                    f"<div style='display:flex;height:6px;border-radius:3px;overflow:hidden;margin:8px 0 5px;'>"
                    f"<div style='width:{boy_bar}%;background:{_c_blue};'></div>"
                    f"<div style='width:{girl_bar}%;background:{_c_coral};'></div>"
                    f"</div>"
                    f"<div style='display:flex;justify-content:center;gap:14px;font-size:0.68em;color:#636e72;'>"
                    f"<span>&#128102; Boys {boy_pct:.0f}%</span><span>&#128103; Girls {girl_pct:.0f}%</span>"
                    f"</div></div>"
                )
                r2c2.markdown(gender_card, unsafe_allow_html=True)

                for col_w, lbl, val, color, sub in [
                    (r2c1, "Total CLH",        f"{total_clh_drm:,}", D["purple"], "child learning hours"),
                    (r2c3, "Avg Attendance",   f"{avg_att_drm:.1f}%", D["amber"], "session attendance"),
                    (r2c4, "Completion Rate",  f"{comp_rate:.1f}%",   D["green"], "completed + offline"),
                    (r2c5, "Offline Sessions", f"{off_sessions}",     D["amber"], f"{(off_sessions/total_sessions*100) if total_sessions else 0:.1f}% of planned"),
                ]:
                    col_w.markdown(_drm_kpi(lbl, val, color, sub), unsafe_allow_html=True)

                st.markdown("<br>", unsafe_allow_html=True)
                st.markdown("---")
                st.markdown("#### 🗺️ State-wise Centres")
                state_enr = (
                    drm_unique_centres.groupby("State").agg(
                        Centres=("Center Name", "nunique"),
                        Enrolled=("Enrolled", "sum"),
                        Boys=("En Boys", "sum"),
                        Girls=("En Girls", "sum"),
                        CLH=("Live_CLH", "sum"),
                        Vols=("Live Volunteers", "sum"),
                    ).reset_index()
                )
                state_enr["Girl%"] = (
                    state_enr["Girls"] / (state_enr["Boys"] + state_enr["Girls"]).replace(0, pd.NA) * 100
                ).round(1).fillna(0)
                state_enr = state_enr.sort_values("Centres", ascending=True)

                st.markdown("##### Centres per state")
                fig_sc = px.bar(
                    state_enr, x="Centres", y="State", orientation="h", text="Centres",
                    color="Centres", color_continuous_scale=[[0, "#cce0f5"], [1, D["blue"]]],
                    hover_data={"Enrolled": ":,", "Vols": True},
                )
                fig_sc.update_traces(
                    textposition="outside", marker_line_width=0,
                    hovertemplate="<b>%{y}</b><br>Centres: %{x}<br>Enrolled: %{customdata[0]:,}<extra></extra>",
                )
                fig_sc.update_coloraxes(showscale=False)
                _layout(fig_sc, height=max(280, len(state_enr) * 34), margin=dict(l=0, r=50, t=10, b=0))
                fig_sc.update_layout(xaxis_title="Centres", yaxis_title="")
                fig_sc.update_xaxes(showgrid=True, gridcolor=GRID)
                fig_sc.update_yaxes(showgrid=False)
                st.plotly_chart(fig_sc, use_container_width=True)

                st.markdown("---")
                st.markdown("#### 📋 State-wise Session Status & Attendance")
                state_sess = (
                    sess.groupby("State").agg(
                        Completed=("Session_status", lambda x: (x == "Completed").sum()),
                        Offline=("Session_status", lambda x: (x == "Offline").sum()),
                        Cancelled=("Session_status", lambda x: (x == "Cancelled").sum()),
                        Attendance=("Attendance%", "mean"),
                        CLH=("Present/CLH", "sum"),
                    ).reset_index()
                )
                state_sess["Total"] = state_sess["Completed"] + state_sess["Offline"] + state_sess["Cancelled"]
                state_sess["Comp%"] = (
                    (state_sess["Completed"] + state_sess["Offline"]) / state_sess["Total"].replace(0, pd.NA) * 100
                ).round(1).fillna(0)
                state_sess = state_sess.sort_values("Total", ascending=True)

                col_ss1, col_ss2 = st.columns([1.5, 1])
                with col_ss1:
                    st.markdown("##### Session status by state")
                    state_melt = state_sess.melt(
                        id_vars=["State", "Attendance"],
                        value_vars=["Completed", "Offline", "Cancelled"],
                        var_name="Status", value_name="Sessions",
                    )
                    fig_sstat = px.bar(
                        state_melt, x="Sessions", y="State", color="Status",
                        barmode="stack", orientation="h", text="Sessions",
                        color_discrete_map={"Completed": D["teal"], "Offline": D["amber"], "Cancelled": D["red"]},
                        category_orders={"State": state_sess["State"].tolist()},
                    )
                    fig_sstat.update_traces(
                        textposition="inside", texttemplate="%{text}",
                        hovertemplate="<b>%{y}</b><br>%{fullData.name}: %{x}<extra></extra>",
                    )
                    _layout(fig_sstat, height=320, legend_bottom=True, margin=dict(l=0, r=0, t=10, b=50))
                    fig_sstat.update_layout(xaxis_title="Sessions", yaxis_title="")
                    fig_sstat.update_xaxes(showgrid=True, gridcolor=GRID)
                    fig_sstat.update_yaxes(showgrid=False)
                    st.plotly_chart(fig_sstat, use_container_width=True)

                with col_ss2:
                    st.markdown("##### Avg attendance % by state")
                    att_sorted = state_sess.sort_values("Attendance", ascending=True)
                    fig_satt = px.bar(
                        att_sorted, x="Attendance", y="State", orientation="h",
                        text=att_sorted["Attendance"].round(1).astype(str) + "%",
                        color="Attendance", color_continuous_scale=["#e17055", D["amber"], D["teal"]],
                        range_color=[60, 100],
                    )
                    fig_satt.update_traces(
                        textposition="outside", marker_line_width=0,
                        hovertemplate="<b>%{y}</b><br>Attendance: %{x:.1f}%<extra></extra>",
                    )
                    fig_satt.update_coloraxes(showscale=False)
                    _layout(fig_satt, height=320, margin=dict(l=0, r=70, t=10, b=0))
                    fig_satt.update_layout(
                        xaxis_title="Avg Attendance %", yaxis_title="",
                        xaxis=dict(range=[50, 115], ticksuffix="%", showgrid=True, gridcolor=GRID),
                    )
                    fig_satt.update_yaxes(showgrid=False)
                    st.plotly_chart(fig_satt, use_container_width=True)

                st.markdown("---")
                st.markdown("#### ❌ Cancellation Reasons")
                if "Cancel_reason" in sess.columns:
                    canc_df = (
                        sess[sess["Session_status"] == "Cancelled"]["Cancel_reason"]
                        .fillna("Not specified").value_counts().reset_index()
                    )
                    canc_df.columns = ["Reason", "Count"]
                    total_canc = canc_df["Count"].sum()
                    if not canc_df.empty:
                        col_ca1, col_ca2 = st.columns([1.2, 1])
                        with col_ca1:
                            fig_canc = px.pie(
                                canc_df, names="Reason", values="Count", hole=0.52,
                                color_discrete_sequence=[D["coral"], D["amber"], D["red"], D["purple"]],
                            )
                            fig_canc.update_traces(
                                texttemplate="<b>%{label}</b><br>%{value}  (%{percent:.0%})",
                                textposition="outside",
                                hovertemplate="<b>%{label}</b><br>Sessions: %{value}<extra></extra>",
                                pull=[0.04] * len(canc_df),
                            )
                            fig_canc.update_layout(
                                height=300, showlegend=False, plot_bgcolor=BG, paper_bgcolor=BG,
                                margin=dict(l=10, r=10, t=20, b=10),
                                annotations=[dict(
                                    text=f"<b>{total_canc}</b><br>cancelled",
                                    x=0.5, y=0.5, font_size=14, showarrow=False,
                                    font=dict(color="#2d3436"),
                                )],
                            )
                            st.plotly_chart(fig_canc, use_container_width=True)
                        with col_ca2:
                            top_reason = canc_df.iloc[0]["Reason"]
                            top_pct = canc_df.iloc[0]["Count"] / total_canc * 100
                            st.markdown("<br>", unsafe_allow_html=True)
                            st.markdown(
                                _insight_box(
                                    f"<b>{top_pct:.0f}%</b> of cancellations are due to <b>{top_reason}</b>. "
                                    "Proactive scheduling support could recover these sessions."
                                ),
                                unsafe_allow_html=True,
                            )
                    else:
                        st.info("No cancellations in the current filter selection.")
                else:
                    st.info("Cancellation reasons are not available in this dataset.")

                st.markdown("---")
                st.markdown("#### 🙋 Volunteer Performance Scorecard")
                if {"Volunteer_id", "Teacher_name", "Session_id"}.issubset(sess.columns):
                    vol_perf = (
                        sess.groupby(["Volunteer_id", "Teacher_name"]).agg(
                            Sessions=("Session_id", "count"),
                            Completed=("Session_status", lambda x: (x == "Completed").sum()),
                            CLH=("Present/CLH", "sum"),
                            Avg_Att=("Attendance%", "mean"),
                            Students=("Total students", "sum"),
                            Subjects=("Subject_clean", lambda x: ", ".join(sorted(x.unique()))),
                        ).reset_index()
                    )
                    vol_perf["Comp %"]  = (vol_perf["Completed"] / vol_perf["Sessions"] * 100).round(1)
                    vol_perf["Avg_Att"] = vol_perf["Avg_Att"].round(1)

                    def _flag(row):
                        if row["Comp %"] < 60:
                            return "🔴 At Risk"
                        if row["Comp %"] < 85:
                            return "🟡 Moderate"
                        return "🟢 Strong"

                    vol_perf["Status"] = vol_perf.apply(_flag, axis=1)
                    vol_display = vol_perf[[
                        "Teacher_name", "Subjects", "Sessions", "Comp %",
                        "Avg_Att", "CLH", "Students", "Status",
                    ]].rename(columns={"Teacher_name": "Volunteer", "Avg_Att": "Att %"}).sort_values("CLH", ascending=False)

                    st.dataframe(
                        vol_display, use_container_width=True, hide_index=True, height=400,
                        column_config={
                            "CLH":    st.column_config.NumberColumn("CLH", format="%d"),
                            "Comp %": st.column_config.ProgressColumn("Comp %", min_value=0, max_value=100, format="%.1f%%"),
                            "Att %":  st.column_config.ProgressColumn("Att %", min_value=0, max_value=100, format="%.1f%%"),
                        },
                    )

                st.markdown("---")
                st.markdown("#### 🗂️ Full Centre Scorecard")
                st.caption(
                    f"All {total_centres} active centres ranked by CLH delivered. &nbsp;"
                    "🟢 ≥ 90% completion &nbsp; 🟡 70–90% &nbsp; 🔴 < 70% &nbsp;|&nbsp; "
                    "Click any column header to re-sort."
                )
                drm_display = drm[[
                    "Center Name", "State", "Donor Name",
                    "Live Volunteers", "Planned", "Completed", "Offline", "Cancelled",
                    "Completion%", "Cancellation%",
                    "Live_CLH", "Enrolled", "En Boys", "En Girls",
                    "Attendance %", "Girl%",
                ]].copy().rename(columns={
                    "Donor Name":      "Donor",
                    "Live Volunteers": "Vols",
                    "Completion%":     "Comp %",
                    "Cancellation%":   "Canc %",
                    "Live_CLH":        "CLH",
                    "Attendance %":    "Att %",
                    "Girl%":           "Girl %",
                })
                drm_display["Att %"]  = drm_display["Att %"].round(1)
                drm_display["Comp %"] = drm_display["Comp %"].round(1)
                drm_display["Girl %"] = drm_display["Girl %"].round(1)
                drm_display["Canc %"] = drm_display["Canc %"].round(1)

                def _comp_status_badge(val):
                    if pd.isna(val):
                        return "⚪ N/A"
                    if val >= 90:
                        return "🟢 ≥ 90%"
                    if val >= 70:
                        return "🟡 70–90%"
                    return "🔴 < 70%"

                drm_display.insert(
                    drm_display.columns.get_loc("Comp %") + 1,
                    "Status",
                    drm_display["Comp %"].apply(_comp_status_badge),
                )
                drm_display = drm_display.sort_values("CLH", ascending=False)

                def _style_comp_col(series):
                    styles = []
                    for val in series:
                        if pd.isna(val):
                            styles.append("")
                        elif val >= 90:
                            styles.append("background-color: #d4edda; color: #155724; font-weight: 700;")
                        elif val >= 70:
                            styles.append("background-color: #fff3cd; color: #856404; font-weight: 700;")
                        else:
                            styles.append("background-color: #f8d7da; color: #721c24; font-weight: 700;")
                    return styles

                def _style_status_col(series):
                    styles = []
                    for val in series:
                        s = str(val)
                        if "🟢" in s:
                            styles.append("background-color: #d4edda; color: #155724; font-weight: 600;")
                        elif "🟡" in s:
                            styles.append("background-color: #fff3cd; color: #856404; font-weight: 600;")
                        elif "🔴" in s:
                            styles.append("background-color: #f8d7da; color: #721c24; font-weight: 600;")
                        else:
                            styles.append("")
                    return styles

                drm_styled = (
                    drm_display.style
                    .apply(_style_comp_col, subset=["Comp %"])
                    .apply(_style_status_col, subset=["Status"])
                )
                st.dataframe(
                    drm_styled, use_container_width=True, hide_index=True, height=520,
                    column_config={
                        "Comp %": st.column_config.NumberColumn("Comp %", format="%.1f%%"),
                        "Att %":  st.column_config.ProgressColumn("Att %", min_value=0, max_value=100, format="%.1f%%"),
                        "CLH":    st.column_config.NumberColumn("CLH", format="%d"),
                        "Girl %": st.column_config.NumberColumn("Girl %", format="%.1f%%"),
                        "Canc %": st.column_config.NumberColumn("Canc %", format="%.1f%%"),
                    },
                )
                st.markdown("<br>", unsafe_allow_html=True)
                st.markdown(
                    f"""<div style='text-align:center;color:#b2bec3;font-size:0.75em;
                        border-top:1px solid #e9ecef;padding-top:12px;margin-top:8px;'>
                        eVidyaloka Programme Impact Report &nbsp;·&nbsp; {period_label}
                        &nbsp;·&nbsp; {total_centres} Active Centres &nbsp;·&nbsp; {total_sessions:,} Sessions
                    </div>""",
                    unsafe_allow_html=True,
                )

    # ═════════════════════════════════════════════════════════════════════════
    # TAB 5 — TOPIC & SUBTOPIC
    # ═════════════════════════════════════════════════════════════════════════
    with tab_top:
        df_topic  = topic_data_raw.get("topic", pd.DataFrame())
        df_canc   = topic_data_raw.get("cancelled", pd.DataFrame())
        df_off    = topic_data_raw.get("offline", pd.DataFrame())
        matched_m = topic_data_raw.get("matched_months", [])
        missing_m = topic_data_raw.get("missing_months", [])

        if matched_m:
            st.caption(f"Loaded Topic & SubTopic workbooks for: **{', '.join(matched_m)}**")
        if missing_m:
            st.warning(f"No Topic workbook found for: {', '.join(missing_m)}")

        if df_topic.empty and df_canc.empty and df_off.empty:
            st.info(
                f"📑 No Topic & SubTopic workbook found for **{period_label}**. "
                f"Place files named like `Topic_April_2026.xlsx` in `{DATA_DIR}`."
            )
        else:
            # Backfill missing/blank Donor values from VRM, DRM, and sibling Topic sheets
            center_donor_ws, center_donor_alnum = _build_center_donor_map(
                df_raw, drm_data_raw, df_topic, df_canc, df_off
            )
            df_topic = _ensure_donor_column(df_topic, center_donor_ws, center_donor_alnum, fill_unmatched="Unknown")
            df_canc  = _ensure_donor_column(df_canc,  center_donor_ws, center_donor_alnum, fill_unmatched="Unknown")
            df_off   = _ensure_donor_column(df_off,   center_donor_ws, center_donor_alnum, fill_unmatched="Unknown")

            topic_filter_candidates = {
                "Donor":   (("Donor", "Donor Name"), ("donorid", "donorcode", "donortype")),
                "State":   (("State", "Center State", "Centre State"), ("volunteer", "residence", "teacher", "student")),
                "Centre":  (("Center Name", "Centre Name", "Center", "School"), ("state", "id", "code", "type", "district", "address")),
                "Subject": (("Subject", "Course"), ("topic", "subtopic", "id", "code")),
                "Grade":   (("Grade", "Class"), ("id", "code", "upgrade")),
                "Topic":   (("Topic", "Topic Name", "Chapter"), ("subtopic", "subchapter", "microtopic", "id", "code", "count")),
            }

            col_donor  = _pick_col_fuzzy(df_topic, *topic_filter_candidates["Donor"])
            col_state  = _pick_col_fuzzy(df_topic, *topic_filter_candidates["State"])
            col_center = _pick_col_fuzzy(df_topic, *topic_filter_candidates["Centre"])
            col_subj   = _pick_col_fuzzy(df_topic, *topic_filter_candidates["Subject"])
            col_grade  = _pick_col_fuzzy(df_topic, *topic_filter_candidates["Grade"])
            col_topic  = _pick_col_fuzzy(df_topic, *topic_filter_candidates["Topic"])
            col_subtop = _pick_col_fuzzy(
                df_topic,
                ("SubTopic", "Sub Topic", "Sub-Topic", "Subtopic Name"),
                exclude=("id", "code", "count"),
            )

            if not col_donor:
                st.caption("ℹ️ Donor column was not found in the selected Topic workbook(s) and could not be matched from VRM/DRM centres.")

            ft, top_selections = _apply_dropdown_multiselect_filters(
                df_topic,
                [
                    ("Donor",   col_donor),
                    ("State",   col_state),
                    ("Centre",  col_center),
                    ("Subject", col_subj),
                    ("Grade",   col_grade),
                    ("Topic",   col_topic),
                ],
                key_prefix="top_flt",
            )

            fcanc = _filter_related_sheet(df_canc, top_selections, topic_filter_candidates)
            foff  = _filter_related_sheet(df_off,  top_selections, topic_filter_candidates)

            unique_topics_cnt    = _clean_series_values(ft[col_topic]).nunique() if col_topic and not ft.empty else 0
            unique_subtopics_cnt = _clean_series_values(ft[col_subtop]).nunique() if col_subtop and not ft.empty else 0

            tk1, tk2, tk3, tk4, tk5 = st.columns(5)
            tk1.markdown(_kpi("Topic Records",    f"{len(ft):,}",            P["teal"],   "filtered rows"),      unsafe_allow_html=True)
            tk2.markdown(_kpi("Unique Topics",    f"{unique_topics_cnt:,}",  P["green"],  "distinct topics"),    unsafe_allow_html=True)
            tk3.markdown(_kpi("Unique SubTopics", f"{unique_subtopics_cnt:,}", P["violet"], "distinct subtopics"), unsafe_allow_html=True)
            tk4.markdown(_kpi("Cancelled Sheet",  f"{len(fcanc):,}",         P["coral"],  "filtered cancelled"), unsafe_allow_html=True)
            tk5.markdown(_kpi("Offline Sheet",    f"{len(foff):,}",          P["amber"],  "filtered offline"),   unsafe_allow_html=True)

            st.markdown("---")

            if not ft.empty:
                tc1, tc2 = st.columns(2)
                with tc1:
                    st.markdown("##### Top 15 Topics Covered")
                    if col_topic:
                        clean_topics = _clean_series_values(ft[col_topic])
                        if clean_topics.empty:
                            st.info(f"ℹ️ No non-empty Topic values found in column `{col_topic}` for the selected filters.")
                        else:
                            top_topics = clean_topics.value_counts().head(15).reset_index()
                            top_topics.columns = ["Topic", "Count"]
                            top_topics = top_topics.sort_values("Count", ascending=True)
                            fig_tt = px.bar(
                                top_topics, x="Count", y="Topic",
                                orientation="h", text="Count",
                                color="Count", color_continuous_scale=[P["sky"], P["teal"]],
                            )
                            fig_tt.update_traces(textposition="outside", marker_line_width=0)
                            fig_tt.update_coloraxes(showscale=False)
                            _layout(fig_tt, height=max(320, len(top_topics) * 28), margin=dict(l=0, r=50, t=10, b=0))
                            fig_tt.update_layout(xaxis_title="Sessions / Records", yaxis_title="")
                            fig_tt.update_xaxes(showgrid=True, gridcolor=GRID)
                            fig_tt.update_yaxes(showgrid=False)
                            st.plotly_chart(fig_tt, use_container_width=True)
                    else:
                        st.info("ℹ️ No Topic column detected in the loaded workbook(s).")

                with tc2:
                    st.markdown("##### Records by Subject")
                    if col_subj:
                        clean_subjects = _clean_series_values(ft[col_subj])
                        if clean_subjects.empty:
                            st.info(f"ℹ️ No non-empty Subject values found in column `{col_subj}` for the selected filters.")
                        else:
                            subj_cnt = clean_subjects.value_counts().reset_index()
                            subj_cnt.columns = ["Subject", "Count"]
                            subj_cnt = subj_cnt.sort_values("Count", ascending=True)
                            fig_ts = px.bar(
                                subj_cnt, x="Count", y="Subject",
                                orientation="h", text="Count",
                                color="Count", color_continuous_scale=[P["mint"], P["green"]],
                            )
                            fig_ts.update_traces(textposition="outside", marker_line_width=0)
                            fig_ts.update_coloraxes(showscale=False)
                            _layout(fig_ts, height=max(320, len(subj_cnt) * 32), margin=dict(l=0, r=50, t=10, b=0))
                            fig_ts.update_layout(xaxis_title="Records", yaxis_title="")
                            fig_ts.update_xaxes(showgrid=True, gridcolor=GRID)
                            fig_ts.update_yaxes(showgrid=False)
                            st.plotly_chart(fig_ts, use_container_width=True)
                    else:
                        st.info("ℹ️ No Subject column detected in the loaded workbook(s).")

                st.markdown("##### Topic & SubTopic Data")
                st.dataframe(ft, use_container_width=True, hide_index=True, height=380)
            else:
                st.info("🔍 No Topic & SubTopic records match the selected filters.")

            if not df_canc.empty:
                with st.expander(f"❌ Cancelled Sessions Sheet ({len(fcanc):,} of {len(df_canc):,} rows)"):
                    if fcanc.empty:
                        st.info("🔍 No Cancelled records match the selected filters.")
                    else:
                        st.dataframe(fcanc, use_container_width=True, hide_index=True, height=300)

            if not df_off.empty:
                with st.expander(f"🟡 Offline Sessions Sheet ({len(foff):,} of {len(df_off):,} rows)"):
                    if foff.empty:
                        st.info("🔍 No Offline records match the selected filters.")
                    else:
                        st.dataframe(foff, use_container_width=True, hide_index=True, height=300)

    # ═════════════════════════════════════════════════════════════════════════
    # TAB 6 — BASELINE ONLY
    # ═════════════════════════════════════════════════════════════════════════
    with tab_bl:
        bl_files = discover_baseline_files(DATA_DIR)

        if not bl_files:
            st.info(
                f"🎯 No Baseline-only workbook found in `{DATA_DIR}` "
                "(expected filenames starting with `BL` or `Baseline`, excluding combined Endline files)."
            )
            uploaded_bl = st.file_uploader(
                "Upload a Baseline Excel workbook (.xlsx)",
                type=["xlsx", "xls"],
                key="bl_upload",
            )
            if uploaded_bl is not None:
                df_bl = pd.read_excel(uploaded_bl)
                df_bl.columns = df_bl.columns.str.strip()
                df_bl = _clean_state_columns(df_bl)
                bl_label = uploaded_bl.name
            else:
                df_bl = pd.DataFrame()
                bl_label = ""
        else:
            bl_names = list(bl_files.keys())
            sel_bl_file = st.selectbox(
                "📄 Select Baseline Workbook",
                options=bl_names,
                index=len(bl_names) - 1,
                key="bl_file_select",
            )
            bl_label = sel_bl_file
            with st.spinner(f"Loading {sel_bl_file}…"):
                df_bl = load_baseline_workbook(bl_files[sel_bl_file])

        if not df_bl.empty:
            bl_donor   = _pick_col_fuzzy(df_bl, ("Donor", "Donor Name"), exclude=("id", "code", "type"))
            bl_state   = _pick_col_fuzzy(df_bl, ("State", "Center State", "Centre State"), exclude=("volunteer", "residence"))
            bl_center  = _pick_col_fuzzy(df_bl, ("Center Name", "Centre Name", "Center", "School"), exclude=("state", "id", "code"))
            bl_subject = _pick_col_fuzzy(df_bl, ("Subject", "Course"), exclude=("id", "code"))
            bl_grade   = _pick_col_fuzzy(df_bl, ("Grade", "Class"), exclude=("id", "code"))
            bl_student = _pick_col_fuzzy(df_bl, ("Student ID", "Student Name", "Student"))

            # Explicitly detect Percentage column ONLY if column genuinely denotes %
            bl_pct = None
            for col in df_bl.columns:
                raw_l = str(col).strip().lower()
                norm_c = re.sub(r"[^a-z0-9]+", "", raw_l)
                if "%" in raw_l or "percent" in norm_c or norm_c.endswith("pct") or norm_c.startswith("pct"):
                    bl_pct = col
                    break

            # Detect Total / Max Marks column
            bl_total = _pick_col_fuzzy(
                df_bl,
                ("Total Marks", "Max Marks", "Maximum Marks", "Full Marks", "Out Of"),
            )

            # Completed section (uploaded file ended mid-expression here)
            non_total_cols = [
                c for c in df_bl.columns
                if c not in (bl_total, bl_pct)
                and not any(
                    excl in re.sub(r"[^a-z0-9]+", "", str(c).lower())
                    for excl in ("total", "max", "full", "outof", "percent", "pct")
                )
            ]

            bl_marks = _pick_col_fuzzy(
                df_bl[non_total_cols] if non_total_cols else df_bl,
                ("Obtained Marks", "Marks Obtained", "Baseline Marks", "BL Marks", "Baseline Score", "BL Score", "Score", "Marks"),
                exclude=("total", "max", "full", "outof", "percent", "pct"),
            )

            st.caption(f"Loaded Baseline workbook: **{bl_label}**")

            fbl, _ = _apply_dropdown_multiselect_filters(
                df_bl,
                [
                    ("Donor",   bl_donor),
                    ("State",   bl_state),
                    ("Centre",  bl_center),
                    ("Subject", bl_subject),
                    ("Grade",   bl_grade),
                ],
                key_prefix="bl_flt",
            )

            if fbl.empty:
                st.info("🔍 No Baseline records match the selected filters.")
            else:
                work_bl = fbl.copy()
                if bl_pct and bl_pct in work_bl.columns:
                    raw_pct = work_bl[bl_pct].astype(str).str.replace("%", "", regex=False).str.strip()
                    pct_vals = pd.to_numeric(raw_pct, errors="coerce")
                    if pct_vals.dropna().between(0, 1).mean() > 0.8 and pct_vals.max() <= 1.0:
                        pct_vals = pct_vals * 100
                    work_bl["_bl_pct"] = pct_vals
                elif bl_marks and bl_total and bl_marks in work_bl.columns and bl_total in work_bl.columns:
                    m_num = pd.to_numeric(work_bl[bl_marks], errors="coerce")
                    t_num = pd.to_numeric(work_bl[bl_total], errors="coerce").replace(0, float("nan"))
                    work_bl["_bl_pct"] = (m_num / t_num * 100).clip(lower=0, upper=100)
                else:
                    work_bl["_bl_pct"] = pd.NA

                marks_num = pd.to_numeric(work_bl[bl_marks], errors="coerce") if bl_marks and bl_marks in work_bl.columns else pd.Series(dtype="float64")
                avg_pct   = pd.to_numeric(work_bl["_bl_pct"], errors="coerce").mean()
                avg_marks = marks_num.mean() if not marks_num.empty else float("nan")
                uniq_stu  = _clean_series_values(work_bl[bl_student]).nunique() if bl_student else 0
                uniq_ctr  = _clean_series_values(work_bl[bl_center]).nunique() if bl_center else 0

                bk1, bk2, bk3, bk4, bk5 = st.columns(5)
                bk1.markdown(_kpi("Baseline Rows",   f"{len(work_bl):,}",                                      P["teal"],   "filtered records"), unsafe_allow_html=True)
                bk2.markdown(_kpi("Unique Students", f"{uniq_stu:,}",                                          P["green"],  "distinct students"), unsafe_allow_html=True)
                bk3.markdown(_kpi("Centres",         f"{uniq_ctr:,}",                                          P["violet"], "distinct centres"), unsafe_allow_html=True)
                bk4.markdown(_kpi("Avg Score %",     f"{avg_pct:.1f}%" if pd.notna(avg_pct) else "N/A",        P["orange"], "mean percentage"), unsafe_allow_html=True)
                bk5.markdown(_kpi("Avg Marks",       f"{avg_marks:.1f}" if pd.notna(avg_marks) else "N/A",     P["amber"],  "mean obtained marks"), unsafe_allow_html=True)

                st.markdown("---")
                if work_bl["_bl_pct"].notna().any():
                    bc1, bc2 = st.columns(2)
                    with bc1:
                        if bl_subject:
                            st.markdown("##### Avg Baseline % by Subject")
                            bl_s = (
                                work_bl.assign(_pct=pd.to_numeric(work_bl["_bl_pct"], errors="coerce"))
                                .dropna(subset=[bl_subject, "_pct"])
                                .groupby(bl_subject)["_pct"].mean()
                                .reset_index().rename(columns={"_pct": "Avg %"})
                                .sort_values("Avg %", ascending=True)
                            )
                            if not bl_s.empty:
                                fig_bls = px.bar(
                                    bl_s, x="Avg %", y=bl_subject, orientation="h",
                                    text=bl_s["Avg %"].round(1).astype(str) + "%",
                                    color="Avg %", color_continuous_scale=[P["sky"], P["teal"]],
                                )
                                fig_bls.update_traces(textposition="outside", marker_line_width=0)
                                fig_bls.update_coloraxes(showscale=False)
                                _layout(fig_bls, height=max(300, len(bl_s) * 32), margin=dict(l=0, r=60, t=10, b=0))
                                fig_bls.update_layout(xaxis_title="Avg Score %", yaxis_title="")
                                fig_bls.update_xaxes(range=[0, 115], ticksuffix="%", showgrid=True, gridcolor=GRID)
                                fig_bls.update_yaxes(showgrid=False)
                                st.plotly_chart(fig_bls, use_container_width=True)
                    with bc2:
                        if bl_state:
                            st.markdown("##### Avg Baseline % by State")
                            bl_st = (
                                work_bl.assign(_pct=pd.to_numeric(work_bl["_bl_pct"], errors="coerce"))
                                .dropna(subset=[bl_state, "_pct"])
                                .groupby(bl_state)["_pct"].mean()
                                .reset_index().rename(columns={"_pct": "Avg %"})
                                .sort_values("Avg %", ascending=True)
                            )
                            if not bl_st.empty:
                                fig_blst = px.bar(
                                    bl_st, x="Avg %", y=bl_state, orientation="h",
                                    text=bl_st["Avg %"].round(1).astype(str) + "%",
                                    color="Avg %", color_continuous_scale=[P["mint"], P["green"]],
                                )
                                fig_blst.update_traces(textposition="outside", marker_line_width=0)
                                fig_blst.update_coloraxes(showscale=False)
                                _layout(fig_blst, height=max(300, len(bl_st) * 32), margin=dict(l=0, r=60, t=10, b=0))
                                fig_blst.update_layout(xaxis_title="Avg Score %", yaxis_title="")
                                fig_blst.update_xaxes(range=[0, 115], ticksuffix="%", showgrid=True, gridcolor=GRID)
                                fig_blst.update_yaxes(showgrid=False)
                                st.plotly_chart(fig_blst, use_container_width=True)

                    st.markdown("##### Baseline Score % Distribution")
                    fig_bl_hist = px.histogram(
                        work_bl.assign(_pct=pd.to_numeric(work_bl["_bl_pct"], errors="coerce")).dropna(subset=["_pct"]),
                        x="_pct", nbins=20, color_discrete_sequence=[P["violet"]], opacity=0.82,
                    )
                    _layout(fig_bl_hist, height=260, margin=dict(l=0, r=0, t=10, b=0))
                    fig_bl_hist.update_layout(xaxis_title="Baseline Score %", yaxis_title="Students / Records", bargap=0.05)
                    st.plotly_chart(fig_bl_hist, use_container_width=True)

                st.markdown("##### Baseline Data")
                st.dataframe(fbl, use_container_width=True, hide_index=True, height=380)


if __name__ == "__main__":
    st.set_page_config(
        page_title="eVidyaloka Operations & Impact Command Center",
        page_icon="🏢",
        layout="wide",
    )
    render_ops_dashboard()
