import ast, tempfile, os, importlib.util
import pandas as pd

# First verify our helper functions and updated logic on synthetic Excel files
code_path = "ops_dashboard_verify.py"

full_code = '''# -*- coding: utf-8 -*-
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
MONTH_FILE_RE = re.compile(r"^(VRM|DRM)_+([A-Za-z]+)_+(\\d{4})\\s*\\.xlsx$", re.IGNORECASE)

# Matches all Topic workbook naming variations in the repository
TOPIC_FILE_RE = re.compile(
    r"^Topics?.*?(January|February|March|April|May|June|July|August|September|October|November|December|"
    r"Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)[_\\-\\s]*(\\d{2}|\\d{4})\\s*\\.xlsx$",
    re.IGNORECASE,
)

# Matches pure Baseline workbooks in DATA_DIR (e.g., BL-Data-1Jun-26Oct26.xlsx, BL_July_2026.xlsx)
BASELINE_ONLY_FILE_RE = re.compile(r"^(BL|Baseline)([_\\-\\s\\.]|$)", re.IGNORECASE)
ENDLINE_COMBINED_RE   = re.compile(r"(^|[_\\-\\s])(EL|Endline)([_\\-\\s\\.]|$)", re.IGNORECASE)

# Matches assessment-related filenames/tokens to prevent Baseline/Endline sheets from leaking into Topic views
ASSESSMENT_NAME_RE = re.compile(
    r"(^|[_\\-\\s\\.])(bl|el|baseline|endline|assessment|assessments|pretest|posttest)([_\\-\\s\\.]|$)",
    re.IGNORECASE,
)

_ASSESSMENT_CORE_COLS = {
    "assessment id",
    "assessment type",
    "assessment taken datetime",
    "assessment date",
    "obtained marks",
    "marks obtained",
    "total marks",
    "max marks",
    "maximum marks",
    "baseline score",
    "baseline marks",
    "bl score",
    "bl marks",
    "endline score",
    "endline marks",
}

_ASSESSMENT_SUPPORT_COLS = {
    "course id",
    "student name",
    "student id",
}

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
        filenames = sorted(os.listdir(data_dir))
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
            stem = os.path.splitext(fname)[0]
            if (
                BASELINE_ONLY_FILE_RE.search(stem)
                or ENDLINE_COMBINED_RE.search(stem)
                or ASSESSMENT_NAME_RE.search(stem)
            ):
                continue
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
    r"(^|[_\\-\\s\\.])(drm|vrm|topic(?:s|[\\s_\\-]*sub[\\s_\\-]*topic)?|sub[\\s_\\-]*topic)([_\\-\\s\\.]|$)",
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
    cleaned = re.sub(r"\\(s\\)", "", str(s).strip().lower())
    cleaned = re.sub(r"[^a-z0-9\\s]+", " ", cleaned)
    return " ".join(cleaned.split())


def _is_assessment_col(col_name: str) -> bool:
    """Return True if `col_name` identifies a Baseline/Endline/Assessment column."""
    nc = _norm_header_text(col_name)
    return nc in _ASSESSMENT_CORE_COLS or "assessment" in nc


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


def _sanitize_topic_df(df_s: pd.DataFrame) -> pd.DataFrame:
    """
    Keep Baseline/Endline assessment tables and columns out of Topic & SubTopic data.
    - Pure assessment sheets (no populated Topic/SubTopic) return an empty DataFrame.
    - Mixed sheets drop assessment-only rows and assessment columns.
    """
    if df_s is None or df_s.empty:
        return pd.DataFrame()

    core_cols = [c for c in df_s.columns if _is_assessment_col(c)]
    if not core_cols:
        return df_s

    topic_cols = [c for c in ("Topic", "SubTopic") if c in df_s.columns]
    has_topic = pd.Series(False, index=df_s.index)
    for c in topic_cols:
        has_topic |= _blank_to_na(df_s[c]).notna()

    # Pure assessment sheet — reject completely
    if len(core_cols) >= 2 and not has_topic.any():
        return pd.DataFrame()

    # Mixed sheet (both Topic and Assessment columns exist in the same Excel tab)
    out = df_s.copy()
    has_assess = pd.Series(False, index=out.index)
    for c in core_cols:
        has_assess |= _blank_to_na(out[c]).notna()

    if has_assess.any():
        out = out.loc[~(has_assess & ~has_topic)].copy()

    out = out.drop(columns=core_cols, errors="ignore")

    for c in list(out.columns):
        if _norm_header_text(c) in _ASSESSMENT_SUPPORT_COLS:
            if _clean_series_values(out[c]).empty:
                out = out.drop(columns=[c])

    return out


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
        ("id", "code", "count", "number", "assessment"),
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
            "assessment",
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
    Excludes cancel, offline, and baseline/endline/assessment sheets and requires
    populated Topic or SubTopic columns before accepting a sheet.
    """
    if not os.path.exists(path):
        return {
            "topic": pd.DataFrame(),
            "cancelled": pd.DataFrame(),
            "offline": pd.DataFrame(),
            "topic_sheet": None,
        }

    with pd.ExcelFile(path) as xl:
        norm_sheets = [(_norm_header_text(s), s) for s in xl.sheet_names]

        def _read_by_keyword(keywords: tuple[str, ...]) -> pd.DataFrame:
            for norm_name, orig_name in norm_sheets:
                if any(k in norm_name for k in keywords):
                    return _read_excel_smart(xl, orig_name)
            return pd.DataFrame()

        def _is_skipped_sheet(norm_name: str) -> bool:
            skip_keywords = (
                "cancel", "offline", "baseline", "endline",
                "assessment", "pretest", "posttest", "marks", "score",
            )
            if any(sk in norm_name for sk in skip_keywords):
                return True
            return bool(re.search(r"\\b(bl|el)\\b", norm_name))

        def _score_topic_df(df_s: pd.DataFrame) -> int:
            if df_s.empty:
                return 0
            has_topic_data = any(
                col in df_s.columns and not _clean_series_values(df_s[col]).empty
                for col in ("Topic", "SubTopic")
            )
            if not has_topic_data:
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

        def _pick_best_sheet(candidates: list[tuple[str, str]]) -> tuple[pd.DataFrame, Optional[str]]:
            best_score = 0
            best_df = pd.DataFrame()
            best_name = None
            for norm_name, orig_name in candidates:
                if any(w in norm_name for w in ("readme", "instruction", "pivot")) and len(candidates) > 1:
                    continue
                cand_df = _sanitize_topic_df(_read_excel_smart(xl, orig_name))
                sc = _score_topic_df(cand_df)
                if sc > best_score:
                    best_score = sc
                    best_df = cand_df
                    best_name = orig_name
            return best_df, best_name

        topic_keywords = ("topic", "subtopic", "sub topic", "curriculum", "syllabus", "lesson")
        non_special = [(n, o) for n, o in norm_sheets if not _is_skipped_sheet(n)]
        named_candidates = [
            (n, o) for n, o in non_special
            if any(tk in n for tk in topic_keywords)
        ]

        topic_df, topic_sheet = _pick_best_sheet(named_candidates)
        if topic_df.empty and non_special:
            topic_df, topic_sheet = _pick_best_sheet(non_special)

        cancelled_df = _read_by_keyword(("cancel",))
        offline_df   = _read_by_keyword(("offline",))

    return {
        "topic":       topic_df,
        "cancelled":   cancelled_df,
        "offline":     offline_df,
        "topic_sheet": topic_sheet,
    }


def load_selected_topic_data(selected_entries: list) -> dict:
    topic_dfs, cancelled_dfs, offline_dfs = [], [], []
    matched_months = []
    missing_months = []
    source_details = []

    for entry in selected_entries:
        topic_path = entry.get("topic")
        if topic_path and os.path.exists(topic_path):
            matched_months.append(entry["label"])
            wb_data = load_topic_workbook(topic_path)
            sheet_used = wb_data.get("topic_sheet")
            if sheet_used:
                source_details.append(
                    f"{entry['label']}: `{os.path.basename(topic_path)}` → `{sheet_used}`"
                )
            for key, container in [
                ("topic", topic_dfs),
                ("cancelled", cancelled_dfs),
                ("offline", offline_dfs),
            ]:
                df_s = wb_data.get(key, pd.DataFrame())
                if not df_s.empty:
                    df_copy = df_s.copy()
                    if key == "topic":
                        df_copy = _sanitize_topic_df(df_copy)
                        if df_copy.empty:
                            continue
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
        "source_details": source_details,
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
    cleaned = re.sub(r"[^A-Za-z&\\-\\.\\s]", " ", str(val))
    cleaned = re.sub(r"\\s+", " ", cleaned).strip()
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
'''

# Test AST parse of the module portion
ast.parse(full_code)
print("AST parse OK!")

# Execute module portion and run unit tests
ns = {}
exec(full_code, ns)

with tempfile.TemporaryDirectory() as tmp:
    # 1. File discovery test
    def touch_xlsx(fname, sheets_dict):
        p = os.path.join(tmp, fname)
        with pd.ExcelWriter(p) as writer:
            for sname, df_s in sheets_dict.items():
                df_s.to_excel(writer, sheet_name=sname, index=False)
        return p

    pure_topic_sep = pd.DataFrame({
        "Center Name": ["School A", "School B"],
        "State": ["Maharashtra", "Karnataka"],
        "Subject": ["Math", "Math"],
        "Grade": [7, 7],
        "Topic": ["Integers", "Statistics"],
        "SubTopic": ["Intro", "Bar Charts"],
    })
    cancelled_sep = pd.DataFrame({
        "Academic Year": ["AY-26-27"],
        "Center Name": ["School A"],
        "State": ["Maharashtra"],
        "Session status": ["Cancelled"],
        "cancel_reason": ["CA not available"],
    })
    baseline_df = pd.DataFrame({
        "Donor": ["CGI", "CGI"],
        "Center Name": ["School A", "School B"],
        "State": ["Maharashtra", "Karnataka"],
        "Subject": ["Math", "Math"],
        "Grade": [7, 7],
        "Assessment Id": [101, 102],
        "Course ID": [1, 1],
        "Assessment Type": ["Baseline", "Baseline"],
        "Student Name": ["Alice", "Bob"],
        "Student ID": ["S1", "S2"],
        "Total Marks": [20, 20],
        "Obtained Marks": [14, 16],
        "Assessment Taken DateTime": ["2026-08-10", "2026-08-11"],
    })
    mixed_df = pd.concat([pure_topic_sep.assign(Donor="CGI"), baseline_df], ignore_index=True)

    touch_xlsx("Topics_September_2026.xlsx", {
        "Baseline": baseline_df,
        "Topic_SubTopic": pure_topic_sep,
        "Cancelled": cancelled_sep,
    })
    touch_xlsx("Topics_August_2026.xlsx", {
        "Sheet1": mixed_df,
    })
    touch_xlsx("Topics_BL_July_2026.xlsx", {
        "Baseline": baseline_df,
    })
    touch_xlsx("Topic_Assessment_October_2026.xlsx", {
        "Sheet1": baseline_df,
    })
    touch_xlsx("BL_July_2026.xlsx", {
        "Baseline": baseline_df,
    })
    touch_xlsx("Topics_June_2026.xlsx", {
        "Sheet1": baseline_df,
    })

    months = ns["discover_monthly_files"](tmp)
    print("Discovered months:", list(months.keys()))
    assert "July 2026" not in months, f"BL topic file should be excluded: {months}"
    assert "October 2026" not in months, f"Assessment topic file should be excluded: {months}"
    assert "September 2026" in months and "August 2026" in months and "June 2026" in months

    entries = [
        {"label": m, "vrm": None, "drm": None, "topic": months[m]["topic"]}
        for m in ("June 2026", "August 2026", "September 2026")
    ]
    res = ns["load_selected_topic_data"](entries)
    print("Result columns:", list(res["topic"].columns))
    print("Row count:", len(res["topic"]))
    print("Source details:", res["source_details"])
    assert "Assessment Id" not in res["topic"].columns
    assert "Total Marks" not in res["topic"].columns
    assert "Obtained Marks" not in res["topic"].columns
    assert "Student Name" not in res["topic"].columns
    assert "Course ID" not in res["topic"].columns
    assert len(res["topic"]) == 4  # 2 from Aug (mixed stripped) + 2 from Sep (Baseline sheet skipped) + 0 from Jun (pure baseline rejected)
    assert len(res["source_details"]) == 2
    assert len(res["cancelled"]) == 1

    # Also test a genuine topic df that happens to have Student Name and NO assessment cols
    t_with_stu = pd.DataFrame({
        "Topic": ["Fractions"],
        "SubTopic": ["Addition"],
        "Student Name": ["Charlie"],
    })
    san = ns["_sanitize_topic_df"](t_with_stu)
    assert "Student Name" in san.columns and len(san) == 1

    # Test Assessment Topic column is NOT renamed to Topic
    assess_topic = pd.DataFrame({
        "Assessment Topic": ["Pretest"],
        "Assessment Id": [1],
        "Total Marks": [10],
        "Obtained Marks": [8],
    })
    std = ns["_standardize_topic_columns"](assess_topic)
    assert "Topic" not in std.columns
    assert ns["_sanitize_topic_df"](std).empty

    print("ALL TESTS PASSED!")
