# -*- coding: utf-8 -*-
"""
ops_dashboard.py
================
Operations & Impact Command Center  —  eVidyaloka VRM
Data source: auto-detected monthly workbooks for VRM, DRM, Topic & SubTopic,
and Baseline assessments from the application directory.

Sheets used (VRM)
─────────────────
  Active VT            — primary operational data (one row per vol-offering)
  Dropped VT           — volunteers who dropped their offering(s)
  Newly Registered VT  — all volunteers who registered in the current period

Sheets used (DRM)
─────────────────
  SESSION DUMP         — session-level log (1 row per session)
  DRM                  — centre-level summary
  DRM1                 — alternate centre summary with total attendance
  Offering Details     — one row per offering (grade × subject × centre)
  Active centers       — centre master with registration data
  New Enrolled student — mid-month new enrolments

Sheets used (Topic)
───────────────────
  Topic-SubTopic       — session topic & subtopic coverage
  Cancelled Sessions   — cancelled session details
  Offline Sessions     — offline session details
"""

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

# Matches all Topic workbook naming variations in the repository, e.g.:
#   Topic_July_2026 .xlsx
#   Topic_SubTopic_Cancelled_Offline_August_2026.xlsx
#   Topic-SubTopic-Cancelled-Offline-June2026.xlsx
#   Topic-Subtopic-CancelledRemarks-Apr26.xlsx
TOPIC_FILE_RE = re.compile(
    r"^Topics?.*?(January|February|March|April|May|June|July|August|September|October|November|December|"
    r"Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)[_\-\s]*(\d{2}|\d{4})\s*\.xlsx$",
    re.IGNORECASE,
)

# Matches Baseline workbooks in DATA_DIR (e.g., BL-Data-1Jun-26Oct26.xlsx,
# BL_July_2026.xlsx, AltenUP-WB-BL-EL-Data-AY25-26.xlsx, etc.)
BASELINE_FILE_RE = re.compile(r"(^|[_\-\s])(BL|Baseline)([_\-\s\.]|$)", re.IGNORECASE)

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
    """Map a month name ('April', 'Apr', ...) to its calendar number (1-12)
    for chronological sorting. Unrecognised names sort first (0)."""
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
    """Return {filename: full_path} for all Baseline Excel workbooks in `data_dir`."""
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
        if BASELINE_FILE_RE.search(fname):
            found[fname] = os.path.join(data_dir, fname)
    return found


def discover_excel_files(data_dir: str, exclude_vrm_drm: bool = True) -> list[str]:
    """Return sorted list of .xlsx/.xls filenames in `data_dir`."""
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
        if exclude_vrm_drm and MONTH_FILE_RE.match(fname):
            continue
        results.append(fname)
    return sorted(results)


# ─────────────────────────────────────────────────────────────────────────────
# QUARTERLY & HALF-YEARLY REPORTING HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def get_quarter_label(month_num: int, year: int) -> str:
    """Financial year quarters:
       Q1 = Apr-Jun
       Q2 = Jul-Sep
       Q3 = Oct-Dec
       Q4 = Jan-Mar
    """
    if month_num in (4, 5, 6):
        return f"Q1 {year} (Apr–Jun)"
    elif month_num in (7, 8, 9):
        return f"Q2 {year} (Jul–Sep)"
    elif month_num in (10, 11, 12):
        return f"Q3 {year} (Oct–Dec)"
    else:
        return f"Q4 {year - 1}-{year} (Jan–Mar)"


def discover_quarterly_files(data_dir: str) -> dict:
    """Group available monthly VRM/DRM/Topic files into financial quarters."""
    monthly = discover_monthly_files(data_dir)
    quarters = {}

    for label, paths in monthly.items():
        month_name, year = label.rsplit(" ", 1)
        month_num = _month_sort_key(month_name)
        year = int(year)

        if month_num == 0:
            continue

        quarter = get_quarter_label(month_num, year)
        if quarter not in quarters:
            quarters[quarter] = []

        quarters[quarter].append({
            "label": label,
            "month": month_num,
            "year": year,
            "vrm": paths["vrm"],
            "drm": paths["drm"],
            "topic": paths["topic"],
        })

    for quarter in quarters:
        quarters[quarter] = sorted(
            quarters[quarter],
            key=lambda x: (x["year"], x["month"])
        )

    return quarters


def get_half_yearly_label(month_num: int, year: int) -> str:
    """Financial year half-years:
       H1 = Apr-Sep
       H2 = Oct-Mar
    """
    if month_num in (4, 5, 6, 7, 8, 9):
        return f"H1 {year} (Apr–Sep)"
    else:
        fy_year = year if month_num in (10, 11, 12) else year - 1
        return f"H2 {fy_year}-{fy_year + 1} (Oct–Mar)"


def discover_half_yearly_files(data_dir: str) -> dict:
    """Group available monthly VRM/DRM/Topic files into financial half-years."""
    monthly = discover_monthly_files(data_dir)
    half_years = {}

    for label, paths in monthly.items():
        month_name, year = label.rsplit(" ", 1)
        month_num = _month_sort_key(month_name)
        year = int(year)

        if month_num == 0:
            continue

        hy_label = get_half_yearly_label(month_num, year)
        if hy_label not in half_years:
            half_years[hy_label] = []

        half_years[hy_label].append({
            "label": label,
            "month": month_num,
            "year": year,
            "vrm": paths["vrm"],
            "drm": paths["drm"],
            "topic": paths["topic"],
        })

    for hy in half_years:
        half_years[hy] = sorted(
            half_years[hy],
            key=lambda x: (x["year"], x["month"])
        )

    return half_years


# ─────────────────────────────────────────────────────────────────────────────
# MULTI-MONTH VRM, DRM & TOPIC COMBINE LOADERS
# ─────────────────────────────────────────────────────────────────────────────

def load_selected_vrm_data(selected_entries: list) -> dict:
    """
    Loads VRM data for multiple selected month entries and concatenates 
    them together across 'active', 'dropped', and 'new_reg' sheets.
    """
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
        "active": pd.concat(active_dfs, ignore_index=True) if active_dfs else pd.DataFrame(),
        "dropped": pd.concat(dropped_dfs, ignore_index=True) if dropped_dfs else pd.DataFrame(),
        "new_reg": pd.concat(new_reg_dfs, ignore_index=True) if new_reg_dfs else pd.DataFrame(),
    }


def load_selected_drm_data(selected_entries: list) -> dict:
    """
    Loads DRM data for multiple selected month entries and concatenates 
    them across all individual DRM sheets.
    """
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
        "drm": pd.concat(drm_dfs, ignore_index=True) if drm_dfs else pd.DataFrame(),
        "ac": pd.concat(ac_dfs, ignore_index=True) if ac_dfs else pd.DataFrame(),
        "od": pd.concat(od_dfs, ignore_index=True) if od_dfs else pd.DataFrame(),
        "ne": pd.concat(ne_dfs, ignore_index=True) if ne_dfs else pd.DataFrame(),
    }


@st.cache_data(show_spinner=False)
def load_topic_workbook(path: str) -> dict:
    """Read Topic-SubTopic, Cancelled Sessions, and Offline Sessions from a Topic workbook."""
    if not os.path.exists(path):
        return {"topic": pd.DataFrame(), "cancelled": pd.DataFrame(), "offline": pd.DataFrame()}

    def _norm(s: str) -> str:
        return " ".join(str(s).strip().lower().replace("_", " ").replace("-", " ").split())

    xl = pd.ExcelFile(path)
    sheet_map = {_norm(s): s for s in xl.sheet_names}

    def _read_matching_sheet(keywords: tuple[str, ...], fallback_first: bool = False) -> pd.DataFrame:
        for norm_name, orig_name in sheet_map.items():
            if any(k in norm_name for k in keywords):
                df_s = pd.read_excel(xl, sheet_name=orig_name)
                df_s.columns = df_s.columns.str.strip()
                return df_s
        if fallback_first and xl.sheet_names:
            df_s = pd.read_excel(xl, sheet_name=xl.sheet_names[0])
            df_s.columns = df_s.columns.str.strip()
            return df_s
        return pd.DataFrame()

    return {
        "topic":     _read_matching_sheet(("topic", "subtopic"), fallback_first=True),
        "cancelled": _read_matching_sheet(("cancel",)),
        "offline":   _read_matching_sheet(("offline",)),
    }


def load_selected_topic_data(selected_entries: list) -> dict:
    """
    Loads Topic workbooks for the selected reporting period entries (Monthly,
    Quarterly, or Half-Yearly) and concatenates them across sheets.
    """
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

    return {
        "topic":          pd.concat(topic_dfs, ignore_index=True) if topic_dfs else pd.DataFrame(),
        "cancelled":      pd.concat(cancelled_dfs, ignore_index=True) if cancelled_dfs else pd.DataFrame(),
        "offline":        pd.concat(offline_dfs, ignore_index=True) if offline_dfs else pd.DataFrame(),
        "matched_months": matched_months,
        "missing_months": missing_months,
    }


@st.cache_data(show_spinner=False)
def load_baseline_workbook(path: str) -> pd.DataFrame:
    """Load Baseline sheet from a workbook on disk."""
    if not os.path.exists(path):
        return pd.DataFrame()
    xl = pd.ExcelFile(path)
    target_sheet = xl.sheet_names[0]
    for s in xl.sheet_names:
        if any(k in s.lower() for k in ("baseline", "bl", "score", "data")):
            target_sheet = s
            break
    df_b = pd.read_excel(xl, sheet_name=target_sheet)
    df_b.columns = df_b.columns.str.strip()
    return df_b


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
    if any(k in r for k in (
        "College", "University", "BMS", "NIT", "IIT", "IIM",
    )):
        return "Academic Institution"
    if any(k in r for k in (
        "Bhumi", "Udaan", "Swabhiman", "Foundation", "NGO",
    )):
        return "NGO / Community Org"
    return "Other"


# ─────────────────────────────────────────────────────────────────────────────
# VRM DATA LOADING
# ─────────────────────────────────────────────────────────────────────────────
@st.cache_data(show_spinner=False)
def load_data(path: str) -> dict:
    if not os.path.exists(path):
        return {}

    xl = pd.ExcelFile(path)

    active = pd.read_excel(xl, sheet_name=_find_sheet(xl, SHEET_ACTIVE))
    active.columns = active.columns.str.strip()

    active.rename(columns={
        "Volunteer ID":               "Volunteer id",
        "Volunteer Name":             "Volunteer name",
        "EV Joined Date":             "Joined(ev)",
        "Volunteer State":            "Residence state",
        "Volunteer City":             "Residence city",
        "Center Name":                "Center name",
        "Center State":               "State",
        "Offering Status":            "Offering status",
        "Total Hours (Comp + Offline)":"Total hours(Comp+Offline)",
        "Attendance %":               "Attendance%",
    }, inplace=True)

    for col in ["State", "Residence state"]:
        if col in active.columns:
            active[col] = (
                active[col].astype(str)
                .str.replace("\u00ac\u00a0", " ", regex=False)
                .str.replace("\u00a0", " ", regex=False)
                .str.replace(r"\s+", " ", regex=True)
                .str.strip()
            )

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

    dropped = pd.read_excel(xl, sheet_name=_find_sheet(xl, SHEET_DROPPED))
    dropped.columns = dropped.columns.str.strip()
    if "State" in dropped.columns:
        dropped["State"] = (
            dropped["State"].astype(str)
            .str.replace("\u00ac\u00a0", " ", regex=False)
            .str.replace("\u00a0", " ", regex=False)
            .str.strip()
        )

    new_reg = pd.read_excel(xl, sheet_name=_find_sheet(xl, SHEET_NEW_REG))
    new_reg.columns = new_reg.columns.str.strip()
    new_reg["Date Joined"] = pd.to_datetime(new_reg["Date Joined"], errors="coerce")
    new_reg["Ref_group"]   = new_reg["Reference"].apply(_group_ref)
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
    "Donor Name":     ["Donor"],
    "Live_CLH":       ["Live CLH"],
    "Attendance %":   ["Live Attendance %"],
}


@st.cache_data(show_spinner=False)
def load_drm_data(path: str) -> dict:
    if not os.path.exists(path):
        return {}

    xl = pd.ExcelFile(path)

    def _fix_state(s):
        return (str(s)
                .replace("\u00ac\u00a0", " ")
                .replace("\u00a0", " ")
                .strip())

    sess = pd.read_excel(xl, sheet_name=_find_sheet(xl, "SESSION DUMP"))
    sess.columns = sess.columns.str.strip()
    sess["Session_start"] = pd.to_datetime(sess["Session_start"], errors="coerce")
    sess["Attendance%"]   = pd.to_numeric(sess["Attendance%"], errors="coerce")
    sess["State"]         = sess["State"].apply(_fix_state)
    sess["Donor"]         = sess["Donor"].fillna("Unknown")
    sess["Subject_clean"] = sess["Subject"].str.strip().map(SUBJECT_NORM_DRM).fillna(sess["Subject"])
    for col in ["Present/CLH", "Total students", "Boys", "Girls"]:
        if col in sess.columns:
            sess[col] = pd.to_numeric(sess[col], errors="coerce").fillna(0).astype(int)
    sess["week"] = sess["Session_start"].dt.to_period("W").astype(str)
    sess["dow"]  = sess["Session_start"].dt.day_name()
    sess["hour"] = sess["Session_start"].dt.hour

    drm = pd.read_excel(xl, sheet_name=_find_sheet(xl, "DRM"))
    drm.columns = drm.columns.str.strip()
    drm = _apply_aliases(drm, DRM_SHEET_ALIASES)
    drm["State"]      = drm["State"].apply(_fix_state)
    drm["Donor Name"] = drm["Donor Name"].fillna("Unknown")
    for col in ["Planned","Scheduled","Completed","Offline","Cancelled",
                "Live Volunteers","Live_CLH","Registered","Reg Boys","Reg Girls",
                "Enrolled","En Boys","En Girls"]:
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

    ac = pd.read_excel(xl, sheet_name=_find_sheet(xl, "Active centers"))
    ac.columns = ac.columns.str.strip()

    od = pd.read_excel(xl, sheet_name=_find_sheet(xl, "Offering Details"))
    od.columns = od.columns.str.strip()
    od["Subject_clean"] = od["Subject"].str.strip().map(SUBJECT_NORM_DRM).fillna(od["Subject"])

    ne = pd.read_excel(xl, sheet_name=_find_sheet(xl, "New Enrolled student"))
    ne.columns = ne.columns.str.strip()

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

        selected_entries = [
            item
            for item in quarter_entries
            if item["label"] in selected_months
        ]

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

        selected_entries = [
            item
            for item in hy_entries
            if item["label"] in selected_months
        ]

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
                _vrm_all_donors   = sorted(df_raw["Donor"].dropna().unique())
                _vrm_all_states   = sorted(df_raw["State"].dropna().unique())
                _vrm_all_subjects = sorted(df_raw["Subject_clean"].dropna().unique())

                sel_donors = st.multiselect(
                    "Donor",
                    options=_vrm_all_donors,
                    default=_vrm_all_donors,
                    placeholder="Type to search donors…",
                    key="ops_donor",
                )

                if sel_donors:
                    _linked_states = sorted(
                        df_raw[df_raw["Donor"].isin(sel_donors)]["State"].dropna().unique()
                    )
                else:
                    _linked_states = _vrm_all_states

                sel_states = st.multiselect(
                    "State (Centre)",
                    options=_linked_states,
                    default=_linked_states,
                    placeholder="Type to search states…",
                    key="ops_state",
                )

                _vmask = pd.Series([True] * len(df_raw), index=df_raw.index)
                if sel_donors:
                    _vmask &= df_raw["Donor"].isin(sel_donors)
                if sel_states:
                    _vmask &= df_raw["State"].isin(sel_states)
                _linked_subjects = sorted(df_raw[_vmask]["Subject_clean"].dropna().unique())

                sel_subjects = st.multiselect(
                    "Subject",
                    options=_linked_subjects,
                    default=_linked_subjects,
                    placeholder="Type to search subjects…",
                    key="ops_subject",
                )

                st.caption(
                    "Filters cascade — selecting a donor narrows available states & subjects. "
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
                _drm_all_donors   = sorted(_sr["Donor"].dropna().unique())
                _drm_all_states   = sorted(_sr["State"].dropna().unique())
                _drm_all_subjects = sorted(_sr["Subject_clean"].dropna().unique())

                sel_drm_donors = st.multiselect(
                    "Donor",
                    options=_drm_all_donors,
                    default=_drm_all_donors,
                    placeholder="Type to search donors…",
                    key="drm_donor",
                )

                if sel_drm_donors:
                    _drm_linked_states = sorted(
                        _sr[_sr["Donor"].isin(sel_drm_donors)]["State"].dropna().unique()
                    )
                else:
                    _drm_linked_states = _drm_all_states

                sel_drm_states = st.multiselect(
                    "State",
                    options=_drm_linked_states,
                    default=_drm_linked_states,
                    placeholder="Type to search states…",
                    key="drm_state",
                )

                _dmask = pd.Series([True] * len(_sr), index=_sr.index)
                if sel_drm_donors:
                    _dmask &= _sr["Donor"].isin(sel_drm_donors)
                if sel_drm_states:
                    _dmask &= _sr["State"].isin(sel_drm_states)
                _drm_linked_subjects = sorted(_sr[_dmask]["Subject_clean"].dropna().unique())

                sel_drm_subjects = st.multiselect(
                    "Subject",
                    options=_drm_linked_subjects,
                    default=_drm_linked_subjects,
                    placeholder="Type to search subjects…",
                    key="drm_subject",
                )

                st.caption(
                    "Filters cascade — selecting a donor narrows available states & subjects. "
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
            total_enrolled      = int(df.drop_duplicates("Center name")["Enrolled"].sum())
            total_vol_hrs       = int(df["Total hours(Comp+Offline)"].sum())
            total_clh           = int(df["CLH"].sum())
            avg_att             = df["Attendance%"].mean()
            avg_att_display     = f"{avg_att:.1f}%" if pd.notna(avg_att) else "N/A"
            completion_rt       = (
                df["Completed"].sum() / df["Planned"].sum() * 100
                if df["Planned"].sum() > 0 else 0
            )

            st.markdown("#### Volunteer Overview")
            kc1, kc2, kc3, kc4 = st.columns(4)
            kc1.markdown(_kpi("Total Volunteers",   f"{total_vols_offering:,}", P["teal"],   "vol-offering rows"),        unsafe_allow_html=True)
            kc2.markdown(_kpi("Unique Volunteers",  f"{unique_vols:,}",         P["green"],  "deduplicated"),             unsafe_allow_html=True)
            kc3.markdown(_kpi("Newly Registered",   f"{new_vols:,}",            P["violet"], "from registrations sheet"), unsafe_allow_html=True)
            kc4.markdown(_kpi("Dropped Volunteers", f"{dropped_vols:,}",        P["coral"],  "from dropped sheet"),       unsafe_allow_html=True)

            st.markdown("<br>", unsafe_allow_html=True)

            ki1, ki2, ki3, ki4, ki5, ki6 = st.columns(6)
            ki1.markdown(_kpi("Active Centres",   f"{active_centres:,}",  P["teal"],   "unique"),              unsafe_allow_html=True)
            ki2.markdown(_kpi("Enrolled Students",f"{total_enrolled:,}",  P["green"],  "total seats"),         unsafe_allow_html=True)
            ki3.markdown(_kpi("Total Vol Hrs",    f"{total_vol_hrs:,}",   P["orange"], "Comp + Offline hrs"),  unsafe_allow_html=True)
            ki4.markdown(_kpi("Total CLH",        f"{total_clh:,}",       P["violet"], "child learning hrs"),  unsafe_allow_html=True)
            ki5.markdown(_kpi("Avg Attendance",   avg_att_display,        P["amber"],  "across sessions"),     unsafe_allow_html=True)
            ki6.markdown(_kpi("Class Completion", f"{completion_rt:.1f}%",P["mint"],   "completed / planned"), unsafe_allow_html=True)

            st.markdown("---")

            st.markdown("#### Volunteer Distribution")
            col_b1, col_b2 = st.columns(2)

            with col_b1:
                st.markdown("##### By Reference / Acquisition Channel")
                ref_data = (
                    vol_df.groupby("Ref_group")["Volunteer id"].nunique()
                    .reset_index()
                    .rename(columns={"Volunteer id": "Volunteers"})
                    .sort_values("Volunteers", ascending=True)
                )
                fig_ref = px.bar(
                    ref_data, x="Volunteers", y="Ref_group",
                    orientation="h", text="Volunteers",
                    color="Ref_group", color_discrete_sequence=SEQ,
                )
                fig_ref.update_traces(
                    textposition="outside", showlegend=False,
                    marker_line_width=0,
                    hovertemplate="<b>%{y}</b><br>Volunteers: %{x:,}<extra></extra>",
                )
                _layout(fig_ref, height=320)
                fig_ref.update_layout(xaxis_title="Volunteers", yaxis_title="", showlegend=False)
                fig_ref.update_xaxes(showgrid=True, gridcolor=GRID)
                fig_ref.update_yaxes(showgrid=False)
                st.plotly_chart(fig_ref, use_container_width=True)

            with col_b2:
                st.markdown("##### By Profession")
                prof_data = (
                    vol_df.groupby("Profession_clean")["Volunteer id"].nunique()
                    .reset_index()
                    .rename(columns={"Volunteer id": "Volunteers"})
                    .sort_values("Volunteers", ascending=False)
                )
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
                        text=f"<b>{unique_vols:,}</b><br>Vols",
                        x=0.5, y=0.5, font_size=15, showarrow=False,
                        font=dict(color="#2d3436"),
                    )],
                )
                st.plotly_chart(fig_prof, use_container_width=True)

            st.markdown("---")

            st.markdown("#### Volunteer Residence — by State")
            res_state = (
                vol_df.groupby("Residence state")["Volunteer id"].nunique()
                .reset_index()
                .rename(columns={"Volunteer id": "Volunteers"})
                .sort_values("Volunteers", ascending=True)
            )
            fig_res = px.bar(
                res_state, x="Volunteers", y="Residence state",
                orientation="h", text="Volunteers",
                color="Volunteers",
                color_continuous_scale=[P["sky"], P["teal"]],
            )
            fig_res.update_traces(
                textposition="outside", marker_line_width=0,
                hovertemplate="<b>%{y}</b><br>Volunteers: %{x:,}<extra></extra>",
            )
            fig_res.update_coloraxes(showscale=False)
            _layout(fig_res, height=max(300, len(res_state) * 28),
                    margin=dict(l=0, r=60, t=20, b=0))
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
                    .reset_index()
                    .rename(columns={"User ID": "New Vols"})
                    .sort_values("YM")
                )
                fig_trend = px.area(
                    monthly, x="YM", y="New Vols",
                    markers=True, color_discrete_sequence=[P["teal"]],
                )
                fig_trend.update_traces(
                    line=dict(width=2.5),
                    marker=dict(size=6, color=P["teal"]),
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
                    .reset_index()
                    .rename(columns={"User ID": "Volunteers"})
                )
                col_g1, col_g2 = st.columns([1, 2])
                with col_g1:
                    fig_gen = px.pie(
                        gen_new, names="Gender", values="Volunteers",
                        hole=0.5,
                        color="Gender",
                        color_discrete_map={"Male": P["teal"], "Female": P["coral"]},
                    )
                    fig_gen.update_traces(
                        texttemplate="<b>%{label}</b><br>%{percent:.1%}",
                        textposition="outside",
                        hovertemplate="<b>%{label}</b><br>Volunteers: %{value:,}<extra></extra>",
                    )
                    fig_gen.update_layout(
                        height=280, showlegend=False,
                        plot_bgcolor=BG, paper_bgcolor=BG,
                        margin=dict(l=10, r=10, t=30, b=10),
                    )
                    st.plotly_chart(fig_gen, use_container_width=True)
                with col_g2:
                    gen_ref = (
                        new_reg[new_reg["Gender"].isin(["Male", "Female"])]
                        .assign(Ref_group=lambda x: x["Reference"].apply(_group_ref))
                        .groupby(["Ref_group", "Gender"])["User ID"].nunique()
                        .reset_index()
                        .rename(columns={"User ID": "Volunteers"})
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
                    _layout(fig_gen_ref, height=280, legend_bottom=False,
                            margin=dict(l=0, r=0, t=30, b=0))
                    fig_gen_ref.update_layout(
                        xaxis_title="Volunteers", yaxis_title="",
                        legend=dict(orientation="h", yanchor="top", y=-0.15,
                                    xanchor="center", x=0.5, title_text=""),
                    )
                    fig_gen_ref.update_xaxes(showgrid=True, gridcolor=GRID)
                    fig_gen_ref.update_yaxes(showgrid=False)
                    st.plotly_chart(fig_gen_ref, use_container_width=True)
            else:
                st.info("Gender data not available in the Newly Registered sheet.")

            st.markdown("---")
            st.markdown("#### Dropped Volunteers — Reason Breakdown")
            st.caption("Source: Dropped VT sheet — volunteers who exited their offering(s).")
            if not dropped.empty and "Reasons" in dropped.columns:
                reason_counts = (
                    dropped["Reasons"].fillna("Not specified")
                    .value_counts().reset_index()
                )
                reason_counts.columns = ["Reason", "Count"]
                fig_drop = px.bar(
                    reason_counts, x="Count", y="Reason",
                    orientation="h", text="Count",
                    color="Count",
                    color_continuous_scale=[P["salmon"], P["red"]],
                )
                fig_drop.update_traces(
                    textposition="outside", marker_line_width=0,
                    hovertemplate="<b>%{y}</b><br>Count: %{x}<extra></extra>",
                )
                fig_drop.update_coloraxes(showscale=False)
                _layout(fig_drop, height=max(220, len(reason_counts) * 42),
                        margin=dict(l=0, r=60, t=20, b=0))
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
                Centres    =("Center name",  "nunique"),
                Enrolled   =("Enrolled",     "sum"),
                CLH        =("CLH",          "sum"),
                Volunteers =("Volunteer id", "nunique"),
                Completed  =("Completed",    "sum"),
                Planned    =("Planned",      "sum"),
            )
            if has_vrm_gender:
                agg_dict["En_Boys"]  = ("En Boys",  "sum")
                agg_dict["En_Girls"] = ("En Girls", "sum")
            donor_summary = df.groupby("Donor").agg(**agg_dict).reset_index()
            donor_summary["Completion %"] = (
                donor_summary["Completed"]
                / donor_summary["Planned"].replace(0, pd.NA) * 100
            ).fillna(0).round(1)
            donor_summary = donor_summary.sort_values("Centres", ascending=False)

            fig_donor = go.Figure()
            fig_donor.add_trace(go.Bar(
                name="Centres", x=donor_summary["Donor"], y=donor_summary["Centres"],
                marker_color=P["teal"], text=donor_summary["Centres"],
                textposition="outside",
                hovertemplate="<b>%{x}</b><br>Centres: %{y}<extra></extra>",
            ))
            fig_donor.add_trace(go.Bar(
                name="Volunteers", x=donor_summary["Donor"], y=donor_summary["Volunteers"],
                marker_color=P["green"], text=donor_summary["Volunteers"],
                textposition="outside",
                hovertemplate="<b>%{x}</b><br>Volunteers: %{y}<extra></extra>",
            ))
            fig_donor.update_layout(
                barmode="group", height=380,
                plot_bgcolor=BG, paper_bgcolor=BG,
                margin=dict(l=0, r=0, t=30, b=80),
                legend=dict(orientation="h", yanchor="top", y=-0.22,
                            xanchor="center", x=0.5, title_text=""),
                xaxis=dict(tickangle=-20, showgrid=False, linecolor="#dee2e6"),
                yaxis=dict(showgrid=True, gridcolor=GRID, zeroline=False),
                font=dict(family="Inter, Helvetica, sans-serif", size=12),
            )
            st.plotly_chart(fig_donor, use_container_width=True)

            col_d1, col_d2 = st.columns(2)
            with col_d1:
                st.markdown("##### Enrolled Students by Donor")
                fig_enr = px.bar(
                    donor_summary.sort_values("Enrolled", ascending=True),
                    x="Enrolled", y="Donor", orientation="h", text="Enrolled",
                    color="Enrolled",
                    color_continuous_scale=[P["lavender"], P["violet"]],
                )
                fig_enr.update_traces(textposition="outside",
                                      texttemplate="%{text:,}", marker_line_width=0)
                fig_enr.update_coloraxes(showscale=False)
                _layout(fig_enr, height=280, margin=dict(l=0, r=70, t=20, b=0))
                fig_enr.update_layout(xaxis_title="Enrolled Students", yaxis_title="")
                fig_enr.update_xaxes(showgrid=True, gridcolor=GRID)
                fig_enr.update_yaxes(showgrid=False)
                st.plotly_chart(fig_enr, use_container_width=True)

            with col_d2:
                st.markdown("##### CLH by Donor")
                fig_clh_d = px.bar(
                    donor_summary.sort_values("CLH", ascending=True),
                    x="CLH", y="Donor", orientation="h", text="CLH",
                    color="CLH",
                    color_continuous_scale=[P["salmon"], P["coral"]],
                )
                fig_clh_d.update_traces(textposition="outside",
                                        texttemplate="%{text:,}", marker_line_width=0)
                fig_clh_d.update_coloraxes(showscale=False)
                _layout(fig_clh_d, height=280, margin=dict(l=0, r=70, t=20, b=0))
                fig_clh_d.update_layout(xaxis_title="Child Learning Hours", yaxis_title="")
                fig_clh_d.update_xaxes(showgrid=True, gridcolor=GRID)
                fig_clh_d.update_yaxes(showgrid=False)
                st.plotly_chart(fig_clh_d, use_container_width=True)

            st.markdown("---")

            st.markdown("#### Enrolled Students — Gender Split by Donor")
            if has_vrm_gender:
                st.caption("En Boys and En Girls columns are available in this dataset.")
                gen_donor_melt = donor_summary[["Donor", "En_Boys", "En_Girls"]].melt(
                    id_vars="Donor", value_vars=["En_Boys", "En_Girls"],
                    var_name="Gender", value_name="Students"
                )
                gen_donor_melt["Gender"] = gen_donor_melt["Gender"].map(
                    {"En_Boys": "Boys", "En_Girls": "Girls"}
                )
                fig_gen_enr = px.bar(
                    gen_donor_melt, x="Donor", y="Students",
                    color="Gender", barmode="group",
                    text="Students",
                    color_discrete_map={"Boys": P["teal"], "Girls": P["coral"]},
                )
                fig_gen_enr.update_traces(
                    textposition="outside", texttemplate="%{text:,}",
                    hovertemplate="<b>%{x}</b> · %{fullData.name}: %{y:,}<extra></extra>",
                )
                _layout(fig_gen_enr, height=340, legend_bottom=True,
                        margin=dict(l=0, r=0, t=20, b=60))
                fig_gen_enr.update_layout(xaxis_title="", yaxis_title="Enrolled Students")
                fig_gen_enr.update_xaxes(tickangle=-15, showgrid=False)
                st.plotly_chart(fig_gen_enr, use_container_width=True)
            else:
                st.info("🔍 Gender breakdown (En Boys / En Girls) isn't available in this export.")

            st.markdown("---")

            st.markdown("#### Top States by Active Centres")
            state_centres = (
                df.groupby("State").agg(
                    Centres    =("Center name",  "nunique"),
                    Enrolled   =("Enrolled",     "sum"),
                    CLH        =("CLH",          "sum"),
                    Volunteers =("Volunteer id", "nunique"),
                ).reset_index()
                .sort_values("Centres", ascending=True)
            )
            fig_sc = px.bar(
                state_centres, x="Centres", y="State",
                orientation="h", text="Centres",
                color="Centres",
                color_continuous_scale=[P["sky"], P["teal"]],
                hover_data={"Enrolled": ":,", "CLH": ":,", "Volunteers": True},
            )
            fig_sc.update_traces(textposition="outside", marker_line_width=0)
            fig_sc.update_coloraxes(showscale=False)
            _layout(fig_sc, height=max(260, len(state_centres) * 42),
                    margin=dict(l=0, r=60, t=20, b=0))
            fig_sc.update_layout(xaxis_title="Active Centres", yaxis_title="")
            fig_sc.update_xaxes(showgrid=True, gridcolor=GRID)
            fig_sc.update_yaxes(showgrid=False)
            st.plotly_chart(fig_sc, use_container_width=True)

            st.markdown("---")

            st.markdown("#### Class Completion Split by Subject")
            st.caption("🟢 Completed  🟡 Offline (rescheduled / async)  🔴 Cancelled")
            exec_df = (
                df.groupby("Subject_clean")[["Completed", "Offline", "Cancelled"]]
                .sum().reset_index()
                .sort_values("Completed", ascending=False)
            )
            exec_melt = exec_df.melt(
                id_vars="Subject_clean",
                value_vars=["Completed", "Offline", "Cancelled"],
                var_name="Status", value_name="Sessions",
            )
            fig_exec = px.bar(
                exec_melt, x="Sessions", y="Subject_clean",
                color="Status", orientation="h", barmode="stack",
                text="Sessions",
                color_discrete_map={
                    "Completed": P["green"],
                    "Offline":   P["amber"],
                    "Cancelled": P["red"],
                },
            )
            fig_exec.update_traces(
                textposition="inside", texttemplate="%{text:,}",
                hovertemplate="<b>%{y}</b><br>%{fullData.name}: %{x:,}<extra></extra>",
            )
            _layout(fig_exec, height=max(320, len(exec_df) * 42),
                    legend_bottom=True, margin=dict(l=0, r=0, t=20, b=60))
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
            clh_subj = (
                df.groupby("Subject_clean")["CLH"].sum()
                .reset_index()
                .sort_values("CLH", ascending=True)
            )
            fig_clh = px.bar(
                clh_subj, x="CLH", y="Subject_clean",
                orientation="h", text="CLH",
                color="CLH",
                color_continuous_scale=[P["salmon"], P["coral"]],
            )
            fig_clh.update_traces(
                textposition="outside", texttemplate="%{text:,}",
                marker_line_width=0,
                hovertemplate="<b>%{y}</b><br>CLH: %{x:,}<extra></extra>",
            )
            fig_clh.update_coloraxes(showscale=False)
            _layout(fig_clh, height=max(300, len(clh_subj) * 40),
                    margin=dict(l=0, r=70, t=20, b=0))
            fig_clh.update_layout(xaxis_title="Child Learning Hours", yaxis_title="")
            fig_clh.update_xaxes(showgrid=True, gridcolor=GRID)
            fig_clh.update_yaxes(showgrid=False)
            st.plotly_chart(fig_clh, use_container_width=True)

            st.markdown("---")

            st.markdown("#### Average Attendance % — State × Subject Heatmap")
            st.caption("Scale clamped 50–100%. White = no sessions for that pairing.")
            heat_df = (
                df.groupby(["State", "Subject_clean"])["Attendance%"]
                .mean().reset_index()
            )
            heat_pivot = (
                heat_df.pivot(index="State", columns="Subject_clean", values="Attendance%")
                .fillna(0)
            )
            sort_order = (
                heat_pivot.replace(0, pd.NA).mean(axis=1)
                .sort_values(ascending=False).index
            )
            heat_pivot = heat_pivot.loc[sort_order]

            fig_heat = px.imshow(
                heat_pivot,
                color_continuous_scale=["#dfe6e9", P["teal"]],
                aspect="auto",
                text_auto=".0f",
                zmin=50, zmax=100,
            )
            fig_heat.update_traces(
                hovertemplate=(
                    "<b>%{y}</b> · <b>%{x}</b><br>"
                    "Avg Attendance: %{z:.1f}%<extra></extra>"
                )
            )
            fig_heat.update_layout(
                height=max(300, len(heat_pivot) * 50),
                plot_bgcolor=BG, paper_bgcolor=BG,
                margin=dict(l=0, r=0, t=20, b=120),
                coloraxis_colorbar=dict(
                    title="Att%", ticksuffix="%", len=0.6, thickness=12,
                ),
                font=dict(family="Inter, Helvetica, sans-serif", size=12),
            )
            fig_heat.update_xaxes(tickangle=-40, side="bottom", showgrid=False)
            fig_heat.update_yaxes(showgrid=False)
            st.plotly_chart(fig_heat, use_container_width=True)

            st.markdown("---")

            st.markdown("#### Attendance Distribution Across All Sessions")
            fig_hist = px.histogram(
                df, x="Attendance%", nbins=25,
                color_discrete_sequence=[P["violet"]], opacity=0.82,
            )
            fig_hist.update_layout(
                xaxis_title="Attendance %", yaxis_title="Number of Sessions",
                height=240,
                plot_bgcolor=BG, paper_bgcolor=BG,
                margin=dict(l=0, r=0, t=20, b=0),
                bargap=0.05,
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
                use_container_width=True,
                hide_index=True,
                height=420,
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
                num_states_live   = drm["State"].nunique()
                num_centres_live  = drm["Center Name"].nunique()
                num_donors_live   = drm["Donor Name"].nunique()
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

                total_sessions = len(sess)
                comp_sessions  = int((sess["Session_status"] == "Completed").sum())
                off_sessions   = int((sess["Session_status"] == "Offline").sum())
                canc_sessions  = int((sess["Session_status"] == "Cancelled").sum())
                total_clh_drm  = int(sess["Present/CLH"].sum())
                total_students = int(drm["Enrolled"].sum())
                avg_att_drm    = sess["Attendance%"].mean()
                total_centres  = drm["Center Name"].nunique()
                drm_total_vols = sess["Volunteer_id"].nunique() if "Volunteer_id" in sess.columns else 0
                comp_rate      = (comp_sessions + off_sessions) / total_sessions * 100 if total_sessions else 0
                canc_rate      = canc_sessions / total_sessions * 100 if total_sessions else 0
                total_girls    = int(drm["En Girls"].sum())
                total_boys     = int(drm["En Boys"].sum())
                total_enrolled_all = total_boys + total_girls
                girl_pct       = total_girls / total_enrolled_all * 100 if total_enrolled_all else 0
                boy_pct        = 100 - girl_pct
                num_states     = drm["State"].nunique()

                st.markdown("#### 🎯 Programme Snapshot")

                r1c1, r1c2, r1c3, r1c4, r1c5 = st.columns(5)
                r2c1, r2c2, r2c3, r2c4, r2c5 = st.columns(5)

                for col_w, lbl, val, color, sub in [
                    (r1c1, "Active Centres",    f"{total_centres}",      D["teal"],   f"across {num_states} states"),
                    (r1c2, "Active Volunteers", f"{drm_total_vols}",     D["green"],  "unique active"),
                    (r1c3, "Total Sessions",    f"{total_sessions:,}",   D["blue"],   "planned in period"),
                    (r1c4, "Completed",         f"{comp_sessions:,}",    D["teal"],   f"{comp_rate:.1f}% rate"),
                    (r1c5, "Cancelled",         f"{canc_sessions}",      D["coral"],  f"{canc_rate:.1f}% of planned"),
                ]:
                    col_w.markdown(_drm_kpi(lbl, val, color, sub), unsafe_allow_html=True)

                st.markdown("<br>", unsafe_allow_html=True)

                boy_bar    = int(boy_pct)
                girl_bar   = int(girl_pct)
                _c_teal    = D["teal"]
                _c_blue    = D["blue"]
                _c_coral   = D["coral"]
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
                    (r2c1, "Total CLH",       f"{total_clh_drm:,}",   D["purple"], "child learning hours"),
                    (r2c3, "Avg Attendance",  f"{avg_att_drm:.1f}%",  D["amber"],  "session attendance"),
                    (r2c4, "Completion Rate", f"{comp_rate:.1f}%",    D["green"],  "completed + offline"),
                    (r2c5, "Offline Sessions",f"{off_sessions}",      D["amber"],  f"{(off_sessions/total_sessions*100) if total_sessions else 0:.1f}% of planned"),
                ]:
                    col_w.markdown(_drm_kpi(lbl, val, color, sub), unsafe_allow_html=True)

                st.markdown("<br>", unsafe_allow_html=True)
                st.markdown("---")

                st.markdown("#### 🗺️ State-wise Centres & Enrolled Students")

                state_enr = (
                    drm.groupby("State").agg(
                        Centres  =("Center Name",    "count"),
                        Enrolled =("Enrolled",       "sum"),
                        Boys     =("En Boys",        "sum"),
                        Girls    =("En Girls",       "sum"),
                        CLH      =("Live_CLH",       "sum"),
                        Vols     =("Live Volunteers","sum"),
                    ).reset_index()
                )
                state_enr["Girl%"] = (
                    state_enr["Girls"] / (state_enr["Boys"] + state_enr["Girls"]).replace(0, pd.NA) * 100
                ).round(1).fillna(0)
                state_enr = state_enr.sort_values("Enrolled", ascending=True)

                col_se1, col_se2 = st.columns(2)

                with col_se1:
                    st.markdown("##### Centres per state")
                    fig_sc = px.bar(
                        state_enr, x="Centres", y="State",
                        orientation="h", text="Centres",
                        color="Centres",
                        color_continuous_scale=[[0, "#cce0f5"], [1, D["blue"]]],
                        hover_data={"Enrolled": ":,", "Vols": True},
                    )
                    fig_sc.update_traces(textposition="outside", marker_line_width=0,
                                         hovertemplate="<b>%{y}</b><br>Centres: %{x}<br>Enrolled: %{customdata[0]:,}<extra></extra>")
                    fig_sc.update_coloraxes(showscale=False)
                    _layout(fig_sc, height=280, margin=dict(l=0, r=50, t=10, b=0))
                    fig_sc.update_layout(xaxis_title="Centres", yaxis_title="")
                    fig_sc.update_xaxes(showgrid=True, gridcolor=GRID)
                    fig_sc.update_yaxes(showgrid=False)
                    st.plotly_chart(fig_sc, use_container_width=True)

                with col_se2:
                    st.markdown("##### Enrolled students per state — boys vs girls")
                    state_gen_melt = state_enr.melt(
                        id_vars="State", value_vars=["Boys","Girls"],
                        var_name="Gender", value_name="Students"
                    )
                    fig_sgen = px.bar(
                        state_gen_melt, x="Students", y="State",
                        color="Gender", barmode="stack", orientation="h",
                        text="Students",
                        color_discrete_map={"Boys": D["blue"], "Girls": D["coral"]},
                    )
                    fig_sgen.update_traces(textposition="inside", texttemplate="%{text:,}",
                                           hovertemplate="<b>%{y}</b> · %{fullData.name}: %{x:,}<extra></extra>")
                    _layout(fig_sgen, height=280, legend_bottom=True, margin=dict(l=0, r=0, t=10, b=50))
                    fig_sgen.update_layout(xaxis_title="Enrolled Students", yaxis_title="")
                    fig_sgen.update_xaxes(showgrid=True, gridcolor=GRID)
                    fig_sgen.update_yaxes(showgrid=False)
                    st.plotly_chart(fig_sgen, use_container_width=True)

                st.markdown("---")

                st.markdown("#### 📋 State-wise Session Status & Attendance")

                state_sess = (
                    sess.groupby("State").agg(
                        Completed =("Session_status", lambda x: (x == "Completed").sum()),
                        Offline   =("Session_status", lambda x: (x == "Offline").sum()),
                        Cancelled =("Session_status", lambda x: (x == "Cancelled").sum()),
                        Attendance=("Attendance%",    "mean"),
                        CLH       =("Present/CLH",    "sum"),
                    ).reset_index()
                )
                state_sess["Total"] = state_sess["Completed"] + state_sess["Offline"] + state_sess["Cancelled"]
                state_sess["Comp%"] = (
                    (state_sess["Completed"] + state_sess["Offline"])
                    / state_sess["Total"].replace(0, pd.NA) * 100
                ).round(1).fillna(0)
                state_sess = state_sess.sort_values("Total", ascending=True)

                col_ss1, col_ss2 = st.columns([1.5, 1])

                with col_ss1:
                    st.markdown("##### Session status by state")
                    state_melt = state_sess.melt(
                        id_vars=["State", "Attendance"],
                        value_vars=["Completed", "Offline", "Cancelled"],
                        var_name="Status", value_name="Sessions"
                    )
                    fig_sstat = px.bar(
                        state_melt, x="Sessions", y="State",
                        color="Status", barmode="stack", orientation="h",
                        text="Sessions",
                        color_discrete_map={
                            "Completed": D["teal"],
                            "Offline":   D["amber"],
                            "Cancelled": D["red"],
                        },
                        category_orders={"State": state_sess["State"].tolist()},
                    )
                    fig_sstat.update_traces(textposition="inside", texttemplate="%{text}",
                                            hovertemplate="<b>%{y}</b><br>%{fullData.name}: %{x}<extra></extra>")
                    _layout(fig_sstat, height=320, legend_bottom=True, margin=dict(l=0, r=0, t=10, b=50))
                    fig_sstat.update_layout(xaxis_title="Sessions", yaxis_title="")
                    fig_sstat.update_xaxes(showgrid=True, gridcolor=GRID)
                    fig_sstat.update_yaxes(showgrid=False)
                    st.plotly_chart(fig_sstat, use_container_width=True)

                with col_ss2:
                    st.markdown("##### Avg attendance % by state")
                    fig_satt = px.bar(
                        state_sess.sort_values("Attendance", ascending=True),
                        x="Attendance", y="State",
                        orientation="h",
                        text=state_sess.sort_values("Attendance", ascending=True)["Attendance"].round(1).astype(str) + "%",
                        color="Attendance",
                        color_continuous_scale=["#e17055", D["amber"], D["teal"]],
                        range_color=[60, 100],
                    )
                    fig_satt.update_traces(textposition="outside", marker_line_width=0,
                                           hovertemplate="<b>%{y}</b><br>Attendance: %{x:.1f}%<extra></extra>")
                    fig_satt.update_coloraxes(showscale=False)
                    _layout(fig_satt, height=320, margin=dict(l=0, r=70, t=10, b=0))
                    fig_satt.update_layout(xaxis_title="Avg Attendance %", yaxis_title="",
                                           xaxis=dict(range=[50, 115], ticksuffix="%", showgrid=True, gridcolor=GRID))
                    fig_satt.update_yaxes(showgrid=False)
                    st.plotly_chart(fig_satt, use_container_width=True)

                st.markdown("---")

                st.markdown("#### ❌ Cancellations & CLH Split")

                col_ca1, col_ca2 = st.columns([1, 1.4])

                with col_ca1:
                    st.markdown("##### Cancellation reasons")
                    if "Cancel_reason" in sess.columns:
                        canc_df = (
                            sess[sess["Session_status"] == "Cancelled"]
                            ["Cancel_reason"].fillna("Not specified")
                            .value_counts().reset_index()
                        )
                        canc_df.columns = ["Reason", "Count"]
                        total_canc = canc_df["Count"].sum()

                        if not canc_df.empty:
                            fig_canc = px.pie(
                                canc_df, names="Reason", values="Count",
                                hole=0.52,
                                color_discrete_sequence=[D["coral"], D["amber"], D["red"], D["purple"]],
                            )
                            fig_canc.update_traces(
                                texttemplate="<b>%{label}</b><br>%{value}  (%{percent:.0%})",
                                textposition="outside",
                                hovertemplate="<b>%{label}</b><br>Sessions: %{value}<extra></extra>",
                                pull=[0.04] * len(canc_df),
                            )
                            fig_canc.update_layout(
                                height=300, showlegend=False,
                                plot_bgcolor=BG, paper_bgcolor=BG,
                                margin=dict(l=10, r=10, t=20, b=10),
                                annotations=[dict(
                                    text=f"<b>{total_canc}</b><br>cancelled",
                                    x=0.5, y=0.5, font_size=14, showarrow=False,
                                    font=dict(color="#2d3436"),
                                )],
                            )
                            st.plotly_chart(fig_canc, use_container_width=True)

                            top_reason = canc_df.iloc[0]["Reason"]
                            top_pct    = canc_df.iloc[0]["Count"] / total_canc * 100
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

                with col_ca2:
                    st.markdown("##### State-wise CLH split")
                    state_donor_clh = (
                        sess.groupby(["State", "Donor"])["Present/CLH"]
                        .sum().reset_index()
                        .rename(columns={"Present/CLH": "CLH"})
                    )
                    state_totals = state_donor_clh.groupby("State")["CLH"].sum().sort_values(ascending=True)
                    state_order  = state_totals.index.tolist()

                    fig_sclh = px.bar(
                        state_donor_clh, x="CLH", y="State",
                        color="Donor", barmode="stack", orientation="h",
                        text="CLH",
                        color_discrete_sequence=[D["blue"], D["teal"], D["purple"], D["amber"], D["gray"]],
                        category_orders={"State": state_order},
                    )
                    fig_sclh.update_traces(
                        texttemplate="%{text:,}", textposition="inside",
                        hovertemplate="<b>%{y}</b> · %{fullData.name}<br>CLH: %{x:,}<extra></extra>",
                    )
                    _layout(fig_sclh, height=300, legend_bottom=True, margin=dict(l=0, r=0, t=10, b=50))
                    fig_sclh.update_layout(xaxis_title="Child Learning Hours", yaxis_title="")
                    fig_sclh.update_xaxes(showgrid=True, gridcolor=GRID)
                    fig_sclh.update_yaxes(showgrid=False)
                    st.plotly_chart(fig_sclh, use_container_width=True)

                st.markdown("---")

                st.markdown("#### 📚 Subject & Grade Analytics")

                col_sg1, col_sg2 = st.columns(2)

                with col_sg1:
                    st.markdown("##### Sessions by subject & grade")
                    if "Grade" in sess.columns and "Session_id" in sess.columns:
                        subj_grade_sess = (
                            sess.groupby(["Subject_clean", "Grade"])["Session_id"]
                            .count().reset_index()
                            .rename(columns={"Session_id": "Sessions"})
                        )
                        pivot_sgs = (
                            subj_grade_sess.pivot(index="Subject_clean", columns="Grade", values="Sessions")
                            .fillna(0)
                        )
                        pivot_sgs = pivot_sgs.loc[pivot_sgs.sum(axis=1).sort_values(ascending=False).index]
                        fig_sgs = px.imshow(
                            pivot_sgs,
                            color_continuous_scale=["#e1f5ee", D["teal"]],
                            aspect="auto", text_auto=".0f",
                        )
                        fig_sgs.update_traces(
                            hovertemplate="<b>%{y}</b> · Grade %{x}<br>Sessions: %{z:.0f}<extra></extra>"
                        )
                        fig_sgs.update_layout(
                            height=300, plot_bgcolor=BG, paper_bgcolor=BG,
                            margin=dict(l=0, r=0, t=20, b=0),
                            coloraxis_showscale=False,
                            xaxis=dict(title="Grade", showgrid=False),
                            yaxis=dict(title="", showgrid=False),
                            font=dict(family="Inter, Helvetica, sans-serif", size=12),
                        )
                        st.plotly_chart(fig_sgs, use_container_width=True)

                with col_sg2:
                    st.markdown("##### Session completion % — subject & grade")
                    if "Grade" in sess.columns and "Session_id" in sess.columns:
                        subj_grade_comp = (
                            sess.groupby(["Subject_clean", "Grade"]).agg(
                                Total    =("Session_id",     "count"),
                                Done     =("Session_status", lambda x: ((x == "Completed") | (x == "Offline")).sum()),
                            ).reset_index()
                        )
                        subj_grade_comp["Comp%"] = (
                            subj_grade_comp["Done"] / subj_grade_comp["Total"].replace(0, pd.NA) * 100
                        ).round(1).fillna(0)
                        pivot_comp = (
                            subj_grade_comp.pivot(index="Subject_clean", columns="Grade", values="Comp%")
                            .fillna(0)
                        )
                        if 'pivot_sgs' in locals():
                            common_idx = [i for i in pivot_sgs.index if i in pivot_comp.index]
                            pivot_comp = pivot_comp.reindex(common_idx)
                        fig_comp = px.imshow(
                            pivot_comp,
                            color_continuous_scale=["#faeeda", D["teal"]],
                            aspect="auto", text_auto=".0f",
                            zmin=0, zmax=100,
                        )
                        fig_comp.update_traces(
                            hovertemplate="<b>%{y}</b> · Grade %{x}<br>Completion: %{z:.1f}%<extra></extra>"
                        )
                        fig_comp.update_layout(
                            height=300, plot_bgcolor=BG, paper_bgcolor=BG,
                            margin=dict(l=0, r=0, t=20, b=0),
                            coloraxis_showscale=False,
                            xaxis=dict(title="Grade", showgrid=False),
                            yaxis=dict(title="", showgrid=False),
                            font=dict(family="Inter, Helvetica, sans-serif", size=12),
                        )
                        st.plotly_chart(fig_comp, use_container_width=True)

                st.markdown("---")

                st.markdown("#### ⏱️ CLH by Subject & Grade")

                col_clh1, col_clh2 = st.columns([1.4, 1])

                with col_clh1:
                    st.markdown("##### CLH heatmap — subject × grade")
                    if "Grade" in sess.columns:
                        subj_grade_clh = (
                            sess.groupby(["Subject_clean", "Grade"])["Present/CLH"]
                            .sum().reset_index()
                            .rename(columns={"Present/CLH": "CLH"})
                        )
                        pivot_clhsg = (
                            subj_grade_clh.pivot(index="Subject_clean", columns="Grade", values="CLH")
                            .fillna(0)
                        )
                        pivot_clhsg = pivot_clhsg.loc[pivot_clhsg.sum(axis=1).sort_values(ascending=False).index]
                        fig_clhsg = px.imshow(
                            pivot_clhsg,
                            color_continuous_scale=["#e6f1fb", D["blue"]],
                            aspect="auto", text_auto=".0f",
                        )
                        fig_clhsg.update_traces(
                            hovertemplate="<b>%{y}</b> · Grade %{x}<br>CLH: %{z:,.0f}<extra></extra>"
                        )
                        fig_clhsg.update_layout(
                            height=300, plot_bgcolor=BG, paper_bgcolor=BG,
                            margin=dict(l=0, r=0, t=20, b=0),
                            coloraxis_showscale=False,
                            xaxis=dict(title="Grade", showgrid=False),
                            yaxis=dict(title="", showgrid=False),
                            font=dict(family="Inter, Helvetica, sans-serif", size=12),
                        )
                        st.plotly_chart(fig_clhsg, use_container_width=True)

                with col_clh2:
                    st.markdown("##### CLH by subject — total")
                    clh_by_subj = (
                        sess.groupby("Subject_clean")["Present/CLH"]
                        .sum().reset_index()
                        .rename(columns={"Present/CLH": "CLH"})
                        .sort_values("CLH", ascending=True)
                    )
                    fig_clhs = px.bar(
                        clh_by_subj, x="CLH", y="Subject_clean",
                        orientation="h", text="CLH",
                        color="CLH",
                        color_continuous_scale=[[0, "#cce0f5"], [1, D["blue"]]],
                    )
                    fig_clhs.update_traces(
                        texttemplate="%{text:,}", textposition="outside",
                        marker_line_width=0,
                        hovertemplate="<b>%{y}</b><br>CLH: %{x:,}<extra></extra>",
                    )
                    fig_clhs.update_coloraxes(showscale=False)
                    _layout(fig_clhs, height=300, margin=dict(l=0, r=70, t=20, b=0))
                    fig_clhs.update_layout(xaxis_title="Child Learning Hours", yaxis_title="")
                    fig_clhs.update_xaxes(showgrid=True, gridcolor=GRID)
                    fig_clhs.update_yaxes(showgrid=False)
                    st.plotly_chart(fig_clhs, use_container_width=True)

                st.markdown("---")

                st.markdown("#### 🙋 Volunteer Performance Scorecard")

                if {"Volunteer_id", "Teacher_name", "Session_id"}.issubset(sess.columns):
                    vol_perf = (
                        sess.groupby(["Volunteer_id", "Teacher_name"]).agg(
                            Sessions  =("Session_id",     "count"),
                            Completed =("Session_status", lambda x: (x == "Completed").sum()),
                            CLH       =("Present/CLH",    "sum"),
                            Avg_Att   =("Attendance%",    "mean"),
                            Students  =("Total students", "sum"),
                            Subjects  =("Subject_clean",  lambda x: ", ".join(sorted(x.unique()))),
                        ).reset_index()
                    )
                    vol_perf["Comp %"]  = (vol_perf["Completed"] / vol_perf["Sessions"] * 100).round(1)
                    vol_perf["Avg_Att"] = vol_perf["Avg_Att"].round(1)

                    def _flag(row):
                        if row["Comp %"] < 60:  return "🔴 At Risk"
                        if row["Comp %"] < 85:  return "🟡 Moderate"
                        return "🟢 Strong"

                    vol_perf["Status"] = vol_perf.apply(_flag, axis=1)
                    vol_display = vol_perf[[
                        "Teacher_name", "Subjects", "Sessions", "Comp %",
                        "Avg_Att", "CLH", "Students", "Status"
                    ]].rename(columns={
                        "Teacher_name": "Volunteer",
                        "Avg_Att":      "Att %",
                    }).sort_values("CLH", ascending=False)

                    st.dataframe(
                        vol_display,
                        use_container_width=True,
                        hide_index=True,
                        height=400,
                        column_config={
                            "CLH":    st.column_config.NumberColumn("CLH",    format="%d"),
                            "Comp %": st.column_config.ProgressColumn(
                                "Comp %", min_value=0, max_value=100, format="%.1f%%"
                            ),
                            "Att %":  st.column_config.ProgressColumn(
                                "Att %",  min_value=0, max_value=100, format="%.1f%%"
                            ),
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
                    "Attendance %", "Girl%"
                ]].copy().rename(columns={
                    "Donor Name":     "Donor",
                    "Live Volunteers":"Vols",
                    "Completion%":    "Comp %",
                    "Cancellation%":  "Canc %",
                    "Live_CLH":       "CLH",
                    "Attendance %":   "Att %",
                    "Girl%":          "Girl %",
                })
                drm_display["Att %"]  = drm_display["Att %"].round(1)
                drm_display["Comp %"] = drm_display["Comp %"].round(1)
                drm_display["Girl %"] = drm_display["Girl %"].round(1)
                drm_display["Canc %"] = drm_display["Canc %"].round(1)
                drm_display = drm_display.sort_values("CLH", ascending=False)

                st.dataframe(
                    drm_display,
                    use_container_width=True,
                    hide_index=True,
                    height=520,
                    column_config={
                        "Comp %": st.column_config.ProgressColumn(
                            "Comp %", min_value=0, max_value=100, format="%.1f%%"
                        ),
                        "Att %":  st.column_config.ProgressColumn(
                            "Att %",  min_value=0, max_value=100, format="%.1f%%"
                        ),
                        "CLH":    st.column_config.NumberColumn("CLH",    format="%d"),
                        "Girl %": st.column_config.NumberColumn("Girl %", format="%.1f%%"),
                        "Canc %": st.column_config.NumberColumn("Canc %", format="%.1f%%"),
                    },
                )

                st.markdown("<br>", unsafe_allow_html=True)
                st.markdown(
                    f"""<div style='text-align:center;color:#b2bec3;font-size:0.75em;
                            padding:16px;border-top:1px solid #dee2e6;margin-top:8px;'>
                        eVidyaloka Programme Impact Report &nbsp;·&nbsp; {period_label}
                        &nbsp;·&nbsp; {total_centres} centres &nbsp;·&nbsp;
                        {drm_total_vols} volunteers &nbsp;·&nbsp;
                        {total_students:,} students &nbsp;·&nbsp;
                        {total_clh_drm:,} child learning hours
                    </div>""",
                    unsafe_allow_html=True,
                )

    # ═════════════════════════════════════════════════════════════════════════
    # TAB 5 — TOPIC & SUBTOPIC ANALYTICS (USES TOP REPORTING PERIOD)
    # ═════════════════════════════════════════════════════════════════════════
    with tab_top:
        st.markdown("### 📑 Topic & SubTopic Analytics Dashboard")
        st.caption(
            f"Showing Topic & SubTopic coverage for **{period_label}** "
            "(controlled by the Reporting Type & Period selector above)."
        )

        topic_df     = topic_data_raw.get("topic", pd.DataFrame())
        cancelled_df = topic_data_raw.get("cancelled", pd.DataFrame())
        offline_df   = topic_data_raw.get("offline", pd.DataFrame())
        missing_m    = topic_data_raw.get("missing_months", [])

        if missing_m and not topic_df.empty:
            st.info(
                "ℹ️ Topic workbooks were not found for: " + ", ".join(missing_m)
            )

        if topic_df.empty:
            found_excel = discover_excel_files(DATA_DIR, exclude_vrm_drm=True)
            st.error(
                f"⚠️ No Topic & SubTopic workbook found for **{period_label}** in `{DATA_DIR}`."
            )
            if found_excel:
                st.caption("Other Excel files currently detected in folder: " + ", ".join(f"`{f}`" for f in found_excel))
        else:
            def _find_topic_col(df_check, candidates):
                lower_map = {c.lower().strip().replace(" ", "_"): c for c in df_check.columns}
                for cand in candidates:
                    key = cand.lower().strip().replace(" ", "_")
                    if key in lower_map:
                        return lower_map[key]
                return None

            state_col      = _find_topic_col(topic_df, ["state", "center_state"])
            subject_col    = _find_topic_col(topic_df, ["subject", "subject_name"])
            grade_col      = _find_topic_col(topic_df, ["grade", "class"])
            topic_col      = _find_topic_col(topic_df, ["topic_name", "topic"])
            subtopic_col   = _find_topic_col(topic_df, ["sub_topic_name", "subtopic_name", "sub_topic", "subtopic"])
            center_id_col  = _find_topic_col(topic_df, ["center_id", "centre_id"])
            center_nm_col  = _find_topic_col(topic_df, ["center_name", "centre_name", "center"])

            # ── IN-TAB FILTERS ──────────────────────────────────────────────
            with st.expander("📊 Topic Filters", expanded=True):
                fc1, fc2, fc3 = st.columns(3)

                with fc1:
                    st_opts = sorted(topic_df[state_col].dropna().astype(str).unique()) if state_col else []
                    t_state_filter = st.multiselect("State", st_opts, key="tab5_state")

                state_df = (
                    topic_df[topic_df[state_col].astype(str).isin(t_state_filter)]
                    if t_state_filter and state_col else topic_df.copy()
                )

                with fc2:
                    sub_opts = sorted(state_df[subject_col].dropna().astype(str).unique()) if subject_col else []
                    t_subject_filter = st.multiselect("Subject", sub_opts, key="tab5_subject")

                subject_df = (
                    state_df[state_df[subject_col].astype(str).isin(t_subject_filter)]
                    if t_subject_filter and subject_col else state_df.copy()
                )

                with fc3:
                    grd_opts = sorted(subject_df[grade_col].dropna().astype(str).unique()) if grade_col else []
                    t_grade_filter = st.multiselect("Grade", grd_opts, key="tab5_grade")

                filtered_topic_df = (
                    subject_df[subject_df[grade_col].astype(str).isin(t_grade_filter)]
                    if t_grade_filter and grade_col else subject_df.copy()
                )

            # ── KPI METRICS ─────────────────────────────────────────────────
            total_sessions   = len(filtered_topic_df)
            unique_topics    = filtered_topic_df[topic_col].nunique() if topic_col else 0
            unique_subtopics = filtered_topic_df[subtopic_col].nunique() if subtopic_col else 0
            unique_centers   = (
                filtered_topic_df[center_id_col].nunique() if center_id_col
                else filtered_topic_df[center_nm_col].nunique() if center_nm_col
                else 0
            )

            col1, col2, col3, col4 = st.columns(4)
            col1.metric("Total Sessions", f"{total_sessions:,}")
            col2.metric("Unique Topics", f"{unique_topics:,}")
            col3.metric("Unique Subtopics", f"{unique_subtopics:,}")
            col4.metric("Active Centers", f"{unique_centers:,}")

            st.markdown("---")
            top_tab1, top_tab2, top_tab3 = st.tabs([
                "📋 Topic Analysis", "❌ Cancelled Sessions", "⏸️ Offline Sessions"
            ])

            with top_tab1:
                if topic_col:
                    st.subheader("Top Topics")
                    topic_summary = (
                        filtered_topic_df.groupby(topic_col).size()
                        .reset_index(name="Sessions")
                        .sort_values("Sessions", ascending=False).head(20)
                    )
                    fig = px.bar(
                        topic_summary, x="Sessions", y=topic_col,
                        orientation="h", title="Top 20 Topics"
                    )
                    st.plotly_chart(fig, use_container_width=True)

                if subtopic_col:
                    st.subheader("Top Sub Topics")
                    subtopic_summary = (
                        filtered_topic_df.groupby(subtopic_col).size()
                        .reset_index(name="Sessions")
                        .sort_values("Sessions", ascending=False).head(20)
                    )
                    fig2 = px.bar(
                        subtopic_summary, x="Sessions", y=subtopic_col,
                        orientation="h", title="Top 20 Sub Topics"
                    )
                    st.plotly_chart(fig2, use_container_width=True)

                if subject_col:
                    st.subheader("Subject Distribution")
                    subject_chart = filtered_topic_df.groupby(subject_col).size().reset_index(name="Count")
                    fig3 = px.pie(subject_chart, names=subject_col, values="Count")
                    st.plotly_chart(fig3, use_container_width=True)

                if "Source Month" in filtered_topic_df.columns and filtered_topic_df["Source Month"].nunique() > 1:
                    st.subheader("Sessions by Reporting Month")
                    month_summary = filtered_topic_df.groupby("Source Month").size().reset_index(name="Sessions")
                    fig_month = px.bar(month_summary, x="Source Month", y="Sessions", title="Topic Sessions by Month")
                    st.plotly_chart(fig_month, use_container_width=True)

            with top_tab2:
                st.subheader("Cancelled Session Analysis")
                if not cancelled_df.empty:
                    st.metric("Total Cancelled Sessions", f"{len(cancelled_df):,}")
                    cancel_reason_col = _find_topic_col(cancelled_df, ["cancel_reason", "reason"])
                    if cancel_reason_col:
                        cancel_chart = (
                            cancelled_df.groupby(cancel_reason_col).size()
                            .reset_index(name="Count")
                            .sort_values("Count", ascending=False).head(15)
                        )
                        fig4 = px.bar(
                            cancel_chart, x="Count", y=cancel_reason_col,
                            orientation="h", title="Cancellation Reasons"
                        )
                        st.plotly_chart(fig4, use_container_width=True)
                    canc_state_col = _find_topic_col(cancelled_df, ["state", "center_state"])
                    if canc_state_col:
                        state_cancel = (
                            cancelled_df.groupby(canc_state_col).size()
                            .reset_index(name="Count")
                            .sort_values("Count", ascending=False)
                        )
                        fig5 = px.bar(
                            state_cancel, x=canc_state_col, y="Count",
                            title="Cancelled Sessions by State"
                        )
                        st.plotly_chart(fig5, use_container_width=True)
                else:
                    st.info("No cancelled sessions data found in the selected workbook(s).")

            with top_tab3:
                st.subheader("Offline Session Analysis")
                if not offline_df.empty:
                    st.metric("Total Offline Sessions", f"{len(offline_df):,}")
                    offline_reason_col = _find_topic_col(offline_df, ["offline_reason", "reason"])
                    if offline_reason_col:
                        offline_reason = (
                            offline_df.groupby(offline_reason_col).size()
                            .reset_index(name="Count")
                            .sort_values("Count", ascending=False)
                        )
                        fig6 = px.bar(
                            offline_reason, x="Count", y=offline_reason_col,
                            orientation="h", title="Offline Reasons"
                        )
                        st.plotly_chart(fig6, use_container_width=True)
                    off_state_col = _find_topic_col(offline_df, ["state", "center_state"])
                    if off_state_col:
                        state_offline = (
                            offline_df.groupby(off_state_col).size()
                            .reset_index(name="Count")
                            .sort_values("Count", ascending=False)
                        )
                        fig7 = px.bar(
                            state_offline, x=off_state_col, y="Count",
                            title="Offline Sessions by State"
                        )
                        st.plotly_chart(fig7, use_container_width=True)
                else:
                    st.info("No offline sessions data found in the selected workbook(s).")

            st.markdown("---")
            period_slug = re.sub(r"[^A-Za-z0-9]+", "_", period_label).strip("_")
            st.download_button(
                "📥 Download Filtered Topic Data",
                filtered_topic_df.to_csv(index=False),
                file_name=f"filtered_topic_data_{period_slug}.csv",
                mime="text/csv",
                key="download_topic_csv",
            )

    # ═════════════════════════════════════════════════════════════════════════
   # ═════════════════════════════════════════════════════════════════════════
    # TAB 6 — BASELINE ONLY METRICS (R.I.S.E. EDITION)
    # ═════════════════════════════════════════════════════════════════════════
  # ═════════════════════════════════════════════════════════════════════════
    # TAB 6 — BASELINE ONLY METRICS (R.I.S.E. EDITION)
    # ═════════════════════════════════════════════════════════════════════════
    with tab_bl:
        st.markdown("### 🎯 Baseline-Only Impact Metrics")
        st.caption(
            "Select Baseline workbook(s), state(s), subject(s), and grade(s) from the application folder. "
            "Evaluates Baseline performance using the R.I.S.E. framework (Reviving, Initiating, Shaping, Evolving)."
        )

        RISE_COLORS = {
            "Reviving":   "#f27c48",
            "Initiating": "#0094c9",
            "Shaping":    "#00964d",
            "Evolving":   "#ed1c2d",
        }
        RISE_ORDER = ["Reviving", "Initiating", "Shaping", "Evolving"]

        bl_files_map = discover_baseline_files(DATA_DIR)

        if not bl_files_map:
            st.warning(
                f"⚠️ No Baseline Excel files found in `{DATA_DIR}`. "
                "Add files containing `BL` or `Baseline` in the filename (e.g., `BL-Data-1Jun-26Oct26.xlsx`)."
            )
        else:
            def _pick_col(df_check, candidates):
                lower_map = {c.lower().strip(): c for c in df_check.columns}
                for cand in candidates:
                    if cand.lower() in lower_map:
                        return lower_map[cand.lower()]
                return None

            bl_file_names = list(bl_files_map.keys())
            default_bl_files = (
                [f for f in bl_file_names if "1jun" in f.lower() or "bl-data" in f.lower()]
                or [bl_file_names[0]]
            )

            # ── 4-Column Filter Bar: Workbook | State | Subject | Grade ──────
            flt_col1, flt_col2, flt_col3, flt_col4 = st.columns(4)

            with flt_col1:
                selected_bl_files = st.multiselect(
                    "📂 Select Baseline Workbook(s)",
                    options=bl_file_names,
                    default=default_bl_files,
                    key="bl_selected_files",
                    placeholder="Select workbook(s)…",
                )

            if not selected_bl_files:
                st.info("👆 Select at least one Baseline workbook above to view metrics.")
            else:
                bl_frames = []
                for fname in selected_bl_files:
                    df_part = load_baseline_workbook(bl_files_map[fname])
                    if not df_part.empty:
                        df_part = df_part.copy()
                        df_part["_source_file"] = fname
                        bl_frames.append(df_part)

                bl_raw = pd.concat(bl_frames, ignore_index=True) if bl_frames else pd.DataFrame()

                if bl_raw.empty:
                    st.error("⚠️ The selected Baseline workbook(s) are empty.")
                else:
                    col_state   = _pick_col(bl_raw, ["State", "Center State", "Centre State"])
                    col_subject = _pick_col(bl_raw, ["Subject", "Subject Name"])
                    col_grade   = _pick_col(bl_raw, ["Grade", "Class", "Std", "Standard"])

                    # Normalise State, Subject & Grade text for clean filtering
                    if col_state:
                        bl_raw[col_state] = (
                            bl_raw[col_state].astype(str)
                            .str.replace("\u00ac\u00a0", " ", regex=False)
                            .str.replace("\u00a0", " ", regex=False)
                            .str.replace(r"\s+", " ", regex=True)
                            .str.strip()
                            .replace({"nan": "Unknown", "": "Unknown"})
                        )
                    if col_subject:
                        bl_raw[col_subject] = (
                            bl_raw[col_subject].astype(str).str.strip()
                            .replace({"nan": "Unknown", "": "Unknown"})
                        )
                    if col_grade:
                        bl_raw[col_grade] = (
                            bl_raw[col_grade].astype(str)
                            .str.replace(r"\.0$", "", regex=True)
                            .str.strip()
                            .replace({"nan": "Unknown", "": "Unknown"})
                        )

                    # Filter 2: State
                    with flt_col2:
                        if col_state:
                            available_bl_states = sorted(bl_raw[col_state].dropna().unique())
                            selected_bl_states = st.multiselect(
                                "🗺️ Select State(s)",
                                options=available_bl_states,
                                default=available_bl_states,
                                key="bl_manual_states",
                                placeholder="Select state(s)…",
                            )
                        else:
                            selected_bl_states = []

                    bl_step1 = (
                        bl_raw[bl_raw[col_state].isin(selected_bl_states)].copy()
                        if (col_state and selected_bl_states)
                        else (pd.DataFrame() if col_state else bl_raw.copy())
                    )

                    # Filter 3: Subject (cascades from State)
                    with flt_col3:
                        if col_subject and not bl_step1.empty:
                            available_bl_subjects = sorted(bl_step1[col_subject].dropna().unique())
                            selected_bl_subjects = st.multiselect(
                                "📚 Select Subject(s)",
                                options=available_bl_subjects,
                                default=available_bl_subjects,
                                key="bl_manual_subjects",
                                placeholder="Select subject(s)…",
                            )
                        else:
                            selected_bl_subjects = []

                    bl_step2 = (
                        bl_step1[bl_step1[col_subject].isin(selected_bl_subjects)].copy()
                        if (col_subject and selected_bl_subjects)
                        else (pd.DataFrame() if col_subject else bl_step1.copy())
                    )

                    # Filter 4: Grade (cascades from State & Subject, sorted numerically)
                    with flt_col4:
                        if col_grade and not bl_step2.empty:
                            available_bl_grades = sorted(
                                bl_step2[col_grade].dropna().unique(),
                                key=lambda x: int(x) if str(x).isdigit() else 99,
                            )
                            selected_bl_grades = st.multiselect(
                                "🎓 Select Grade(s)",
                                options=available_bl_grades,
                                default=available_bl_grades,
                                key="bl_manual_grades",
                                placeholder="Select grade(s)…",
                            )
                        else:
                            selected_bl_grades = []

                    if col_state and not selected_bl_states:
                        st.warning("⚠️ Please select at least one state to display Baseline metrics.")
                    elif col_subject and not selected_bl_subjects:
                        st.warning("⚠️ Please select at least one subject to display Baseline metrics.")
                    elif col_grade and not selected_bl_grades:
                        st.warning("⚠️ Please select at least one grade to display Baseline metrics.")
                    else:
                        bl_raw = bl_step2
                        if col_grade:
                            bl_raw = bl_raw[bl_raw[col_grade].isin(selected_bl_grades)].copy()

                        # ── Resolve Score & Obtained Marks ───────────────────
                        col_score = _pick_col(bl_raw, [
                            "Baseline%", "Baseline %", "BL%", "BL %",
                            "Baseline Score", "Score%", "Score %",
                            "Percentage", "Marks %"
                        ])
                        col_total_marks = _pick_col(bl_raw, [
                            "Total Marks", "Maximum Marks", "Max Marks",
                            "Total Score", "Maximum Score"
                        ])
                        col_obtained_marks = _pick_col(bl_raw, [
                            "Obtained Marks", "Marks Obtained",
                            "Marks Scored", "Obtained Score", "Score Obtained"
                        ])

                        if col_score is None:
                            if col_total_marks and col_obtained_marks:
                                total_marks = pd.to_numeric(bl_raw[col_total_marks], errors="coerce")
                                obtained_marks = pd.to_numeric(bl_raw[col_obtained_marks], errors="coerce")
                                bl_raw["Baseline %"] = (
                                    obtained_marks.div(total_marks.where(total_marks > 0)) * 100
                                )
                                col_score = "Baseline %"
                            else:
                                st.error(
                                    "Could not identify Baseline percentage or "
                                    "Total Marks and Obtained Marks columns."
                                )
                                st.write("Available columns:", bl_raw.columns.tolist())
                                st.stop()

                        bl_raw[col_score] = pd.to_numeric(bl_raw[col_score], errors="coerce")
                        bl_raw = bl_raw.dropna(subset=[col_score])

                        if bl_raw.empty:
                            st.error("⚠️ No valid numeric Baseline scores found for the selected filters.")
                        else:
                            col_student = _pick_col(bl_raw, ["Student ID", "Student Name", "Child ID", "Learner ID", "Name"])
                            col_center  = _pick_col(bl_raw, ["Center Name", "Centre Name", "Center", "Centre", "School"])
                            col_gender  = _pick_col(bl_raw, ["Gender", "Sex"])
                            col_cat     = _pick_col(bl_raw, ["Category", "Rubrics", "RISE", "R.I.S.E"])

                            bl_df = bl_raw.copy()
                            bl_df["_score"] = bl_df[col_score]

                            # ── Resolve R.I.S.E. Category (Matches app.py) ───
                            def _auto_rise(pct_series: pd.Series) -> pd.Series:
                                return pd.cut(
                                    pct_series.fillna(0),
                                    bins=[-1, 25, 50, 75, 101],
                                    labels=RISE_ORDER,
                                ).astype(str)

                            if col_cat:
                                bl_df["RISE_Category"] = bl_df[col_cat].astype(str).str.strip().str.title()
                                invalid_mask = ~bl_df["RISE_Category"].isin(RISE_ORDER)
                                if invalid_mask.any():
                                    bl_df.loc[invalid_mask, "RISE_Category"] = _auto_rise(
                                        bl_df.loc[invalid_mask, "_score"]
                                    )
                            else:
                                bl_df["RISE_Category"] = _auto_rise(bl_df["_score"])

                            bl_df["RISE_Category"] = pd.Categorical(
                                bl_df["RISE_Category"], categories=RISE_ORDER, ordered=True
                            )

                            # ── BL Score Mean Calculation (Matches app.py) ───
                            if col_obtained_marks:
                                bl_df["_obtained"] = pd.to_numeric(bl_df[col_obtained_marks], errors="coerce")
                                bl_mean_val = bl_df["_obtained"].mean()
                                bl_mean_display = f"{bl_mean_val:.2f}" if pd.notna(bl_mean_val) else f"{bl_df['_score'].mean():.1f}%"
                                bl_mean_sub = "obtained marks mean"
                            else:
                                bl_mean_display = f"{bl_df['_score'].mean():.1f}%"
                                bl_mean_sub = "percentage mean"

                            # ── KPI Strip (Retaining BL Score Mean) ──────────
                            n_assessed   = bl_df[col_student].nunique() if col_student else len(bl_df)
                            evolving_pct = (bl_df["RISE_Category"] == "Evolving").mean() * 100
                            reviving_pct = (bl_df["RISE_Category"] == "Reviving").mean() * 100
                            n_centres    = bl_df[col_center].nunique() if col_center else 0

                            k1, k2, k3, k4, k5 = st.columns(5)
                            k1.markdown(_kpi("Students Assessed", f"{n_assessed:,}",    P["teal"],   f"{n_centres} centres" if col_center else "total rows"), unsafe_allow_html=True)
                            k2.markdown(_kpi("BL Score Mean",     bl_mean_display,      P["violet"], bl_mean_sub), unsafe_allow_html=True)
                            k3.markdown(_kpi("Evolving Share",    f"{evolving_pct:.1f}%", RISE_COLORS["Evolving"], "highest tier"), unsafe_allow_html=True)
                            k4.markdown(_kpi("Reviving Share",    f"{reviving_pct:.1f}%", RISE_COLORS["Reviving"], "needs foundational support"), unsafe_allow_html=True)
                            k5.markdown(_kpi("Total Assessments", f"{len(bl_df):,}",     P["amber"],  "subject-student tests"), unsafe_allow_html=True)

                            st.markdown("---")

                            # ── Row 1: R.I.S.E. Category Shift Pie + Overall Baseline R.I.S.E. Bar ──
                            rise_summary = (
                                bl_df["RISE_Category"]
                                .value_counts()
                                .reindex(RISE_ORDER, fill_value=0)
                                .reset_index()
                            )
                            rise_summary.columns = ["Category", "Count"]
                            total_rise = rise_summary["Count"].sum()
                            rise_summary["Pct"] = (
                                (rise_summary["Count"] / total_rise * 100) if total_rise > 0 else 0.0
                            )

                            c1, c2 = st.columns(2)

                            with c1:
                                st.markdown("##### 🧬 R.I.S.E. Category Shift (Baseline Share)")
                                fig_rise_pie = px.pie(
                                    rise_summary,
                                    names="Category",
                                    values="Count",
                                    hole=0.45,
                                    color="Category",
                                    color_discrete_map=RISE_COLORS,
                                    category_orders={"Category": RISE_ORDER},
                                )
                                fig_rise_pie.update_traces(
                                    textposition="outside",
                                    texttemplate="<b>%{label}</b><br>%{percent:.1%} (%{value:,})",
                                    hovertemplate="<b>%{label}</b><br>Students: %{value:,}<br>Share: %{percent:.1%}<extra></extra>",
                                )
                                fig_rise_pie.update_layout(
                                    height=350,
                                    showlegend=True,
                                    legend=dict(orientation="h", yanchor="top", y=-0.12, xanchor="center", x=0.5, title=""),
                                    plot_bgcolor=BG,
                                    paper_bgcolor=BG,
                                    margin=dict(l=10, r=10, t=30, b=30),
                                )
                                st.plotly_chart(fig_rise_pie, use_container_width=True)

                            with c2:
                                st.markdown("##### 📊 Baseline R.I.S.E. (Reviving, Initiating, Shaping, Evolving)")
                                fig_rise_bar = px.bar(
                                    rise_summary,
                                    x="Category",
                                    y="Pct",
                                    color="Category",
                                    color_discrete_map=RISE_COLORS,
                                    text=rise_summary.apply(
                                        lambda r: f"{r['Pct']:.1f}% ({int(r['Count']):,})", axis=1
                                    ),
                                    category_orders={"Category": RISE_ORDER},
                                )
                                fig_rise_bar.update_traces(
                                    textposition="outside",
                                    marker_line_width=0,
                                    hovertemplate="<b>%{x}</b><br>Share: %{y:.1f}%<extra></extra>",
                                )
                                _layout(fig_rise_bar, height=350, margin=dict(l=0, r=0, t=30, b=10))
                                fig_rise_bar.update_layout(
                                    showlegend=False,
                                    xaxis_title="R.I.S.E. Category",
                                    yaxis=dict(range=[0, max(rise_summary["Pct"].max() * 1.2, 10)], title="% of Assessments"),
                                )
                                st.plotly_chart(fig_rise_bar, use_container_width=True)

                            # ── Row 2: Baseline R.I.S.E by Grade (Screenshot) + State-wise R.I.S.E. Composition ──
                            if col_grade or col_state:
                                st.markdown("---")
                                c3, c4 = st.columns(2)

                                with c3:
                                    if col_grade:
                                        st.markdown("##### 📚 Baseline R.I.S.E by Grade")
                                        grade_order = sorted(
                                            bl_df[col_grade].dropna().unique(),
                                            key=lambda x: int(x) if str(x).isdigit() else 99,
                                        )
                                        g_rise = (
                                            bl_df.groupby([col_grade, "RISE_Category"], observed=False)
                                            .size()
                                            .reset_index(name="Count")
                                        )
                                        g_rise["Pct"] = g_rise.groupby(col_grade)["Count"].transform(
                                            lambda x: (x / x.sum() * 100) if x.sum() > 0 else 0.0
                                        )
                                        fig_g_rise = px.bar(
                                            g_rise,
                                            x=col_grade,
                                            y="Pct",
                                            color="RISE_Category",
                                            color_discrete_map=RISE_COLORS,
                                            text=g_rise["Pct"].apply(lambda x: f"{x:.1f}%" if x > 5 else ""),
                                            category_orders={
                                                "RISE_Category": RISE_ORDER,
                                                col_grade: grade_order,
                                            },
                                        )
                                        fig_g_rise.update_traces(
                                            textposition="inside",
                                            insidetextanchor="middle",
                                            hovertemplate="<b>Grade %{x}</b> · %{fullData.name}<br>Share: %{y:.1f}%<extra></extra>",
                                        )
                                        _layout(fig_g_rise, height=380, legend_bottom=True, margin=dict(l=0, r=0, t=20, b=60))
                                        fig_g_rise.update_layout(
                                            barmode="stack",
                                            xaxis_title="Grade",
                                            yaxis=dict(range=[0, 102], title="% of Students"),
                                        )
                                        st.plotly_chart(fig_g_rise, use_container_width=True)

                                with c4:
                                    if col_state:
                                        st.markdown("##### 🗺️ State-wise R.I.S.E. Composition")
                                        st_rise = (
                                            bl_df.groupby([col_state, "RISE_Category"], observed=False)
                                            .size()
                                            .reset_index(name="Count")
                                        )
                                        st_rise["Pct"] = st_rise.groupby(col_state)["Count"].transform(
                                            lambda x: (x / x.sum() * 100) if x.sum() > 0 else 0.0
                                        )
                                        state_order = sorted(bl_df[col_state].dropna().unique())
                                        fig_st_rise = px.bar(
                                            st_rise,
                                            x=col_state,
                                            y="Pct",
                                            color="RISE_Category",
                                            color_discrete_map=RISE_COLORS,
                                            text=st_rise["Pct"].apply(lambda x: f"{x:.1f}%" if x > 5 else ""),
                                            category_orders={
                                                "RISE_Category": RISE_ORDER,
                                                col_state: state_order,
                                            },
                                        )
                                        fig_st_rise.update_traces(
                                            textposition="inside",
                                            insidetextanchor="middle",
                                            hovertemplate="<b>%{x}</b> · %{fullData.name}<br>Share: %{y:.1f}%<extra></extra>",
                                        )
                                        _layout(fig_st_rise, height=380, legend_bottom=True, margin=dict(l=0, r=0, t=20, b=60))
                                        fig_st_rise.update_layout(
                                            barmode="stack",
                                            xaxis_title="State",
                                            yaxis=dict(range=[0, 102], title="R.I.S.E. (% of Students)"),
                                        )
                                        st.plotly_chart(fig_st_rise, use_container_width=True)

                            # ── Row 3: Gender Comparison by Subject (If Available) ──
                            if col_gender and col_subject:
                                st.markdown("---")
                                st.markdown("##### 🚻 Gender Comparison by Subject (Mean Baseline %)")
                                gen_bl = bl_df.groupby([col_subject, col_gender])["_score"].mean().reset_index()
                                fig_gen_bl = px.bar(
                                    gen_bl, x=col_subject, y="_score", color=col_gender,
                                    barmode="group", text_auto=".1f",
                                    color_discrete_map={
                                        "Male": P["teal"], "Female": P["coral"],
                                        "Boys": P["teal"], "Girls": P["coral"],
                                        "Boy": P["teal"],  "Girl": P["coral"],
                                    },
                                )
                                _layout(fig_gen_bl, height=300, legend_bottom=True)
                                fig_gen_bl.update_layout(
                                    yaxis=dict(range=[0, 105], title="Avg BL %"),
                                    xaxis_title="",
                                )
                                st.plotly_chart(fig_gen_bl, use_container_width=True)

                            # ── Priority Centres Table (R.I.S.E. Breakdown) ──
                            if col_center:
                                st.markdown("---")
                                st.markdown("##### 🏫 Centre Baseline Leaderboard (Lowest to Highest — Priority Support)")
                                ctr_grp_cols = (
                                    [col_center]
                                    + ([col_state] if col_state else [])
                                    + ([col_grade] if col_grade else [])
                                    + ([col_subject] if col_subject else [])
                                )
                                ctr_bl = (
                                    bl_df.groupby(ctr_grp_cols, dropna=False).agg(
                                        Assessments=("RISE_Category", "count"),
                                        Reviving=("RISE_Category", lambda s: (s == "Reviving").mean() * 100),
                                        Initiating=("RISE_Category", lambda s: (s == "Initiating").mean() * 100),
                                        Shaping=("RISE_Category", lambda s: (s == "Shaping").mean() * 100),
                                        Evolving=("RISE_Category", lambda s: (s == "Evolving").mean() * 100),
                                    ).reset_index()
                                    .sort_values(
                                        by=["Reviving", "Initiating", "Shaping", "Evolving"],
                                        ascending=[False, False, True, True],
                                    )
                                )
                                st.dataframe(
                                    ctr_bl,
                                    use_container_width=True,
                                    hide_index=True,
                                    height=400,
                                    column_config={
                                        "Reviving": st.column_config.NumberColumn(
                                            "Reviving %", format="%.1f%%"
                                        ),
                                        "Initiating": st.column_config.NumberColumn(
                                            "Initiating %", format="%.1f%%"
                                        ),
                                        "Shaping": st.column_config.NumberColumn(
                                            "Shaping %", format="%.1f%%"
                                        ),
                                        "Evolving": st.column_config.NumberColumn(
                                            "Evolving %", format="%.1f%%"
                                        ),
                                    },
                                )
