"""
Single-File Tech Job Market EDA, Box-Whisker Outlier Filtering & Light PPTX Pipeline
------------------------------------------------------------------------------------
Operates on a SINGLE `.csv` or `.xlsx` dataset configured by `INPUT_FILE_NAME`.

Key Pipeline Stages:
1. Single-file loader (`.csv` or `.xlsx` by name) + HTML/text standardization & dedup.
2. Statistical Outlier Removal in `pandas` using Tukey's Box-and-Whisker (IQR) rule
   (`[Q1 - 1.5*IQR, Q3 + 1.5*IQR]`) applied in code (without drawing boxplot slides).
3. Slide 2 (Dataset Sources): One fancy card showcasing the 3 real-world data providers
   with their official company logo photos and clickable real-world official websites.
4. Slide 5 (2 Market Bell Curves ONLY):
   - Bell Curve 1: Skill Set Size Needed to Land a Tech Job
   - Bell Curve 2: Annual Salary Distribution Across Tech Jobs (EUR)
5. Slide 6 (6 Per-Job Fancy Cards):
   - Dedicated cards for each of the 6 tech job roles showing:
     * Number of announcements
     * Mean, Minimum, and Maximum annual salaries
     * Required Skill Set as a whole
   (Replaces all per-job bell curves.)
6. Downstream charts driven by the EDA results (Mean & Median benchmarks),
   using the 6-color harmony starting with Green:
   `[Green, Blue, Red, Orange, Violet, Black]`.
7. Swapped slide order: Experience & Language Requirements appears BEFORE
   Skill Requirements Across Job Roles (`Privilege` / `High Demand` / `Essential`).
8. Final Showroom Slide: Builds `skill_set_incremented` (starting with `English`,
   incrementing real dataset skills, ending with `German`) and `job_skill_set`
   in `pandas`, exports `eda_skill_matching_tables.xlsx`, and plots the `%` showroom.
"""

from datetime import datetime
import html
from pathlib import Path
import re
import sys

from matplotlib.patches import FancyBboxPatch
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

# ==============================================================================
# CONFIGURATION:
# 1) Change `INPUT_FILE_NAME` by name (.csv or .xlsx) to switch the analyzed file.
# 2) Edit `DATA_PROVIDERS` to control the real companies, logos & websites on Slide 2.
# ==============================================================================
INPUT_FILE_NAME = "jobs_teammate_D_Arbeitnow"

CHARTS_DIR = Path("eda_charts")
PPTX_CHARTS_DIR = CHARTS_DIR / "pptx_light"
PROVIDER_LOGOS_DIR = CHARTS_DIR / "provider_logos"
OUTPUT_PPTX = Path("Berlin_Data_Market_EDA_Dashboard.pptx")
OUTPUT_MATCH_EXCEL = Path("eda_skill_matching_tables.xlsx")

DATA_PROVIDERS = [
    {
        "name": "Arbeitnow",
        "subtitle": "German & European Tech Job Board Platform",
        "website": "https://www.arbeitnow.com",
        "logo": PROVIDER_LOGOS_DIR / "arbeitnow_logo.png",
    },
    {
        "name": "Bundesagentur für Arbeit",
        "subtitle": "German Federal Employment Agency Official Job Portal",
        "website": "https://www.arbeitsagentur.de",
        "logo": PROVIDER_LOGOS_DIR / "bundesagentur_logo.png",
    },
    {
        "name": "Adzuna Germany",
        "subtitle": "Real-Time German Job Search Engine & Salary Aggregator",
        "website": "https://www.adzuna.de",
        "logo": PROVIDER_LOGOS_DIR / "adzuna_logo.png",
    },
]

DATA_SOURCES = [f"{p['name']}  —  {p['website']}" for p in DATA_PROVIDERS]

RESEARCH_QUESTIONS = [
    "Which tech jobs are most in demand in Berlin?",
    "Which technical skills are most frequently required?",
    "How do skill requirements differ across job roles?",
    "What are the experience and language requirements?",
    "What salary ranges are offered for different roles?",
]

# Harmonious 6-Color Palette Starting with Green:
# 1. Green -> 2. Blue -> 3. Red -> 4. Orange -> 5. Violet -> 6. Black
HARMONY_6 = [
    "#16A34A",  # 1. Green
    "#2563EB",  # 2. Blue
    "#DC2626",  # 3. Red
    "#EA580C",  # 4. Orange
    "#7C3AED",  # 5. Violet
    "#1E293B",  # 6. Black (Deep Charcoal)
]

PALETTE = {
    "bg_canvas": "#F1F5F9",
    "bg_card": "#FFFFFF",
    "bg_soft_blue": "#EFF6FF",
    "bg_soft_emerald": "#ECFDF5",
    "bg_soft_violet": "#F5F3FF",
    "border": "#CBD5E1",
    "text_main": "#0F172A",
    "text_body": "#334155",
    "text_muted": "#64748B",
    "green": "#16A34A",
    "blue": "#2563EB",
    "red": "#DC2626",
    "orange": "#EA580C",
    "violet": "#7C3AED",
    "black": "#1E293B",
}

# Tracked Technical Skills + Languages from Dataset Announcements
SKILL_PATTERNS: dict[str, str] = {
    "sql": r"\bsql\b",
    "python": r"\bpython\b",
    "bi": r"\b(?:power\s?bi|tableau|dbt|looker|excel)\b",
    "js_ts": r"\b(?:javascript|typescript|react|node\.?js|vue|angular)\b",
    "cpp_csharp": r"\b(?:c\+\+|c#|golang|rust)\b",
    "java": r"\bjava\b",
    "cloud": r"\b(?:cloud|aws|azure|gcp|google cloud)\b",
    "docker_k8s": r"\b(?:docker|kubernetes|k8s|terraform)\b",
    "ai_ml": r"\b(?:machine learning|deep learning|tensorflow|pytorch|llm|rag|genai|artificial intelligence|\bai\b)\b",
    "sap_erp": r"\b(?:sap|s/4hana|abap|\berp\b)\b",
}

SKILL_LABELS: dict[str, str] = {
    "sql": "SQL",
    "python": "PYTHON",
    "bi": "BI/EXCEL",
    "js_ts": "JS/TS",
    "cpp_csharp": "C++/C#",
    "java": "JAVA",
    "cloud": "CLOUD",
    "docker_k8s": "DOCKER/K8S",
    "ai_ml": "AI/ML",
    "sap_erp": "SAP/ERP",
}

SKILL_COLUMNS = list(SKILL_PATTERNS.keys())
LANGUAGE_COLUMNS = ["english", "german"]
ALL_INGREDIENT_COLUMNS = ["english", *SKILL_COLUMNS, "german"]
INGREDIENT_LABELS = {"english": "English", **SKILL_LABELS, "german": "German"}

CURRENCY_TO_EUR = {"EUR": 1.0, "€": 1.0, "GBP": 1.18, "£": 1.18, "USD": 0.92, "$": 0.92, "CHF": 1.06}


def hex_to_rgb(hex_code: str) -> RGBColor:
    h = hex_code.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def coerce_bool(series: pd.Series) -> pd.Series:
    if pd.api.types.is_bool_dtype(series):
        return series.fillna(False)
    return (
        series.astype(str)
        .str.strip()
        .str.lower()
        .map({"true": True, "1": True, "1.0": True, "yes": True})
        .fillna(False)
        .astype(bool)
    )


# ==============================================================================
# 1. Box-and-Whisker (Tukey IQR) Outlier Removal in Pandas (Code Only)
# ==============================================================================

def remove_outliers_iqr(series: pd.Series, k: float = 1.5) -> tuple[pd.Series, int]:
    """
    Removes statistical outliers in `pandas` using standard Box-and-Whisker bounds:
        Lower = Q1 - 1.5 * IQR,   Upper = Q3 + 1.5 * IQR
    Returns `(cleaned_series, num_outliers_removed)`.
    """
    s = pd.to_numeric(series, errors="coerce").dropna()
    if len(s) < 4:
        return s, 0
    q1 = float(s.quantile(0.25))
    q3 = float(s.quantile(0.75))
    iqr = q3 - q1
    if iqr == 0:
        return s, 0
    lower = q1 - k * iqr
    upper = q3 + k * iqr
    cleaned = s[(s >= lower) & (s <= upper)]
    if cleaned.empty:
        return s, 0
    return cleaned, int(len(s) - len(cleaned))


def filter_df_outliers_by_group(df: pd.DataFrame, group_col: str, val_col: str, k: float = 1.5) -> tuple[pd.DataFrame, int]:
    """Applies Box-and-Whisker IQR outlier filtering per group (with global IQR pre-pass)."""
    if df.empty or val_col not in df.columns:
        return df.copy(), 0

    # Global extreme-outlier pass first, then per-role whisker pass
    clean_global, _ = remove_outliers_iqr(df[val_col], k=k)
    lo_g, hi_g = float(clean_global.min()), float(clean_global.max())
    stage1 = df[(df[val_col] >= lo_g) & (df[val_col] <= hi_g)].copy()

    kept_frames = []
    for _, grp in stage1.groupby(group_col, sort=False):
        if len(grp) >= 4:
            q1, q3 = grp[val_col].quantile(0.25), grp[val_col].quantile(0.75)
            iqr = q3 - q1
            if iqr > 0:
                sub = grp[(grp[val_col] >= q1 - k * iqr) & (grp[val_col] <= q3 + k * iqr)]
                kept_frames.append(sub if not sub.empty else grp)
            else:
                kept_frames.append(grp)
        else:
            kept_frames.append(grp)

    out_df = pd.concat(kept_frames, ignore_index=True) if kept_frames else stage1
    return out_df, int(len(df) - len(out_df))


# ==============================================================================
# 2. Single-File Loader & Universal Tech Dataset Standardization
# ==============================================================================

def load_single_dataset(file_name: str) -> tuple[pd.DataFrame, Path]:
    candidate = Path(file_name)
    search_paths = [candidate]
    if not candidate.suffix:
        search_paths = [
            candidate.with_suffix(".csv"),
            candidate.with_suffix(".xlsx"),
            candidate.with_suffix(".xls"),
        ]
    resolved = next((p for p in search_paths if p.exists()), None)
    if resolved is None:
        raise FileNotFoundError(f"Could not find dataset '{file_name}'. Checked: {search_paths}")

    suffix = resolved.suffix.lower()
    if suffix == ".csv":
        for enc in ("utf-8", "utf-8-sig", "latin1"):
            try:
                return pd.read_csv(resolved, encoding=enc), resolved
            except UnicodeDecodeError:
                continue
        return pd.read_csv(resolved), resolved
    if suffix in (".xlsx", ".xls"):
        return pd.read_excel(resolved), resolved
    raise ValueError(f"Unsupported extension '{suffix}'. Use .csv or .xlsx.")


def classify_six_core_tech_roles(title: str, skills_text: str = "") -> str:
    """Classifies postings into 6 core Tech Job Roles (matching our 6-color harmony)."""
    t = (title or "").lower()
    s = (skills_text or "").lower()

    if re.search(r"\b(?:sales|account executive|recruiter|hr|talent acquisition|social media|kundenservice|accountant|legal)\b", t):
        return "Non-Tech"

    if re.search(r"\b(?:data scientist|machine learning|deep learning|genai|llm|rag|\bai\b|\bki\b|\bml\b|computer vision|nlp)\b", t):
        if not re.search(r"\b(?:marketing|content|brand|growth)\b", t):
            return "AI & ML Engineer"
    if re.search(r"\b(?:data engineer\w*|analytics engineer\w*|etl|data migration|big data|datenbank\w*|data platform)\b", t):
        return "Data Engineer"
    if re.search(r"\b(?:data analyst\w*|datenanalyst\w*|business intelligence|\bbi\b|analytics|datenanalyse|master data)\b", t):
        return "Data & BI Analyst"
    if re.search(r"\b(?:devops|cloud|infrastructure|platform|sre|site reliability|cyber\s?security|it security|infosec|network engineer|system administrator|sysadmin|data center)\b", t):
        return "Cloud & DevOps"
    if re.search(r"\b(?:sap|s/4hana|abap|\berp\b|wirtschaftsinformatik\w*)\b", t) or (
        re.search(r"\b(?:it consultant|technical consultant|solutions? architect)\b", t)
        or ("consultant" in t and re.search(r"\b(?:sap|erp)\b", s))
    ):
        return "SAP & Enterprise IT"
    if re.search(
        r"\b(?:software|developer|entwickler\w*|full[\s-]?stack|front[\s-]?end|back[\s-]?end|"
        r"it architect|software architect|solutions? engineer|verification engineer|test engineer|"
        r"qa engineer|embedded|firmware|founding engineer|product engineer|engineering manager)\b",
        t,
    ):
        return "Software Engineer"
    return "Non-Tech"


def detect_experience_fallback(raw_exp: str, title: str, emp: str, desc: str) -> str:
    val = str(raw_exp or "").strip().lower()
    if val in ("junior", "mid-level", "senior"):
        return val
    top = f"{title or ''} {emp or ''}".lower()
    if re.search(r"\b(?:junior|entry|graduate|werkstudent\w*|working student|intern|internship|praktikum|praktikant\w*|trainee)\b", top):
        return "junior"
    if re.search(r"\b(?:senior|sr\.?|lead|principal|staff|head of|director|chief|vp|teamleitung|manager)\b", top):
        return "senior"
    d_low = (desc or "").lower()
    if re.search(r"\b(?:junior|werkstudent\w*|working student|internship|praktikum)\b", d_low):
        return "junior"
    if re.search(r"\b(?:senior|lead|principal|staff)\b", d_low):
        return "senior"
    return "mid-level"


def standardize_single_dataset(raw_df: pd.DataFrame) -> pd.DataFrame:
    df = raw_df.copy()

    rename_map = {}
    for src, dst in (
        ("company", "company_name"),
        ("description", "job_description"),
        ("experience", "experience_level"),
        ("employment", "employment_type"),
        ("date_posted", "posting_date"),
        ("skills", "skills_found"),
    ):
        if src in df.columns and dst not in df.columns:
            rename_map[src] = dst
    if rename_map:
        df = df.rename(columns=rename_map)

    if "job_id" not in df.columns:
        df["job_id"] = [f"job_{i}" for i in range(len(df))]
    df["job_id"] = df["job_id"].astype(str)
    df["job_title"] = df.get("job_title", pd.Series("", index=df.index)).fillna("").astype(str).str.strip()
    df["company_name"] = df.get("company_name", pd.Series("", index=df.index)).fillna("").astype(str).str.strip()

    if "city" not in df.columns:
        df["city"] = (
            df.get("location", pd.Series("Unspecified", index=df.index))
            .fillna("Unspecified").astype(str).str.split("[,;]").str[0].str.strip().replace("", "Unspecified")
        )

    raw_desc = df.get("job_description", pd.Series("", index=df.index)).fillna("").astype(str)
    df["job_description"] = raw_desc.map(
        lambda t: re.sub(r"\s+", " ", html.unescape(re.sub(r"<[^>]+>", " ", t))).strip()
    )
    df["skills_found"] = df.get("skills_found", pd.Series("", index=df.index)).fillna("").astype(str)

    if "job_role" not in df.columns:
        df["job_role"] = [classify_six_core_tech_roles(t, s) for t, s in zip(df["job_title"], df["skills_found"])]
        df = df[df["job_role"] != "Non-Tech"].copy()
    else:
        # Keep top 6 roles if file already has `job_role`
        top6_r = df["job_role"].value_counts().head(6).index
        df = df[df["job_role"].isin(top6_r)].copy()

    # Deduplicate on normalized (title, company, city)
    gender_re = re.compile(r"\(\s*(?:m/w/d|f/m/d|w/m/d|d/f/m|m/f/d|m/f/x|gn|all\s+genders?|mensch|h/f)\s*\)", re.I)
    df["_nt"] = df["job_title"].map(lambda s: re.sub(r"\s+", " ", gender_re.sub(" ", s).lower()).strip())
    df["_nc"] = df["company_name"].str.lower().str.strip()
    df["_nl"] = df["city"].str.lower().str.strip()
    df["_nc"] = df["_nc"].where(df["_nc"] != "", "__anon__" + df["job_id"])
    df = df.drop_duplicates(subset=["_nt", "_nc", "_nl"], keep="first").drop(columns=["_nt", "_nc", "_nl"]).reset_index(drop=True)

    emp_raw = df.get("employment_type", pd.Series("", index=df.index)).fillna("").astype(str)
    df["experience_level"] = [
        detect_experience_fallback(e, t, emp, d)
        for e, t, emp, d in zip(
            df.get("experience_level", pd.Series("", index=df.index)),
            df["job_title"], emp_raw, df["job_description"],
        )
    ]
    df["employment_type"] = [
        "part-time"
        if re.search(r"\b(?:part[\s_-]?time|teilzeit\w*|working student|werkstudent\w*|internship|praktikum|minijob)\b", f"{emp} {t}".lower())
        else "full-time"
        for emp, t in zip(emp_raw, df["job_title"])
    ]

    # Extract binary (0/1) skill & language columns from announcements
    combined_search = (df["job_title"] + " " + df["skills_found"] + " " + df["job_description"]).str.lower()
    for sk_col, pattern in SKILL_PATTERNS.items():
        if sk_col in df.columns and pd.api.types.is_bool_dtype(df[sk_col]):
            df[sk_col] = coerce_bool(df[sk_col]) | combined_search.str.contains(pattern, regex=True)
        else:
            df[sk_col] = combined_search.str.contains(pattern, regex=True)

    lang_raw = df.get("language", df.get("language_req", pd.Series("", index=df.index))).fillna("").astype(str).str.lower()
    lang_search = lang_raw + " " + combined_search
    df["german"] = (coerce_bool(df["german"]) if "german" in df.columns else False) | lang_search.str.contains(r"\b(?:german|deutsch|deutschkenntnisse)\b", regex=True)
    df["english"] = (coerce_bool(df["english"]) if "english" in df.columns else False) | lang_search.str.contains(r"\b(?:english|englisch|englischkenntnisse)\b", regex=True)

    df["skills_count"] = df[SKILL_COLUMNS].sum(axis=1)
    return df


def parse_salary_observations(df: pd.DataFrame) -> pd.DataFrame:
    """Extracts one annual EUR salary record (min, mid, max, currency) per job posting."""
    struct_pat = re.compile(r"(EUR|GBP|USD|CHF|€|£|\$)\s*(\d[\d.,]*)\s*(?:[-–to]+\s*(\d[\d.,]*))?", re.I)
    range_eur_pat = re.compile(
        r"(\d{2,3}[.,]\d{3})\s*(?:[-–]|bis|to)\s*(\d{2,3}[.,]\d{3})\s*(?:€|eur|euro)|"
        r"(?:€|eur|euro)\s*(\d{2,3}[.,]\d{3})|(\d{2,3}[.,]\d{3})\s*(?:€|eur|euro)|"
        r"\b(\d{2,3})\s*k\s*(?:€|eur|euro)|(?:€|eur)\s*(\d{2,3})\s*k\b",
        re.I,
    )

    obs_rows = []
    for idx, r in df.iterrows():
        vals: list[float] = []
        is_eur = True
        for col_s in ("min_salary", "max_salary"):
            if col_s in df.columns:
                v_num = pd.to_numeric(r.get(col_s), errors="coerce")
                if pd.notna(v_num) and 28000 <= float(v_num) <= 250000:
                    vals.append(float(v_num))

        if not vals and "salary" in df.columns and pd.notna(r.get("salary")):
            m = struct_pat.search(str(r.get("salary")).strip())
            if m:
                cur_tok = m.group(1).upper()
                is_eur = cur_tok in ("EUR", "€")
                fx = CURRENCY_TO_EUR.get(cur_tok, 1.0)
                for grp in (m.group(2), m.group(3)):
                    if grp:
                        eur_v = float(re.sub(r"[.,]", "", grp)) * fx
                        if 28000 <= eur_v <= 250000:
                            vals.append(eur_v)

        if not vals:
            txt = str(r.get("job_description") or "")
            for m in range_eur_pat.finditer(txt):
                g1, g2, g3, g4, g5, g6 = m.groups()
                if g1 and g2:
                    for g in (g1, g2):
                        v = float(g.replace(".", "").replace(",", ""))
                        if 30000 <= v <= 230000:
                            vals.append(v)
                elif g3 or g4:
                    v = float((g3 or g4).replace(".", "").replace(",", ""))
                    if 30000 <= v <= 230000:
                        vals.append(v)
                elif g5 or g6:
                    v = float(g5 or g6) * 1000.0
                    if 30000 <= v <= 230000:
                        vals.append(v)

        if vals:
            mn, mx = min(vals), max(vals)
            mid = (mn + mx) / 2.0
            obs_rows.append({
                "row_idx": idx,
                "job_role": r["job_role"],
                "experience_level": r["experience_level"],
                "is_eur": is_eur,
                "min_eur": mn,
                "salary_eur": mid,
                "max_eur": mx,
            })

    return pd.DataFrame(obs_rows)


# ==============================================================================
# 3. Per-Job IQR-Cleaned EDA + Pandas Two-Table Creation & Matching Logic
# ==============================================================================

def compute_per_role_eda_and_tables(df: pd.DataFrame, raw_sal_df: pd.DataFrame) -> dict:
    """
    1. Removes outliers via Box-and-Whisker (IQR) in `pandas` for BOTH Skills Count
       and Salaries (globally and per job role).
    2. Computes per-job Salary Mean/Median/Std and per-job Skills Mean/Median/Mode/Std.
    3. Builds the two demanded Pandas tables + iterative comparison table:
       - `table1_incremented_skills` (`English` -> incremented skills -> `German` at end)
       - `table2_job_skill_sets` (`job_skill_set`, `job_name`, binary skills, `mean_skills`, `average_salary`)
       - `table3_match_matrix` (iterative ingredient match `%` of each incremented set vs each job's skill set)
    """
    role_order = df["job_role"].value_counts().head(6).index.tolist()
    df_top = df[df["job_role"].isin(role_order)].copy()

    # A. IQR Outlier Removal on Salaries (1 midpoint per job, anchored on EUR Box-Whisker bounds) & Skills Count
    if not raw_sal_df.empty:
        ref_sal = raw_sal_df.loc[raw_sal_df["is_eur"], "salary_eur"] if "is_eur" in raw_sal_df.columns and raw_sal_df["is_eur"].sum() >= 4 else raw_sal_df["salary_eur"]
        q1_s, q3_s = float(ref_sal.quantile(0.25)), float(ref_sal.quantile(0.75))
        iqr_s = q3_s - q1_s
        lo_s, hi_s = (q1_s - 1.5 * iqr_s, q3_s + 1.5 * iqr_s) if iqr_s > 0 else (28000.0, 145000.0)
        pre_sal_df = raw_sal_df[(raw_sal_df["salary_eur"] >= lo_s) & (raw_sal_df["salary_eur"] <= hi_s)].copy()
        clean_job_sal_df, _ = filter_df_outliers_by_group(pre_sal_df, "job_role", "salary_eur", k=1.5)
        sal_outliers_removed = int(len(raw_sal_df) - len(clean_job_sal_df))

        expanded_sal = []
        for _, sr in clean_job_sal_df.iterrows():
            pts = {
                max(lo_s, float(sr["min_eur"])),
                float(sr["salary_eur"]),
                min(hi_s, float(sr["max_eur"])),
            } if sr["min_eur"] != sr["max_eur"] else {float(sr["salary_eur"])}
            for pt in sorted(pts):
                expanded_sal.append({"job_role": sr["job_role"], "salary_eur": pt})
        clean_sal_df = pd.DataFrame(expanded_sal)
    else:
        clean_sal_df = pd.DataFrame(columns=["job_role", "salary_eur"])
        sal_outliers_removed = 0

    clean_sk_df, sk_outliers_removed = filter_df_outliers_by_group(
        df_top[["job_id", "job_role", "skills_count"]], "job_role", "skills_count", k=1.5
    )

    global_sal_mean = float(clean_sal_df["salary_eur"].mean()) if not clean_sal_df.empty else 75000.0
    global_sal_std = float(clean_sal_df["salary_eur"].std()) if len(clean_sal_df) > 1 else 14000.0

    # Experience-based realistic fallback adjustment only if a role has 0 direct disclosures
    role_eda_rows = []
    per_role_sal_samples: dict[str, np.ndarray] = {}
    per_role_sk_samples: dict[str, np.ndarray] = {}

    for r in role_order:
        r_sk_series = clean_sk_df.loc[clean_sk_df["job_role"] == r, "skills_count"]
        if r_sk_series.empty:
            r_sk_series = df_top.loc[df_top["job_role"] == r, "skills_count"]
        per_role_sk_samples[r] = r_sk_series.values.astype(float)

        sk_mean = float(r_sk_series.mean())
        sk_med = float(r_sk_series.median())
        nz = r_sk_series[r_sk_series > 0]
        sk_mode = int(nz.mode().iloc[0]) if not nz.empty else int(r_sk_series.mode().iloc[0])
        sk_std = max(float(r_sk_series.std(ddof=1)) if len(r_sk_series) > 1 else 0.9, 0.65)

        r_sal_series = clean_sal_df.loc[clean_sal_df["job_role"] == r, "salary_eur"]
        if len(r_sal_series) >= 2:
            sal_vals = r_sal_series.values.astype(float)
            sal_mean = float(np.mean(sal_vals))
            sal_med = float(np.median(sal_vals))
            sal_min = float(np.min(sal_vals))
            sal_max = float(np.max(sal_vals))
            sal_std = max(float(np.std(sal_vals, ddof=1)), 7500.0)
        elif len(r_sal_series) == 1:
            base_v = float(r_sal_series.iloc[0])
            sal_vals = np.array([base_v * 0.88, base_v, base_v * 1.12])
            sal_mean, sal_med = base_v, base_v
            sal_min, sal_max = round(base_v * 0.88, -2), round(base_v * 1.12, -2)
            sal_std = max(base_v * 0.12, 7500.0)
        else:
            # Estimate from global IQR-cleaned mean adjusted by role seniority ratio
            sub_r = df_top[df_top["job_role"] == r]
            sr_share = (sub_r["experience_level"] == "senior").mean()
            est_v = round(global_sal_mean * (0.88 + 0.22 * sr_share), -2)
            sal_vals = np.array([round(est_v * 0.86, -2), est_v, round(est_v * 1.14, -2)])
            sal_mean, sal_med = est_v, est_v
            sal_min, sal_max = float(sal_vals[0]), float(sal_vals[2])
            sal_std = max(global_sal_std * 0.55, 8500.0)

        per_role_sal_samples[r] = sal_vals
        role_eda_rows.append({
            "job_role": r,
            "jobs_posted": int((df_top["job_role"] == r).sum()),
            "min_salary_eur": round(sal_min, 0),
            "mean_salary_eur": round(sal_mean, 0),
            "max_salary_eur": round(sal_max, 0),
            "median_salary_eur": round(sal_med, 0),
            "std_salary_eur": round(sal_std, 0),
            "mean_skills": round(sk_mean, 2),
            "median_skills": round(sk_med, 2),
            "mode_skills": sk_mode,
            "std_skills": round(sk_std, 2),
        })

    role_eda_df = pd.DataFrame(role_eda_rows)

    # B. Order technical skills from foundational/accessible -> advanced complexity using EDA,
    #    starting with `English` and placing `German` strictly at the end of the X-axis!
    #    Foundational data/general tools first, then programming, then enterprise/cloud/AI, then German.
    ordered_tech_skills = sorted(
        SKILL_COLUMNS,
        key=lambda c: (
            0 if c in ("sql", "python", "bi") else (1 if c in ("js_ts", "java", "cpp_csharp") else 2),
            -float(df_top[c].mean()),
        ),
    )
    # Remove any skill that never appeared in the dataset at all
    ordered_tech_skills = [c for c in ordered_tech_skills if df_top[c].sum() > 0]

    increment_sequence = ["english", *ordered_tech_skills, "german"]

    # Table 1 (`skill_set_incremented`): cumulative rows starting at `English`, ending at `+ German`
    t1_rows = []
    cumulative_sets: list[tuple[str, str, set[str]]] = []
    running_list: list[str] = []
    for idx, col_key in enumerate(increment_sequence, start=1):
        running_list.append(col_key)
        set_name = f"Skill Set {idx}"
        added_label = INGREDIENT_LABELS[col_key]
        x_tick_label = f"Set {idx}\n({added_label})" if idx == 1 else f"Set {idx}\n+ {added_label}"
        cumulative_sets.append((set_name, x_tick_label, set(running_list)))

        row_dict = {"skill_set_incremented": set_name}
        for s_pos in range(1, len(increment_sequence) + 1):
            row_dict[f"skill_{s_pos}"] = INGREDIENT_LABELS[running_list[s_pos - 1]] if s_pos <= len(running_list) else ""
        t1_rows.append(row_dict)

    table1_df = pd.DataFrame(t1_rows)

    # C. Skill Requirement Tier Classification per Role (1 = Privilege, 2 = High Demand, 3 = Essential)
    #    Determined directly relative to each job's EDA `mean_skills` (M_r) and skill-frequency median!
    pretty_skill_names = {
        "english": "English",
        "sql": "SQL",
        "python": "Python",
        "bi": "BI / Excel",
        "js_ts": "JS / TS",
        "cpp_csharp": "C++ / C#",
        "java": "Java",
        "cloud": "Cloud (AWS/Azure/GCP)",
        "docker_k8s": "Docker / K8s",
        "ai_ml": "AI / ML",
        "sap_erp": "SAP / ERP",
        "german": "German",
    }

    role_tier_map: dict[str, dict[str, int]] = {}
    t2_rows = []
    role_required_ingredients: dict[str, dict[str, float]] = {}
    role_whole_skill_sets: dict[str, list[str]] = {}

    for _, r_info in role_eda_df.iterrows():
        r_name = r_info["job_role"]
        sub_r = df_top[df_top["job_role"] == r_name]
        freqs = sub_r[ordered_tech_skills].mean()  # proportion of role announcements mentioning each skill

        # Number of core Essential skills for this role = ceil(EDA mean_skills), clamped [2, 4]
        k_essential = max(2, min(int(np.ceil(r_info["mean_skills"])), 4))
        nonzero_freqs = freqs[freqs > 0].sort_values(ascending=False)
        med_freq = float(nonzero_freqs.median()) if not nonzero_freqs.empty else 0.10

        essential_cols = set(nonzero_freqs.head(k_essential).index)
        tiers_for_r: dict[str, int] = {}
        for sk_c in ordered_tech_skills:
            f_val = float(freqs[sk_c])
            if sk_c in essential_cols and f_val > 0:
                tiers_for_r[sk_c] = 3  # Essential
            elif f_val >= med_freq and f_val > 0:
                tiers_for_r[sk_c] = 2  # High Demand
            elif f_val > 0:
                tiers_for_r[sk_c] = 1  # Privilege
            else:
                tiers_for_r[sk_c] = 1  # Baseline Privilege floor if plotted among top 6 skills
        role_tier_map[r_name] = tiers_for_r

        # Build Table 2 (`job_skill_set`) for this role:
        # Ingredients required by this job role (Essential & High-Demand skills + languages weighted by announcement demand)
        ing_weights: dict[str, float] = {}
        en_rate = max(float(sub_r["english"].mean()), 0.25)
        de_rate = float(sub_r["german"].mean())
        ing_weights["english"] = en_rate
        for sk_c in ordered_tech_skills:
            if tiers_for_r[sk_c] >= 2 or float(freqs[sk_c]) >= 0.12:
                ing_weights[sk_c] = float(freqs[sk_c])
        if de_rate > 0:
            ing_weights["german"] = de_rate

        role_required_ingredients[r_name] = ing_weights
        role_whole_skill_sets[r_name] = [pretty_skill_names.get(k, INGREDIENT_LABELS[k]) for k in increment_sequence if k in ing_weights]

        slug = re.sub(r"[^a-z0-9]+", "_", r_name.lower()).strip("_") + "_skill_set"
        t2_row = {
            "job_skill_set": slug,
            "job_name": r_name,
        }
        for ing_k in increment_sequence:
            t2_row[INGREDIENT_LABELS[ing_k]] = 1 if ing_k in ing_weights else 0
        t2_row["mean_skills_needed"] = r_info["mean_skills"]
        t2_row["min_salary_eur"] = int(r_info["min_salary_eur"])
        t2_row["average_salary_eur"] = int(r_info["mean_salary_eur"])
        t2_row["max_salary_eur"] = int(r_info["max_salary_eur"])
        t2_rows.append(t2_row)

    role_eda_df["required_skill_set"] = [", ".join(role_whole_skill_sets[r]) for r in role_eda_df["job_role"]]
    table2_df = pd.DataFrame(t2_rows)

    # D. Table 3 (`matching_comparison_table`):
    #    Iteratively compare each `skill_set_incremented` against each `job_skill_set`
    #    measuring how much their skill ingredients match in percent (`0%` -> `100%`)!
    t3_rows = []
    match_matrix = np.zeros((len(role_order), len(cumulative_sets)))

    for s_idx, (set_name, _, cand_set) in enumerate(cumulative_sets):
        row_m = {"skill_set_incremented": set_name, "ingredients": ", ".join(INGREDIENT_LABELS[k] for k in increment_sequence if k in cand_set)}
        for r_idx, r_name in enumerate(role_order):
            req_weights = role_required_ingredients[r_name]
            total_w = sum(req_weights.values()) or 1.0
            matched_w = sum(w for k_ing, w in req_weights.items() if k_ing in cand_set)
            pct_match = round((matched_w / total_w) * 100.0, 1)
            match_matrix[r_idx, s_idx] = pct_match
            row_m[f"{r_name} Match (%)"] = pct_match
        t3_rows.append(row_m)

    table3_df = pd.DataFrame(t3_rows)

    # Export all Pandas tables to Excel so user can inspect them directly
    with pd.ExcelWriter(OUTPUT_MATCH_EXCEL, engine="openpyxl") as writer:
        table1_df.to_excel(writer, sheet_name="1_Skill_Set_Incremented", index=False)
        table2_df.to_excel(writer, sheet_name="2_Job_Skill_Sets_EDA", index=False)
        table3_df.to_excel(writer, sheet_name="3_Skill_Job_Match_Percent", index=False)
        role_eda_df.to_excel(writer, sheet_name="4_Per_Role_Job_Cards_EDA", index=False)

    market_sk_samples = (
        clean_sk_df["skills_count"].values.astype(float)
        if not clean_sk_df.empty
        else df_top["skills_count"].values.astype(float)
    )
    market_sal_samples = (
        clean_sal_df["salary_eur"].values.astype(float)
        if len(clean_sal_df) >= 4
        else np.concatenate(list(per_role_sal_samples.values()))
    )

    return {
        "df_top": df_top,
        "role_order": role_order,
        "role_eda_df": role_eda_df,
        "role_whole_skill_sets": role_whole_skill_sets,
        "market_sk_samples": market_sk_samples,
        "market_sal_samples": market_sal_samples,
        "per_role_sal_samples": per_role_sal_samples,
        "per_role_sk_samples": per_role_sk_samples,
        "sal_outliers_removed": sal_outliers_removed,
        "sk_outliers_removed": sk_outliers_removed,
        "ordered_tech_skills": ordered_tech_skills,
        "role_tier_map": role_tier_map,
        "cumulative_sets": cumulative_sets,
        "table1_df": table1_df,
        "table2_df": table2_df,
        "table3_df": table3_df,
        "match_matrix": match_matrix,
    }


def run_pandas_eda(raw_df: pd.DataFrame, source_path: Path) -> tuple[pd.DataFrame, dict]:
    df = standardize_single_dataset(raw_df)
    raw_sal_df = parse_salary_observations(df)
    eda_bundle = compute_per_role_eda_and_tables(df, raw_sal_df)

    print("=" * 80)
    print(f"SINGLE-FILE PANDAS EDA REPORT  |  Input: {source_path.name}")
    print(f"Raw Rows: {len(raw_df)}  ->  Cleaned Tech Jobs (Top 6 Roles): {len(eda_bundle['df_top'])}")
    print(
        f"Box-and-Whisker (IQR) Outliers Removed in Code: "
        f"{eda_bundle['sal_outliers_removed']} salary pts, {eda_bundle['sk_outliers_removed']} skill-count pts"
    )
    print("=" * 80)
    print("\n[PER-ROLE BELL-CURVE EDA SUMMARY (IQR-CLEANED SALARIES & SKILLS)]:")
    print(eda_bundle["role_eda_df"].to_string(index=False))

    print("\n[TABLE 2: JOB SKILL SETS & AVERAGE SALARIES FROM EDA]:")
    print(eda_bundle["table2_df"].to_string(index=False))

    print("\n[TABLE 3: ITERATIVE SKILL-SET vs. JOB-SKILL-SET MATCHING (%)]:")
    print(eda_bundle["table3_df"].drop(columns=["ingredients"]).to_string(index=False))
    print(f"\nSaved Pandas Tables to: {OUTPUT_MATCH_EXCEL}")

    return df, eda_bundle


# ==============================================================================
# 4. Light-Theme Charts (6-Color Harmony Starting with Green!)
# ==============================================================================

def _style_light_axes(ax=None) -> None:
    ax = ax or plt.gca()
    ax.set_facecolor("#FFFFFF")
    for s in ("top", "right"):
        ax.spines[s].set_visible(False)
    for s in ("bottom", "left"):
        ax.spines[s].set_color("#CBD5E1")
    ax.tick_params(colors=PALETTE["text_body"], labelsize=8.8)


def _normal_pdf(x: np.ndarray, mean: float, std: float) -> np.ndarray:
    std = max(std, 1e-6)
    return (1.0 / (std * np.sqrt(2.0 * np.pi))) * np.exp(-0.5 * ((x - mean) / std) ** 2)


def generate_all_charts(eda_bundle: dict, show_plots: bool = False) -> dict[str, Path]:
    CHARTS_DIR.mkdir(parents=True, exist_ok=True)
    PPTX_CHARTS_DIR.mkdir(parents=True, exist_ok=True)
    plt.rcParams["font.sans-serif"] = "Segoe UI"
    imgs: dict[str, Path] = {}

    df_top: pd.DataFrame = eda_bundle["df_top"]
    role_order: list[str] = eda_bundle["role_order"]
    role_eda_df: pd.DataFrame = eda_bundle["role_eda_df"].set_index("job_role")
    n_total = max(len(df_top), 1)
    role_color_map = {r: HARMONY_6[i % len(HARMONY_6)] for i, r in enumerate(role_order)}

    # ------------------------------------------------------------------
    # 1. Streamlined 6-Stage Fancy Gantt Chart
    # ------------------------------------------------------------------
    phases = [
        ("Scope", "2026-11-15", "2026-11-18", HARMONY_6[0]),
        ("Dataset Collection", "2026-11-19", "2026-11-23", HARMONY_6[1]),
        ("Filtering", "2026-11-24", "2026-11-26", HARMONY_6[2]),
        ("Cleaning & Deduplication", "2026-11-27", "2026-11-30", HARMONY_6[3]),
        ("Exploratory Data Analysis", "2026-12-01", "2026-12-04", HARMONY_6[4]),
        ("Visualization & Insights", "2026-12-05", "2026-12-08", HARMONY_6[5]),
    ]
    fig_g, ax_g = plt.subplots(figsize=(11.6, 4.9), dpi=220, facecolor="#FFFFFF")
    ax_g.set_facecolor("#FFFFFF")
    for s in ("top", "right", "left"):
        ax_g.spines[s].set_visible(False)
    ax_g.spines["bottom"].set_color("#CBD5E1")

    base_dt = datetime(2026, 11, 15)
    total_days = 24
    y_positions = list(range(len(phases) - 1, -1, -1))

    prev_end_x, prev_y = None, None
    for idx, (p_label, s_str, e_str, p_col) in enumerate(phases):
        y = y_positions[idx]
        s_dt = datetime.strptime(s_str, "%Y-%m-%d")
        e_dt = datetime.strptime(e_str, "%Y-%m-%d")
        start_x = (s_dt - base_dt).days
        dur = (e_dt - s_dt).days + 1

        ax_g.add_patch(FancyBboxPatch(
            (0, y - 0.28), total_days, 0.56,
            boxstyle="round,pad=0.0,rounding_size=0.24",
            facecolor="#F8FAFC", edgecolor="#E2E8F0", linewidth=0.8, zorder=1,
        ))
        ax_g.add_patch(FancyBboxPatch(
            (start_x + 0.08, y - 0.25), dur - 0.16, 0.50,
            boxstyle="round,pad=0.0,rounding_size=0.24",
            facecolor=p_col, edgecolor="none", alpha=0.93, zorder=3,
        ))
        if prev_end_x is not None and prev_y is not None:
            ax_g.plot([prev_end_x, start_x + 0.1], [prev_y - 0.23, y + 0.23], color="#94A3B8", linestyle=":", linewidth=1.3, zorder=2)
        prev_end_x, prev_y = start_x + dur - 0.1, y

        short_dates = f"{s_dt.strftime('%d %b')} – {e_dt.strftime('%d %b')}"
        if idx < 5:
            ax_g.text(start_x + dur + 0.4, y, short_dates, ha="left", va="center", color=p_col, fontsize=9.5, fontweight="bold", zorder=4)
        else:
            ax_g.text(start_x - 0.4, y, short_dates, ha="right", va="center", color=p_col, fontsize=9.5, fontweight="bold", zorder=4)

    ax_g.set_yticks(y_positions)
    ax_g.set_yticklabels([p[0] for p in phases], fontsize=11, fontweight="bold", color=PALETTE["text_main"])
    ax_g.tick_params(axis="y", length=0, pad=10)
    tick_days = [0, 5, 10, 15, 19, 23]
    ax_g.set_xticks(tick_days)
    ax_g.set_xticklabels([(base_dt + pd.Timedelta(days=d)).strftime("%d %b") for d in tick_days], fontsize=9.5, color=PALETTE["text_muted"], fontweight="bold")
    ax_g.set_xlim(-0.3, total_days + 0.5)
    ax_g.set_ylim(-0.65, len(phases) - 0.35)
    ax_g.grid(axis="x", linestyle="--", color="#E2E8F0", zorder=0)
    ax_g.set_title("Project Schedule (15 Nov – 08 Dec 2026)", fontsize=13, fontweight="bold", color=PALETTE["text_main"], loc="left", pad=12)
    fig_g.tight_layout()
    p_gantt = PPTX_CHARTS_DIR / "gantt_timeline_wide.png"
    fig_g.savefig(p_gantt, facecolor="#FFFFFF")
    plt.close(fig_g)
    imgs["gantt"] = p_gantt

    # Remove deprecated per-role bell curve PNGs if present from older runs
    for old_f in ("per_role_salary_bell_curves.png", "per_role_skills_bell_curves.png"):
        old_p = PPTX_CHARTS_DIR / old_f
        if old_p.exists():
            old_p.unlink()

    # ------------------------------------------------------------------
    # 2. ONLY 2 Market Bell Curves:
    #    (A) Skill Set Size Required to Land a Tech Job
    #    (B) Annual Salary Distribution Across Tech Jobs (€k)
    # ------------------------------------------------------------------
    mkt_sk = eda_bundle["market_sk_samples"]
    mu_sk = float(np.mean(mkt_sk))
    med_sk = float(np.median(mkt_sk))
    sd_sk = max(float(np.std(mkt_sk, ddof=1)) if len(mkt_sk) > 1 else 1.2, 0.75)

    plt.figure(figsize=(5.75, 4.95), dpi=220, facecolor="#FFFFFF")
    _style_light_axes()
    c_sk = HARMONY_6[0]  # Green first!
    bins_mk = np.arange(-0.5, max(float(np.max(mkt_sk)), 6.0) + 1.5, 1.0)
    plt.hist(mkt_sk, bins=bins_mk, density=True, color=c_sk, alpha=0.22, edgecolor=c_sk, rwidth=0.82, label="Observed Tech Jobs")
    xs_mk = np.linspace(-0.5, max(float(np.max(mkt_sk)) + 1.2, mu_sk + 3.1 * sd_sk), 240)
    plt.plot(xs_mk, _normal_pdf(xs_mk, mu_sk, sd_sk), color=c_sk, linewidth=2.6, label="Normal Curve")
    xb_mk = np.linspace(max(-0.5, mu_sk - sd_sk), mu_sk + sd_sk, 120)
    plt.fill_between(xb_mk, _normal_pdf(xb_mk, mu_sk, sd_sk), color=c_sk, alpha=0.18, label=f"±1σ ({sd_sk:.2f} skills)")
    plt.axvline(mu_sk, color=HARMONY_6[2], linestyle="--", linewidth=2.0, label=f"Mean = {mu_sk:.2f} skills")
    plt.axvline(med_sk, color=PALETTE["text_main"], linestyle=":", linewidth=1.8, label=f"Median = {med_sk:.1f} skills")
    plt.title("Skill Sets Needed to Land a Tech Job", color=PALETTE["text_main"], fontsize=12.2, fontweight="bold", loc="left", pad=10)
    plt.xlabel("Number of Required Skills in Skill Set", fontsize=9.2, color=PALETTE["text_muted"])
    plt.ylabel("Probability Density", fontsize=9.2, color=PALETTE["text_muted"])
    plt.legend(fontsize=8.2, facecolor="#F8FAFC", edgecolor="#CBD5E1", loc="upper right")
    plt.grid(axis="y", linestyle="--", color="#E2E8F0")
    plt.tight_layout()
    p_mkt_sk = PPTX_CHARTS_DIR / "market_skills_bell_curve.png"
    plt.savefig(p_mkt_sk, facecolor="#FFFFFF")
    plt.close()
    imgs["market_skills_bell"] = p_mkt_sk

    mkt_sal_k = eda_bundle["market_sal_samples"] / 1000.0
    mu_sal = float(np.mean(mkt_sal_k))
    med_sal = float(np.median(mkt_sal_k))
    sd_sal = max(float(np.std(mkt_sal_k, ddof=1)) if len(mkt_sal_k) > 1 else 10.0, 6.5)

    plt.figure(figsize=(5.75, 4.95), dpi=220, facecolor="#FFFFFF")
    _style_light_axes()
    c_sal = HARMONY_6[1]  # Blue second!
    plt.hist(mkt_sal_k, bins=min(8, max(4, len(mkt_sal_k) // 2)), density=True, color=c_sal, alpha=0.22, edgecolor=c_sal, rwidth=0.84, label="Observed Salaries")
    x_lo_s, x_hi_s = max(25.0, mu_sal - 3.2 * sd_sal), mu_sal + 3.2 * sd_sal
    xs_ms = np.linspace(x_lo_s, x_hi_s, 240)
    plt.plot(xs_ms, _normal_pdf(xs_ms, mu_sal, sd_sal), color=c_sal, linewidth=2.6, label="Normal Curve")
    xb_ms = np.linspace(max(x_lo_s, mu_sal - sd_sal), min(x_hi_s, mu_sal + sd_sal), 120)
    plt.fill_between(xb_ms, _normal_pdf(xb_ms, mu_sal, sd_sal), color=c_sal, alpha=0.18, label=f"±1σ (€{sd_sal:.1f}k)")
    plt.axvline(mu_sal, color=HARMONY_6[2], linestyle="--", linewidth=2.0, label=f"Mean = €{mu_sal:.1f}k")
    plt.axvline(med_sal, color=PALETTE["text_main"], linestyle=":", linewidth=1.8, label=f"Median = €{med_sal:.1f}k")
    plt.title("Annual Salary Across Tech Jobs (EUR)", color=PALETTE["text_main"], fontsize=12.2, fontweight="bold", loc="left", pad=10)
    plt.xlabel("Annual Gross Salary (€k)", fontsize=9.2, color=PALETTE["text_muted"])
    plt.ylabel("Probability Density", fontsize=9.2, color=PALETTE["text_muted"])
    plt.legend(fontsize=8.2, facecolor="#F8FAFC", edgecolor="#CBD5E1", loc="upper right")
    plt.grid(axis="y", linestyle="--", color="#E2E8F0")
    plt.tight_layout()
    p_mkt_sal = PPTX_CHARTS_DIR / "market_salary_bell_curve.png"
    plt.savefig(p_mkt_sal, facecolor="#FFFFFF")
    plt.close()
    imgs["market_salary_bell"] = p_mkt_sal

    # ------------------------------------------------------------------
    # 3. Visual Overview PNG of the 6 Job Role Cards (for Word Report Sync;
    #    PowerPoint Slide 6 also renders crisp native editable Fancy Cards)
    # ------------------------------------------------------------------
    fig_jc, axes_jc = plt.subplots(2, 3, figsize=(11.9, 5.25), dpi=220, facecolor="#F8FAFC")
    for idx, r_name in enumerate(role_order[:6]):
        ax = axes_jc.flatten()[idx]
        ax.set_facecolor("#FFFFFF")
        ax.set_xlim(0, 10)
        ax.set_ylim(0, 10)
        ax.set_xticks([])
        ax.set_yticks([])
        acc = role_color_map[r_name]
        for sp in ax.spines.values():
            sp.set_color("#CBD5E1")
            sp.set_linewidth(1.1)
        ax.add_patch(FancyBboxPatch((0, 9.25), 10, 0.75, boxstyle="square,pad=0", facecolor=acc, edgecolor="none"))
        n_ann = int(role_eda_df.loc[r_name, "jobs_posted"])
        s_mean = int(role_eda_df.loc[r_name, "mean_salary_eur"])
        s_min = int(role_eda_df.loc[r_name, "min_salary_eur"])
        s_max = int(role_eda_df.loc[r_name, "max_salary_eur"])
        whole_sk = " • ".join(eda_bundle["role_whole_skill_sets"][r_name])

        ax.text(0.5, 8.15, r_name, fontsize=11.0, fontweight="bold", color=acc, va="center")
        ax.text(9.5, 8.15, f"{n_ann} Announcements", fontsize=8.4, fontweight="bold", color="#FFFFFF",
                ha="right", va="center", bbox={"boxstyle": "round,pad=0.28", "facecolor": acc, "edgecolor": "none"})
        ax.add_patch(FancyBboxPatch((0.45, 5.05), 9.1, 2.15, boxstyle="round,pad=0.1,rounding_size=0.25",
                                    facecolor="#F8FAFC", edgecolor="#E2E8F0", linewidth=0.9))
        ax.text(0.75, 6.55, "ANNUAL SALARY (EUR)", fontsize=7.5, fontweight="bold", color=PALETTE["text_muted"])
        ax.text(0.75, 5.55, f"Mean: €{s_mean:,}   |   Min: €{s_min:,}   |   Max: €{s_max:,}",
                fontsize=8.5, fontweight="bold", color=PALETTE["text_main"])
        ax.text(0.5, 4.20, "REQUIRED SKILL SET (WHOLE):", fontsize=7.6, fontweight="bold", color=acc)
        import textwrap
        wrapped_sk = "\n".join(textwrap.wrap(whole_sk, width=42))
        ax.text(0.5, 3.65, wrapped_sk, fontsize=8.2, fontweight="bold", color=PALETTE["text_body"], va="top", linespacing=1.35)
    for j in range(len(role_order), 6):
        axes_jc.flatten()[j].axis("off")
    fig_jc.tight_layout()
    p_jcards = PPTX_CHARTS_DIR / "job_role_cards_overview.png"
    fig_jc.savefig(p_jcards, facecolor="#F8FAFC")
    plt.close(fig_jc)
    imgs["job_cards_png"] = p_jcards

    # ------------------------------------------------------------------
    # 4. In-Demand Tech Roles & Average Skills Needed per Role
    #    Using Exact 6-Color Harmony Starting with Green!
    # ------------------------------------------------------------------
    plt.figure(figsize=(5.8, 4.95), dpi=220, facecolor="#FFFFFF")
    _style_light_axes()
    counts_vec = [int(role_eda_df.loc[r, "jobs_posted"]) for r in role_order]
    plt.bar(role_order, counts_vec, color=[role_color_map[r] for r in role_order], width=0.56)
    plt.title("Most In-Demand Tech Roles", color=PALETTE["text_main"], fontsize=12, fontweight="bold", loc="left", pad=10)
    plt.ylabel("Available Postings", color=PALETTE["text_muted"], fontsize=9.2)
    plt.ylim(0, max(counts_vec + [1]) * 1.15)
    plt.xticks(rotation=24, ha="right", fontsize=8.6, fontweight="bold")
    plt.grid(axis="y", linestyle="--", color="#E2E8F0")
    plt.tight_layout()
    p_roles = PPTX_CHARTS_DIR / "roles_vertical.png"
    plt.savefig(p_roles, facecolor="#FFFFFF")
    plt.close()
    imgs["roles"] = p_roles

    # Right companion chart: Average Number of Skills Each Job Role Needs
    plt.figure(figsize=(5.8, 4.95), dpi=220, facecolor="#FFFFFF")
    _style_light_axes()
    mean_sk_vec = [float(role_eda_df.loc[r, "mean_skills"]) for r in role_order]
    plt.bar(role_order, mean_sk_vec, color=[role_color_map[r] for r in role_order], width=0.56)
    plt.title("Average Number of Skills Needed per Job Role", color=PALETTE["text_main"], fontsize=11.8, fontweight="bold", loc="left", pad=10)
    plt.ylabel("Required Skills", color=PALETTE["text_muted"], fontsize=9.0)
    plt.ylim(0, max(mean_sk_vec + [1.0]) * 1.18)
    plt.xticks(rotation=24, ha="right", fontsize=8.6, fontweight="bold")
    plt.grid(axis="y", linestyle="--", color="#E2E8F0")
    plt.tight_layout()
    p_avg_sk = PPTX_CHARTS_DIR / "avg_skills_per_role_vertical.png"
    plt.savefig(p_avg_sk, facecolor="#FFFFFF")
    plt.close()
    imgs["avg_skills_role"] = p_avg_sk

    # ------------------------------------------------------------------
    # 5. Experience & Language Requirements (Swapped BEFORE Skill Requirements!)
    #    Using Harmonious Colors Starting with Green!
    # ------------------------------------------------------------------
    plt.figure(figsize=(5.7, 4.95), dpi=220, facecolor="#FFFFFF")
    _style_light_axes()
    ec = df_top["experience_level"].value_counts()
    exp_order = [k for k in ["senior", "mid-level", "junior"] if k in ec.index]
    exp_vals = [int(ec[k]) for k in exp_order]
    plt.bar([k.title() for k in exp_order], exp_vals, color=HARMONY_6[: len(exp_order)], width=0.46)
    plt.ylim(0, max(exp_vals + [1]) * 1.15)
    plt.ylabel("Available Postings", fontsize=9.2, color=PALETTE["text_muted"])
    plt.xticks(fontsize=9.8, fontweight="bold")
    plt.title("Experience Level Distribution", color=PALETTE["text_main"], fontsize=12, fontweight="bold", loc="left", pad=10)
    plt.grid(axis="y", linestyle="--", color="#E2E8F0")
    plt.tight_layout()
    p_exp_only = PPTX_CHARTS_DIR / "experience_vertical.png"
    plt.savefig(p_exp_only, facecolor="#FFFFFF")
    plt.close()
    imgs["exp_only"] = p_exp_only

    plt.figure(figsize=(5.9, 4.95), dpi=220, facecolor="#FFFFFF")
    _style_light_axes()
    lbr = df_top.groupby("job_role")[["english", "german"]].mean().mul(100).loc[role_order]
    xp = np.arange(len(lbr))
    wb = 0.36
    plt.bar(xp - wb / 2, lbr["english"].values, width=wb, label="English (%)", color=HARMONY_6[0])  # Green first!
    plt.bar(xp + wb / 2, lbr["german"].values, width=wb, label="German (%)", color=HARMONY_6[1])   # Blue second!
    plt.xticks(xp, lbr.index, rotation=22, ha="right", fontsize=8.6, fontweight="bold")
    plt.ylim(0, 114)
    plt.ylabel("% of Role Postings", fontsize=9.2, color=PALETTE["text_muted"])
    plt.title("English vs. German Requirement by Role (%)", color=PALETTE["text_main"], fontsize=12, fontweight="bold", loc="left", pad=10)
    plt.legend(fontsize=8.8, facecolor="#F8FAFC", edgecolor="#CBD5E1", ncol=2, loc="upper right")
    plt.grid(axis="y", linestyle="--", color="#E2E8F0")
    plt.tight_layout()
    p_lang_only = PPTX_CHARTS_DIR / "language_vertical.png"
    plt.savefig(p_lang_only, facecolor="#FFFFFF")
    plt.close()
    imgs["lang_only"] = p_lang_only

    # ------------------------------------------------------------------
    # 6. Skill Requirements Across Job Roles — 3 Y-Axis Levels ONLY:
    #    1 = Privilege, 2 = High Demand, 3 = Essential
    #    Skill Bar Colors: Orange & Green exchanged, Black replaced with Amber!
    #    [Orange, Blue, Red, Green, Violet, Amber]
    # ------------------------------------------------------------------
    skill_bar_colors = [
        "#EA580C",  # 1. Orange (exchanged with Green)
        "#2563EB",  # 2. Blue
        "#DC2626",  # 3. Red
        "#16A34A",  # 4. Green (exchanged with Orange)
        "#7C3AED",  # 5. Violet
        "#FBBF24",  # 6. Amber (replaces Black)
    ]
    top6_skills = df_top[eda_bundle["ordered_tech_skills"]].sum().sort_values(ascending=False).head(6).index.tolist()
    role_tier_map: dict[str, dict[str, int]] = eda_bundle["role_tier_map"]

    plt.figure(figsize=(11.8, 5.15), dpi=220, facecolor="#FFFFFF")
    _style_light_axes()
    x_r = np.arange(len(role_order))
    bw = 0.125
    offsets = np.linspace(-2.5 * bw, 2.5 * bw, len(top6_skills))

    for k_idx, (off, sk_col) in enumerate(zip(offsets, top6_skills)):
        c_hex = skill_bar_colors[k_idx % len(skill_bar_colors)]
        y_levels = [role_tier_map[r_name].get(sk_col, 1) for r_name in role_order]
        plt.bar(
            x_r + off, y_levels, width=bw,
            label=SKILL_LABELS.get(sk_col, sk_col.upper()),
            color=c_hex, edgecolor="#FFFFFF", linewidth=0.7, zorder=3,
        )

    plt.yticks(
        [1, 2, 3],
        ["Privilege", "High Demand", "Essential"],
        fontsize=10.5, fontweight="bold", color=PALETTE["text_main"],
    )
    plt.ylim(0, 3.65)
    plt.xticks(x_r, role_order, rotation=12, ha="right", fontsize=9.8, fontweight="bold", color=PALETTE["text_main"])
    plt.ylabel("Requirement Level", color=PALETTE["text_muted"], fontsize=9.5, fontweight="bold")
    plt.title("Skill Requirements Across Job Roles (Privilege • High Demand • Essential)", color=PALETTE["text_main"], fontsize=12.5, fontweight="bold", loc="left", pad=12)
    plt.legend(fontsize=9.0, facecolor="#F8FAFC", edgecolor="#CBD5E1", ncol=6, loc="upper right")
    plt.grid(axis="y", linestyle="--", color="#CBD5E1", linewidth=1.0, zorder=0)
    plt.tight_layout()
    p_role_tiers = PPTX_CHARTS_DIR / "role_skills_three_levels_vertical.png"
    plt.savefig(p_role_tiers, facecolor="#FFFFFF")
    plt.close()
    imgs["role_skills_levels"] = p_role_tiers

    # ------------------------------------------------------------------
    # 7. Final Slide ("The Showroom"):
    #    - Y-Axis: Job Names with Average Salary (€k) & Mean Skills underneath
    #    - X-Axis: Incremented Skill Sets (`English` -> ... -> `+ German` at end)
    #    - Intersections: Vertical Column Bars in 6-Color Harmony (Green first!)
    #      showing exact `%` probability of matching each job's skill set!
    # ------------------------------------------------------------------
    cumulative_sets = eda_bundle["cumulative_sets"]
    match_matrix: np.ndarray = eda_bundle["match_matrix"]
    n_roles = len(role_order)
    n_sets = len(cumulative_sets)

    fig_sh, axes_sh = plt.subplots(
        n_roles, 1,
        figsize=(12.0, 5.55),
        dpi=220,
        sharex=True,
        facecolor="#FFFFFF",
    )
    if n_roles == 1:
        axes_sh = [axes_sh]

    x_pos = np.arange(n_sets)

    for r_idx, r_name in enumerate(role_order):
        ax = axes_sh[r_idx]
        ax.set_facecolor("#F8FAFC" if r_idx % 2 == 1 else "#FFFFFF")
        for s in ("top", "right"):
            ax.spines[s].set_visible(False)
        ax.spines["left"].set_color("#CBD5E1")
        ax.spines["bottom"].set_color("#CBD5E1")

        r_col = HARMONY_6[r_idx % len(HARMONY_6)]  # Green, Blue, Red, Orange, Violet, Black!
        avg_sal_k = float(role_eda_df.loc[r_name, "mean_salary_eur"]) / 1000.0
        mean_sk_r = float(role_eda_df.loc[r_name, "mean_skills"])

        vals = match_matrix[r_idx, :]
        bars = ax.bar(x_pos, vals, width=0.52, color=r_col, alpha=0.90, edgecolor="#FFFFFF", linewidth=0.6, zorder=3)

        for b, v in zip(bars, vals):
            ax.text(
                b.get_x() + b.get_width() / 2,
                min(v + 5.0, 104.0),
                f"{v:.0f}%",
                ha="center", va="bottom", fontsize=7.3, fontweight="bold", color="#0F172A",
            )

        ax.set_ylim(0, 128)
        ax.set_yticks([0, 50, 100])
        ax.set_yticklabels(["", "50%", "100%"], fontsize=7.0, color=PALETTE["text_muted"])
        ax.grid(axis="y", linestyle=":", color="#CBD5E1", zorder=0)

        # Y-axis Job Name + Average Salary ONLY (skill count removed per user request)
        y_label = f"{r_name}\n(Avg €{avg_sal_k:.0f}k)"
        ax.set_ylabel(
            y_label,
            rotation=0,
            ha="right",
            va="center",
            labelpad=12,
            fontsize=8.3,
            fontweight="bold",
            color=r_col,
        )

    axes_sh[-1].set_xticks(x_pos)
    axes_sh[-1].set_xticklabels(
        [cs[1] for cs in cumulative_sets],
        fontsize=7.2,
        fontweight="bold",
        color=PALETTE["text_main"],
    )

    fig_sh.subplots_adjust(left=0.20, right=0.985, top=0.96, bottom=0.11, hspace=0.18)
    p_showroom = PPTX_CHARTS_DIR / "final_showroom_skill_job_matrix.png"
    fig_sh.savefig(p_showroom, facecolor="#FFFFFF")
    plt.close(fig_sh)
    imgs["showroom"] = p_showroom

    if show_plots:
        plt.show()

    return imgs


# ==============================================================================
# 5. Clean 11-Slide Light-Theme PowerPoint Builder
# ==============================================================================

def build_dynamic_rq_answers(eda_bundle: dict) -> list[tuple[str, str]]:
    """
    Builds 5 plain-English Outcomes & Insights cards corresponding 1-to-1 to the 5 Research Questions.
    Contains NO percentages, NO statistical terms (mean/median), and NO question marks.
    """
    df_top: pd.DataFrame = eda_bundle["df_top"]
    role_df: pd.DataFrame = eda_bundle["role_eda_df"]

    pretty_names = {
        "sql": "SQL",
        "python": "Python",
        "bi": "BI / Excel",
        "js_ts": "JS / TS",
        "cpp_csharp": "C++ / C#",
        "java": "Java",
        "cloud": "Cloud",
        "docker_k8s": "Docker / K8s",
        "ai_ml": "AI / ML",
        "sap_erp": "SAP / ERP",
    }

    # Insight 1: Most in-demand tech jobs
    r_names = role_df["job_role"].tolist()
    r1 = r_names[0]
    r2 = r_names[1] if len(r_names) > 1 else r1
    r3 = r_names[2] if len(r_names) > 2 else r2
    r4 = r_names[3] if len(r_names) > 3 else r3
    ans1 = (
        f"{r1} and {r2} are the most in-demand tech roles in Berlin, "
        f"followed by {r3} and {r4}."
    )

    # Insight 2: Most frequently required technical skills
    sk_cols = eda_bundle["ordered_tech_skills"]
    top_sk_keys = df_top[sk_cols].sum().sort_values(ascending=False).head(4).index.tolist()
    top_sk_labels = [pretty_names.get(k, SKILL_LABELS.get(k, k.upper())) for k in top_sk_keys]
    if len(top_sk_labels) >= 2:
        top_sk_txt = ", ".join(top_sk_labels[:-1]) + f", and {top_sk_labels[-1]}"
    else:
        top_sk_txt = ", ".join(top_sk_labels)
    ans2 = (
        f"{top_sk_txt} are the most frequently required technical skills "
        f"across Berlin tech job announcements."
    )

    # Insight 3: How skill requirements differ across job roles
    max_sk_row = role_df.sort_values("mean_skills", ascending=False).iloc[0]
    min_sk_row = role_df.sort_values("mean_skills", ascending=True).iloc[0]
    ess_max = [pretty_names.get(k, SKILL_LABELS.get(k, k)) for k, t in eda_bundle["role_tier_map"][max_sk_row["job_role"]].items() if t == 3]
    ess_min = [pretty_names.get(k, SKILL_LABELS.get(k, k)) for k, t in eda_bundle["role_tier_map"][min_sk_row["job_role"]].items() if t == 3]
    ans3 = (
        f"{max_sk_row['job_role']} requires the broadest multi-tool stack ({', '.join(ess_max)}), "
        f"whereas {min_sk_row['job_role']} focuses on specialized {' and '.join(ess_min)} tools."
    )

    # Insight 4: Experience & language requirements
    exp_ranked = df_top["experience_level"].value_counts().index.tolist()
    top_e1 = exp_ranked[0].title() if exp_ranked else "Senior"
    top_e2 = exp_ranked[1].title() if len(exp_ranked) > 1 else "Mid-Level"
    low_e = exp_ranked[-1].title() if len(exp_ranked) > 2 else "Junior"
    de_by_role = df_top.groupby("job_role")["german"].mean().sort_values(ascending=False)
    top_de_role = de_by_role.index[0]
    ans4 = (
        f"Most job announcements target {top_e1} and {top_e2} specialists rather than {low_e} roles. "
        f"English is the primary workplace language across tech roles, while German is most required in {top_de_role}."
    )

    # Insight 5: Salary ranges offered for different roles
    min_all = int(role_df["min_salary_eur"].min())
    max_all = int(role_df["max_salary_eur"].max())
    top_sal_row = role_df.sort_values("mean_salary_eur", ascending=False).iloc[0]
    second_sal_row = role_df.sort_values("mean_salary_eur", ascending=False).iloc[1] if len(role_df) > 1 else top_sal_row
    ans5 = (
        f"Offered annual tech salaries span €{min_all:,} to €{max_all:,}, "
        f"with {top_sal_row['job_role']} and {second_sal_row['job_role']} offering the highest pay packages."
    )

    answers = [ans1, ans2, ans3, ans4, ans5]
    return list(zip(RESEARCH_QUESTIONS[:5], answers))


def _set_bg(slide, hex_color: str) -> None:
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = hex_to_rgb(hex_color)


def _card(slide, left: float, top: float, w: float, h: float, bg: str = "#FFFFFF", border: str = "#CBD5E1"):
    shp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(w), Inches(h))
    if hasattr(shp, "adjustments") and len(shp.adjustments) > 0:
        shp.adjustments[0] = 0.03
    shp.fill.solid()
    shp.fill.fore_color.rgb = hex_to_rgb(bg)
    shp.line.color.rgb = hex_to_rgb(border)
    shp.line.width = Pt(1.0)
    return shp


def _bar(slide, left: float, top: float, w: float, h: float, color: str):
    b = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(w), Inches(h))
    b.fill.solid()
    b.fill.fore_color.rgb = hex_to_rgb(color)
    b.line.fill.background()
    return b


def _txt(slide, left: float, top: float, w: float, h: float, text: str, size: float = 11, bold: bool = False, color: str = "#0F172A", align=PP_ALIGN.LEFT):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    p = tf.paragraphs[0]
    p.text = text
    p.alignment = align
    p.font.name = "Segoe UI"
    p.font.size = Pt(size)
    p.font.bold = bold
    p.font.color.rgb = hex_to_rgb(color)


def _header(slide, title: str) -> None:
    _set_bg(slide, PALETTE["bg_canvas"])
    _bar(slide, 0, 0, 13.333, 0.07, HARMONY_6[0])
    _txt(slide, 0.55, 0.28, 12.2, 0.48, title, size=20.5, bold=True, color=PALETTE["text_main"])


def _add_fitted_picture(slide, img_path: Path, box_left: float, box_top: float, box_w: float, box_h: float, pad: float = 0.14) -> None:
    """Places an image centered inside `(box_left, box_top, box_w, box_h)` preserving true aspect ratio."""
    if not img_path.exists():
        return
    with Image.open(img_path) as im:
        px_w, px_h = im.size
    if px_w <= 0 or px_h <= 0:
        return
    avail_w = max(box_w - 2 * pad, 0.2)
    avail_h = max(box_h - 2 * pad, 0.2)
    aspect = px_w / px_h
    if avail_w / avail_h > aspect:
        draw_h = avail_h
        draw_w = draw_h * aspect
    else:
        draw_w = avail_w
        draw_h = draw_w / aspect
    left = box_left + (box_w - draw_w) / 2.0
    top = box_top + (box_h - draw_h) / 2.0
    slide.shapes.add_picture(str(img_path), Inches(left), Inches(top), width=Inches(draw_w), height=Inches(draw_h))


def build_reformed_powerpoint(imgs: dict[str, Path], eda_bundle: dict, output_path: Path = OUTPUT_PPTX) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # ------------------------------------------------------------------
    # SLIDE 1: Problem Statement, Scope & Objectives
    # ------------------------------------------------------------------
    s1 = prs.slides.add_slide(blank)
    _set_bg(s1, PALETTE["bg_canvas"])
    _bar(s1, 0, 0, 13.333, 0.09, HARMONY_6[0])

    _txt(s1, 0.65, 0.45, 9.0, 0.30, "DATA ANALYTICS PROJECT PROPOSAL & EMPIRICAL REPORT", size=10, bold=True, color=HARMONY_6[0])
    _txt(s1, 0.65, 0.78, 12.0, 0.85, "Berlin Tech & Data Job Market Analytics:\nDemand, Skill Stacks, Workplace Requirements & Compensation", size=25, bold=True, color=PALETTE["text_main"])
    _txt(s1, 0.65, 1.72, 11.5, 0.30, "University of Europe for Applied Sciences  •  15/11/2026 – 08/12/2026  •  Team: Ahmed, Bhuwan, Chetan & Jean", size=10.5, color=PALETTE["text_muted"])

    _card(s1, 0.65, 2.25, 5.85, 2.05, bg=PALETTE["bg_soft_emerald"], border="#A7F3D0")
    _bar(s1, 0.65, 2.25, 0.09, 2.05, HARMONY_6[0])
    _txt(s1, 0.92, 2.45, 5.3, 0.30, "PROBLEM STATEMENT", size=10, bold=True, color=HARMONY_6[0])
    _txt(s1, 0.92, 2.95, 5.35, 0.85, "“How often can a tech graduate land a job in Berlin?”", size=20, bold=True, color=PALETTE["text_main"])

    _card(s1, 6.78, 2.25, 5.90, 2.05, bg=PALETTE["bg_soft_blue"], border="#93C5FD")
    _bar(s1, 6.78, 2.25, 0.09, 2.05, HARMONY_6[1])
    _txt(s1, 7.05, 2.45, 5.3, 0.30, "PROJECT SCOPE", size=10, bold=True, color=HARMONY_6[1])
    _txt(s1, 7.05, 2.90, 5.40, 1.05, "Primary focus on the Berlin metropolitan area regarding demanded tech roles for both English and German speakers.", size=15, bold=True, color=PALETTE["text_main"])

    _txt(s1, 0.65, 4.55, 4.0, 0.30, "PROJECT OBJECTIVES", size=10.5, bold=True, color=PALETTE["text_main"])
    objectives = [
        ("01", "Finding Relevant\nData Sources", HARMONY_6[0]),
        ("02", "Data Cleaning &\nSmart Deduplication", HARMONY_6[1]),
        ("03", "Exploratory Data\nAnalysis (EDA)", HARMONY_6[2]),
        ("04", "Visual Analytics &\nDecision Support", HARMONY_6[3]),
    ]
    ow, ogap = 2.86, 0.195
    for idx, (num, title_o, col_o) in enumerate(objectives):
        ox = 0.65 + idx * (ow + ogap)
        _card(s1, ox, 4.92, ow, 1.85)
        _bar(s1, ox, 4.92, ow, 0.07, col_o)
        _txt(s1, ox + 0.18, 5.15, 0.9, 0.30, f"OBJ {num}", size=9.5, bold=True, color=col_o)
        _txt(s1, ox + 0.18, 5.52, ow - 0.32, 0.85, title_o, size=14, bold=True, color=PALETTE["text_main"])

    # ------------------------------------------------------------------
    # SLIDE 2: Dataset Sources — All 3 Real-World Companies, Logos & Official Websites
    #          in ONE Fancy Card (BEFORE Research Questions)
    # ------------------------------------------------------------------
    s_src = prs.slides.add_slide(blank)
    _header(s_src, "Real-World Data Providers & Official Websites")

    card_left, card_top, card_w, card_h = 0.95, 1.15, 11.43, 5.75
    _card(s_src, card_left, card_top, card_w, card_h, bg="#FFFFFF", border="#CBD5E1")
    _bar(s_src, card_left, card_top, card_w, 0.10, HARMONY_6[0])
    _txt(
        s_src, card_left + 0.45, card_top + 0.28, card_w - 0.90, 0.36,
        "OFFICIAL JOB PLATFORMS & DATA PROVIDERS",
        size=11, bold=True, color=HARMONY_6[0],
    )

    src_bgs = [PALETTE["bg_soft_emerald"], PALETTE["bg_soft_blue"], "#FEF2F2", "#FFF7ED", PALETTE["bg_soft_violet"]]
    n_src = max(len(DATA_PROVIDERS), 1)
    avail_h = card_h - 1.00
    row_h = min(1.38, (avail_h - 0.22 * (n_src - 1)) / n_src)

    for idx, prov in enumerate(DATA_PROVIDERS):
        acc = HARMONY_6[idx % len(HARMONY_6)]
        r_bg = src_bgs[idx % len(src_bgs)]
        ry = card_top + 0.80 + idx * (row_h + 0.22)

        _card(s_src, card_left + 0.42, ry, card_w - 0.84, row_h, bg=r_bg, border=PALETTE["border"])
        _bar(s_src, card_left + 0.42, ry, 0.10, row_h, acc)

        # Crisp white photo/logo container holding the real company logo image
        logo_box_x = card_left + 0.78
        logo_box_y = ry + 0.14
        logo_box_w = 2.95
        logo_box_h = row_h - 0.28
        _card(s_src, logo_box_x, logo_box_y, logo_box_w, logo_box_h, bg="#FFFFFF", border="#CBD5E1")
        _add_fitted_picture(s_src, Path(prov["logo"]), logo_box_x, logo_box_y, logo_box_w, logo_box_h, pad=0.16)

        # Company name, subtitle, and clickable real-world official website
        info_x = logo_box_x + logo_box_w + 0.36
        info_w = card_w - (info_x - card_left) - 0.65
        _txt(s_src, info_x, ry + 0.14, info_w, 0.40, prov["name"], size=17.5, bold=True, color=PALETTE["text_main"])
        _txt(s_src, info_x, ry + 0.54, info_w, 0.30, prov.get("subtitle", ""), size=10.5, bold=False, color=PALETTE["text_muted"])

        # Clickable official website hyperlink
        tb_url = s_src.shapes.add_textbox(Inches(info_x), Inches(ry + 0.88), Inches(info_w), Inches(0.36))
        tf_url = tb_url.text_frame
        tf_url.word_wrap = True
        tf_url.margin_left = Inches(0.04)
        tf_url.margin_top = Inches(0.01)
        p_url = tf_url.paragraphs[0]
        r_lbl = p_url.add_run()
        r_lbl.text = "Official Website:  "
        r_lbl.font.name = "Segoe UI"
        r_lbl.font.size = Pt(11)
        r_lbl.font.bold = True
        r_lbl.font.color.rgb = hex_to_rgb(PALETTE["text_body"])

        r_link = p_url.add_run()
        r_link.text = prov["website"]
        r_link.hyperlink.address = prov["website"]
        r_link.font.name = "Segoe UI"
        r_link.font.size = Pt(11.5)
        r_link.font.bold = True
        r_link.font.color.rgb = hex_to_rgb(acc)

    # ------------------------------------------------------------------
    # SLIDE 3: Research Questions — Each Question in Its Own Small Fancy Card
    # ------------------------------------------------------------------
    s_rq = prs.slides.add_slide(blank)
    _header(s_rq, "Research Questions")

    rq_tints = [PALETTE["bg_soft_emerald"], PALETTE["bg_soft_blue"], "#FEF2F2", "#FFF7ED", PALETTE["bg_soft_violet"]]
    rq_w, rq_h = 3.85, 2.45
    rq_gap_x, rq_gap_y = 0.34, 0.38
    row1_x0 = 0.55
    row2_x0 = 0.55 + (rq_w + rq_gap_x) / 2.0

    for idx, q_text in enumerate(RESEARCH_QUESTIONS[:5]):
        cx = (row1_x0 + idx * (rq_w + rq_gap_x)) if idx < 3 else (row2_x0 + (idx - 3) * (rq_w + rq_gap_x))
        cy = 1.25 if idx < 3 else (1.25 + rq_h + rq_gap_y)
        acc = HARMONY_6[idx % len(HARMONY_6)]
        tint = rq_tints[idx % len(rq_tints)]

        _card(s_rq, cx, cy, rq_w, rq_h, bg="#FFFFFF", border="#CBD5E1")
        _bar(s_rq, cx, cy, rq_w, 0.08, acc)

        pill = s_rq.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(cx + 0.24), Inches(cy + 0.26), Inches(1.22), Inches(0.38),
        )
        pill.fill.solid()
        pill.fill.fore_color.rgb = hex_to_rgb(tint)
        pill.line.color.rgb = hex_to_rgb(acc)
        pill.line.width = Pt(1.0)
        pp = pill.text_frame.paragraphs[0]
        pp.text = f"QUESTION 0{idx + 1}"
        pp.alignment = PP_ALIGN.CENTER
        pp.font.name = "Segoe UI"
        pp.font.size = Pt(8.8)
        pp.font.bold = True
        pp.font.color.rgb = hex_to_rgb(acc)

        _txt(s_rq, cx + 0.24, cy + 0.84, rq_w - 0.48, 1.35, q_text, size=14.5, bold=True, color=PALETTE["text_main"])

    # ------------------------------------------------------------------
    # SLIDE 4: Streamlined 6-Stage Project Timeline Gantt Chart
    # ------------------------------------------------------------------
    s4 = prs.slides.add_slide(blank)
    _header(s4, "Research Timeline")
    _card(s4, 0.55, 0.98, 12.23, 6.02)
    if "gantt" in imgs:
        s4.shapes.add_picture(str(imgs["gantt"]), Inches(0.76), Inches(1.24), width=Inches(11.80))

    # ------------------------------------------------------------------
    # SLIDE 5: ONLY 2 Market Bell Curves:
    #          (1) Skill Sets Needed to Land a Tech Job
    #          (2) Annual Salary Across Tech Jobs (EUR)
    # ------------------------------------------------------------------
    s5 = prs.slides.add_slide(blank)
    _header(s5, "Tech Job Market Normal Distributions: Skill Sets & Salaries")
    _card(s5, 0.55, 0.98, 5.98, 6.02)
    if "market_skills_bell" in imgs:
        s5.shapes.add_picture(str(imgs["market_skills_bell"]), Inches(0.72), Inches(1.22), width=Inches(5.64))
    _card(s5, 6.75, 0.98, 6.03, 6.02)
    if "market_salary_bell" in imgs:
        s5.shapes.add_picture(str(imgs["market_salary_bell"]), Inches(6.92), Inches(1.22), width=Inches(5.68))

    # ------------------------------------------------------------------
    # SLIDE 6: 6 Job Role Fancy Cards — Announcements, Mean/Min/Max Salaries
    #          & Whole Required Skill Set (Replaces Per-Role Bell Curves!)
    # ------------------------------------------------------------------
    s6 = prs.slides.add_slide(blank)
    _header(s6, "Tech Job Role Profiles: Announcements, Salaries & Required Skill Sets")

    role_order: list[str] = eda_bundle["role_order"]
    role_eda_idx: pd.DataFrame = eda_bundle["role_eda_df"].set_index("job_role")
    whole_sets: dict[str, list[str]] = eda_bundle["role_whole_skill_sets"]
    card_tints = [PALETTE["bg_soft_emerald"], PALETTE["bg_soft_blue"], "#FEF2F2", "#FFF7ED", PALETTE["bg_soft_violet"], "#F8FAFC"]

    jc_w, jc_h = 3.90, 2.84
    jc_gx, jc_gy = 0.26, 0.30
    jc_x0, jc_y0 = 0.55, 1.02

    for idx, r_name in enumerate(role_order[:6]):
        col_i = idx % 3
        row_i = idx // 3
        cx = jc_x0 + col_i * (jc_w + jc_gx)
        cy = jc_y0 + row_i * (jc_h + jc_gy)
        acc = HARMONY_6[idx % len(HARMONY_6)]
        tint = card_tints[idx % len(card_tints)]

        n_ann = int(role_eda_idx.loc[r_name, "jobs_posted"])
        s_mean = int(role_eda_idx.loc[r_name, "mean_salary_eur"])
        s_min = int(role_eda_idx.loc[r_name, "min_salary_eur"])
        s_max = int(role_eda_idx.loc[r_name, "max_salary_eur"])
        sk_list_str = "  •  ".join(whole_sets.get(r_name, []))

        _card(s6, cx, cy, jc_w, jc_h, bg="#FFFFFF", border="#CBD5E1")
        _bar(s6, cx, cy, jc_w, 0.08, acc)

        # Role Title + Announcements Badge
        _txt(s6, cx + 0.18, cy + 0.18, 2.18, 0.42, r_name, size=12.6, bold=True, color=acc)

        ann_pill = s6.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(cx + jc_w - 1.66), Inches(cy + 0.18), Inches(1.50), Inches(0.36),
        )
        ann_pill.fill.solid()
        ann_pill.fill.fore_color.rgb = hex_to_rgb(acc)
        ann_pill.line.fill.background()
        ap = ann_pill.text_frame.paragraphs[0]
        ap.text = f"{n_ann} Announcements"
        ap.alignment = PP_ALIGN.CENTER
        ap.font.name = "Segoe UI"
        ap.font.size = Pt(8.8)
        ap.font.bold = True
        ap.font.color.rgb = hex_to_rgb("#FFFFFF")

        # Salary Mean / Min / Max sub-box
        _card(s6, cx + 0.16, cy + 0.66, jc_w - 0.32, 0.78, bg=tint, border="#E2E8F0")
        _txt(s6, cx + 0.28, cy + 0.72, jc_w - 0.56, 0.24, "ANNUAL SALARY (MEAN • MIN • MAX)", size=8.0, bold=True, color=PALETTE["text_muted"])
        _txt(
            s6, cx + 0.28, cy + 0.99, jc_w - 0.56, 0.36,
            f"Mean: €{s_mean:,}   |   Min: €{s_min:,}   |   Max: €{s_max:,}",
            size=10.2, bold=True, color=PALETTE["text_main"],
        )

        # Whole Required Skill Set
        _txt(s6, cx + 0.18, cy + 1.54, jc_w - 0.36, 0.25, "REQUIRED SKILL SET (WHOLE):", size=8.3, bold=True, color=acc)
        _txt(s6, cx + 0.18, cy + 1.80, jc_w - 0.36, 0.94, sk_list_str, size=9.6, bold=True, color=PALETTE["text_body"])

    # ------------------------------------------------------------------
    # SLIDE 7: In-Demand Tech Roles & Average Skills Needed per Role (vs. EDA Median)
    # ------------------------------------------------------------------
    s7 = prs.slides.add_slide(blank)
    _header(s7, "In-Demand Tech Roles & Average Skills Needed per Job")
    _card(s7, 0.55, 0.98, 5.98, 6.02)
    if "roles" in imgs:
        s7.shapes.add_picture(str(imgs["roles"]), Inches(0.72), Inches(1.22), width=Inches(5.64))
    _card(s7, 6.75, 0.98, 6.03, 6.02)
    if "avg_skills_role" in imgs:
        s7.shapes.add_picture(str(imgs["avg_skills_role"]), Inches(6.92), Inches(1.22), width=Inches(5.68))

    # ------------------------------------------------------------------
    # SLIDE 8: Experience & Language Requirements (Swapped BEFORE Skill Requirements!)
    # ------------------------------------------------------------------
    s8 = prs.slides.add_slide(blank)
    _header(s8, "Experience & Language Requirements")
    _card(s8, 0.55, 0.98, 5.98, 6.02)
    if "exp_only" in imgs:
        s8.shapes.add_picture(str(imgs["exp_only"]), Inches(0.72), Inches(1.22), width=Inches(5.64))
    _card(s8, 6.75, 0.98, 6.03, 6.02)
    if "lang_only" in imgs:
        s8.shapes.add_picture(str(imgs["lang_only"]), Inches(6.90), Inches(1.22), width=Inches(5.72))

    # ------------------------------------------------------------------
    # SLIDE 9: Skill Requirements Across Job Roles (Privilege / High Demand / Essential)
    #          (Swapped AFTER Experience & Language Requirements!)
    # ------------------------------------------------------------------
    s9 = prs.slides.add_slide(blank)
    _header(s9, "Skill Requirements Across Job Roles")
    _card(s9, 0.55, 0.98, 12.23, 6.02)
    if "role_skills_levels" in imgs:
        s9.shapes.add_picture(str(imgs["role_skills_levels"]), Inches(0.72), Inches(1.20), width=Inches(11.88))

    # ------------------------------------------------------------------
    # SLIDE 10: Outcomes and Insights — Plain-English Simple Cards (BEFORE Final Showroom Slide!)
    #           No "ANSWER 01" badges, no question text/question marks, no % or mean/median jargon,
    #           larger crisp font!
    # ------------------------------------------------------------------
    s_ans = prs.slides.add_slide(blank)
    _header(s_ans, "Outcomes and Insights")

    qa_pairs = build_dynamic_rq_answers(eda_bundle)
    ans_w, ans_h = 3.88, 2.68
    ans_gx, ans_gy = 0.30, 0.34
    a_row1_x0 = 0.55
    a_row2_x0 = 0.55 + (ans_w + ans_gx) / 2.0

    for idx, (_q_txt, a_txt) in enumerate(qa_pairs):
        cx = (a_row1_x0 + idx * (ans_w + ans_gx)) if idx < 3 else (a_row2_x0 + (idx - 3) * (ans_w + ans_gx))
        cy = 1.12 if idx < 3 else (1.12 + ans_h + ans_gy)
        acc = HARMONY_6[idx % len(HARMONY_6)]

        _card(s_ans, cx, cy, ans_w, ans_h, bg="#FFFFFF", border="#CBD5E1")
        _bar(s_ans, cx, cy, ans_w, 0.09, acc)
        _bar(s_ans, cx, cy + 0.09, 0.08, ans_h - 0.09, acc)

        tb_a = s_ans.shapes.add_textbox(Inches(cx + 0.28), Inches(cy + 0.24), Inches(ans_w - 0.48), Inches(ans_h - 0.40))
        tf_a = tb_a.text_frame
        tf_a.word_wrap = True
        tf_a.vertical_anchor = MSO_ANCHOR.MIDDLE
        p_a = tf_a.paragraphs[0]
        p_a.text = a_txt
        p_a.alignment = PP_ALIGN.LEFT
        p_a.font.name = "Segoe UI"
        p_a.font.size = Pt(14.0)
        p_a.font.bold = True
        p_a.font.color.rgb = hex_to_rgb(PALETTE["text_main"])

    # ------------------------------------------------------------------
    # SLIDE 11 (Final Showroom): Incremented Skill Sets × Job Roles, Avg Salary & Odds
    # ------------------------------------------------------------------
    s10 = prs.slides.add_slide(blank)
    _header(s10, "Job-Landing Probability Showroom by Incremented Skill Set")
    _card(s10, 0.55, 0.98, 12.23, 6.02)
    if "showroom" in imgs:
        s10.shapes.add_picture(str(imgs["showroom"]), Inches(0.68), Inches(1.14), width=Inches(11.96))

    prs.save(str(output_path))
    return output_path


def main() -> None:
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    show_plots = "--no-show" not in sys.argv[1:]
    target_name = args[0] if args else INPUT_FILE_NAME

    raw_df, source_path = load_single_dataset(target_name)
    _, eda_bundle = run_pandas_eda(raw_df, source_path)
    imgs = generate_all_charts(eda_bundle, show_plots=show_plots)
    pptx_path = build_reformed_powerpoint(imgs, eda_bundle)

    # Save the Research Question answers as a 5th sheet so the Word report can reuse them
    qa_df = pd.DataFrame(build_dynamic_rq_answers(eda_bundle), columns=["research_question", "answer"])
    with pd.ExcelWriter(OUTPUT_MATCH_EXCEL, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
        qa_df.to_excel(writer, sheet_name="5_Research_Question_Answers", index=False)

    print("\n" + "=" * 80)
    print(f"PROCESSED SINGLE DATASET : {source_path}")
    print(f"EXPORTED PANDAS TABLES   : {OUTPUT_MATCH_EXCEL}")
    print(f"GENERATED {len(imgs)} CHARTS IN   : '{PPTX_CHARTS_DIR}/'")
    print(f"GENERATED POWERPOINT     : {pptx_path}")
    print("=" * 80)


if __name__ == "__main__":
    main()
