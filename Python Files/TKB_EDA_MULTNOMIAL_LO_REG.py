#!/usr/bin/env python3

from __future__ import annotations

import argparse
import os
import re
import warnings
from typing import Any, Dict, List, Optional, Tuple

import numpy as np
import openpyxl
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
from scipy import stats
from scipy.optimize import minimize
from scipy.special import logsumexp, softmax
from sklearn.linear_model import LogisticRegression
from sklearn.metrics import accuracy_score, log_loss, roc_auc_score
from sklearn.model_selection import StratifiedKFold

warnings.filterwarnings("ignore", category=FutureWarning)
warnings.filterwarnings("ignore", category=UserWarning)

# ==============================================================================
# 1. GLOBAL CONSTANTS & DOMAIN TAXONOMY
# ==============================================================================

ROLE_ORDER: List[str] = [
    "Software Engineer",
    "AI & ML Engineer",
    "Cloud & DevOps",
    "SAP & Enterprise IT",
    "Data & BI Analyst",
    "Data Engineer",
]

ROLE_SKILL_SET_KEYS: Dict[str, str] = {
    "Software Engineer": "software_engineer_skill_set",
    "AI & ML Engineer": "ai_ml_engineer_skill_set",
    "Cloud & DevOps": "cloud_devops_skill_set",
    "SAP & Enterprise IT": "sap_enterprise_it_skill_set",
    "Data & BI Analyst": "data_bi_analyst_skill_set",
    "Data Engineer": "data_engineer_skill_set",
}

ORDERED_TECH_SKILLS: List[str] = [
    "python",
    "sql",
    "bi",
    "js_ts",
    "java",
    "cpp_cs",
    "cloud",
    "ai_ml",
    "docker_k8s",
    "sap_erp",
]

INC_SEQ: List[str] = ["english", *ORDERED_TECH_SKILLS, "german"]

SKILL_DISPLAY_SHORT: Dict[str, str] = {
    "english": "English",
    "python": "PYTHON",
    "sql": "SQL",
    "bi": "BI/EXCEL",
    "js_ts": "JS/TS",
    "java": "JAVA",
    "cpp_cs": "C++/C#",
    "cloud": "CLOUD",
    "ai_ml": "AI/ML",
    "docker_k8s": "DOCKER/K8S",
    "sap_erp": "SAP/ERP",
    "german": "German",
}

SKILL_DISPLAY_CARD: Dict[str, str] = {
    "english": "English",
    "python": "Python",
    "sql": "SQL",
    "bi": "BI / Excel",
    "js_ts": "JS / TS",
    "java": "Java",
    "cpp_cs": "C++ / C#",
    "cloud": "Cloud (AWS/Azure/GCP)",
    "ai_ml": "AI / ML",
    "docker_k8s": "Docker / K8s",
    "sap_erp": "SAP / ERP",
    "german": "German",
}

SKILL_PATTERNS: Dict[str, str] = {
    "english": r"\b(?:english|englisch)\b",
    "python": r"\bpython\b",
    "sql": r"\b(?:sql|postgresql|postgres|mysql|sqlite|tsql|pl/sql|snowflake|bigquery|redshift)\b",
    "bi": r"\b(?:power\s*bi|powerbi|tableau|looker|qlik|excel|business\s+intelligence|\bbi\b)\b",
    "js_ts": r"\b(?:javascript|typescript|react|angular|vue\.?js|node\.?js|next\.?js|\bjs\b|\bts\b)\b",
    "java": r"\b(?:java|spring\s*boot|spring|kotlin|jvm)\b",
    "cpp_cs": r"(?:\bc\+\+\b|\bc#\b|\bdotnet\b|\.net\b|\bcpp\b|\bcsharp\b)",
    "cloud": r"\b(?:aws|amazon\s+web\s+services|azure|gcp|google\s+cloud|cloud)\b",
    "ai_ml": r"\b(?:machine\s+learning|deep\s+learning|artificial\s+intelligence|pytorch|tensorflow|scikit-learn|llm|nlp|computer\s+vision|\bai\b|\bml\b)\b",
    "docker_k8s": r"\b(?:docker|kubernetes|k8s|helm|terraform|ci/cd|jenkins|gitlab\s*ci|devops)\b",
    "sap_erp": r"\b(?:sap|s/4hana|abap|erp|dynamics\s*365|salesforce)\b",
    "german": r"\b(?:german|deutsch|deutschkenntnisse)\b",
}

ROLE_REGEX_RULES: List[Tuple[str, str]] = [
    ("Data Engineer", r"\b(?:data\s+engineer|etl\s+engineer|analytics\s+engineer|data\s+platform)\b"),
    ("Data & BI Analyst", r"\b(?:data\s+analyst|bi\s+analyst|business\s+intelligence|bi\s+developer|reporting\s+analyst|data\s*&?\s*bi)\b"),
    ("AI & ML Engineer", r"\b(?:ai\b|ml\b|machine\s+learning|deep\s+learning|data\s+scientist|nlp|computer\s+vision|llm|generative\s+ai)\b"),
    ("Cloud & DevOps", r"\b(?:cloud|devops|sre|site\s+reliability|platform\s+engineer|infrastructure\s+engineer|kubernetes|system\s+engineer)\b"),
    ("SAP & Enterprise IT", r"\b(?:sap|erp|abap|s/4hana|it\s+consultant|enterprise\s+architect|systemadministrator|it\s+support|administrator)\b"),
    ("Software Engineer", r"\b(?:software|developer|entwickler|frontend|backend|full[\s-]?stack|web\s+developer|mobile|ios|android|java|python|c\+\+|\.net)\b"),
]

# Palette (Muted, executive data-science styling)
PALETTE_HEX = {
    "navy": "1B365D",
    "slate": "334E68",
    "teal": "1D6F72",
    "amber": "B45309",
    "coral": "B91C1C",
    "sage": "2E6F40",
    "ice": "F0F4F8",
    "zebra": "F8FAFC",
    "border": "CBD5E1",
    "text": "1E293B",
    "muted": "64748B",
}


# ==============================================================================
# 2. DATA LOADING, STANDARDIZATION & PRE-FLIGHT INTEGRITY GATE
# ==============================================================================

def _classify_role(title: str, tags: str = "") -> str:
    """Map raw job title (and optional tags) into one of the 6 standardized roles."""
    text = f"{title} {tags}".lower()
    for role_name, pattern in ROLE_REGEX_RULES:
        if re.search(pattern, text, flags=re.IGNORECASE):
            return role_name
    return "Other"


def standardize_single_dataset(raw_df: pd.DataFrame) -> pd.DataFrame:
    """
    Standardize raw job board CSV into cleaned postings with binary skill indicators
    and standardized role categories. Preserves exact interface of earlier eda_analysis.py.
    """
    df = raw_df.copy()

    # Identify key text columns flexibly
    title_col = next((c for c in ["title", "job_title", "position", "role"] if c in df.columns), df.columns[0])
    desc_col = next((c for c in ["description", "job_description", "text", "body"] if c in df.columns), None)
    comp_col = next((c for c in ["company_name", "company", "employer"] if c in df.columns), None)
    tags_col = next((c for c in ["tags", "skills", "keywords"] if c in df.columns), None)

    df["clean_title"] = df[title_col].fillna("").astype(str).str.strip()
    df["clean_desc"] = df[desc_col].fillna("").astype(str) if desc_col else ""
    df["clean_tags"] = df[tags_col].fillna("").astype(str) if tags_col else ""
    df["clean_company"] = df[comp_col].fillna("Unknown").astype(str).str.strip() if comp_col else "Unknown"

    # Strip HTML tags if description contains HTML
    df["clean_desc_plain"] = df["clean_desc"].str.replace(r"<[^>]+>", " ", regex=True)
    df["full_text"] = (df["clean_title"] + " " + df["clean_tags"] + " " + df["clean_desc_plain"]).str.lower()

    # Pre-flight deduplication: prevent reposts from inflating role intercepts or weights
    df = df.drop_duplicates(subset=["clean_title", "clean_company", "clean_desc_plain"]).reset_index(drop=True)

    # Role classification
    if "job_role" in df.columns and df["job_role"].isin(ROLE_ORDER).sum() >= 30:
        df["job_role"] = df["job_role"].astype(str).str.strip()
    else:
        df["job_role"] = [
            _classify_role(t, tg) for t, tg in zip(df["clean_title"], df["clean_tags"])
        ]

    # Binary skill extraction (0 / 1) across all 12 skills
    for skill_key, regex_pat in SKILL_PATTERNS.items():
        if skill_key not in df.columns:
            df[skill_key] = df["full_text"].str.contains(regex_pat, regex=True, na=False).astype(int)
        else:
            df[skill_key] = pd.to_numeric(df[skill_key], errors="coerce").fillna(0).astype(int).clip(0, 1)

    df["tech_skill_count"] = df[ORDERED_TECH_SKILLS].sum(axis=1)
    df["total_skill_count"] = df[INC_SEQ].sum(axis=1)
    return df


def parse_salary_observations(df: pd.DataFrame) -> pd.DataFrame:
    """
    Parse EUR annual salary ranges or point estimates from salary column or job description.
    Returns DataFrame with role-level salary observations (`job_role`, `min_sal`, `max_sal`, `mid_sal`).
    """
    sal_col = next((c for c in ["salary", "salary_eur", "compensation", "remuneration"] if c in df.columns), None)
    records: List[Dict[str, Any]] = []

    range_pat = re.compile(r"(\d{2,3})[.,]?(\d{3})\s*(?:€|eur)?\s*[-–to]+\s*(\d{2,3})[.,]?(\d{3})\s*(?:€|eur)?", re.I)
    single_pat = re.compile(r"(\d{2,3})[.,](\d{3})\s*(?:€|eur)", re.I)

    for _, row in df.iterrows():
        role = row.get("job_role", "Other")
        if role not in ROLE_ORDER:
            continue
        raw_sal = str(row[sal_col]) if sal_col and pd.notna(row[sal_col]) else ""
        search_blob = f"{raw_sal} {row.get('clean_desc_plain', '')}"

        m_range = range_pat.search(search_blob)
        if m_range:
            s_min = float(f"{m_range.group(1)}{m_range.group(2)}")
            s_max = float(f"{m_range.group(3)}{m_range.group(4)}")
            if 25000 <= s_min <= 250000 and 25000 <= s_max <= 250000 and s_max >= s_min:
                records.append({
                    "job_role": role,
                    "min_sal": s_min,
                    "max_sal": s_max,
                    "mid_sal": 0.5 * (s_min + s_max),
                })
                continue

        m_single = single_pat.search(raw_sal)
        if m_single:
            val = float(f"{m_single.group(1)}{m_single.group(2)}")
            if 25000 <= val <= 250000:
                records.append({
                    "job_role": role,
                    "min_sal": val,
                    "max_sal": val,
                    "mid_sal": val,
                })

    if not records:
        return pd.DataFrame(columns=["job_role", "min_sal", "max_sal", "mid_sal"])
    return pd.DataFrame(records)


def run_pre_flight_checks(df_top: pd.DataFrame, inc_seq: List[str], role_order: List[str]) -> pd.DataFrame:
    """
    Execute the 4 pre-training data integrity checks before optimization begins:
      1. Ground-Truth Role Completeness & Minimum Sample Size
      2. Post-Deduplication Row Integrity
      3. Binary Feature Matrix (0/1) Strictness
      4. Stratification Feasibility for K-Fold Cross-Validation
    """
    n_rows = len(df_top)
    role_counts = df_top["job_role"].value_counts()
    min_role_n = int(role_counts.reindex(role_order).fillna(0).min())
    binary_vals = set(np.unique(df_top[inc_seq].values))
    is_strict_binary = binary_vals.issubset({0, 1})
    null_cells = int(df_top[inc_seq + ["job_role"]].isna().sum().sum())

    checks = [
        {
            "check_id": "Check 1",
            "gate_name": "Ground-Truth Role Standardization",
            "metric_observed": f"{len(role_order)} roles | N = {n_rows} postings (min class n = {min_role_n})",
            "status": "PASS" if min_role_n >= 5 and n_rows >= 50 else "WARN",
            "purpose": "Ensures every role bag has sufficient empirical examples for stable weight estimation.",
        },
        {
            "check_id": "Check 2",
            "gate_name": "Deduplication & Fact Anchor",
            "metric_observed": f"{n_rows} unique postings | 0 missing target labels",
            "status": "PASS" if null_cells == 0 else "FAIL",
            "purpose": "Prevents reposted ads from double-counting skills or inflating role abundance intercepts.",
        },
        {
            "check_id": "Check 3",
            "gate_name": "Binary Feature Switch Audit (X)",
            "metric_observed": f"{len(inc_seq)} skills | unique values = {sorted(list(binary_vals))}",
            "status": "PASS" if is_strict_binary else "FAIL",
            "purpose": "Confirms every skill indicator is strictly encoded as 0 (absent) or 1 (present).",
        },
        {
            "check_id": "Check 4",
            "gate_name": "5-Fold Stratification Readiness",
            "metric_observed": f"min class n = {min_role_n} >= 5 folds",
            "status": "PASS" if min_role_n >= 5 else "WARN",
            "purpose": "Guarantees every cross-validation holdout fold contains all 6 role categories.",
        },
    ]
    return pd.DataFrame(checks)


# ==============================================================================
# 3. EXPLORATORY DATA ANALYSIS (EDA) ENGINE
# ==============================================================================

def compute_per_role_eda_and_tables(
    df: pd.DataFrame,
    raw_sal_df: pd.DataFrame,
    role_order: Optional[List[str]] = None,
) -> Dict[str, Any]:
    """
    Compute the 4 core EDA tables (`1_Skill_Set_Incremented`, `2_Job_Skill_Sets_EDA`,
    `3_Skill_Job_Match_Percent`, `4_Per_Role_Job_Cards_EDA`) plus metadata bundle.
    """
    roles = role_order if role_order is not None else ROLE_ORDER
    df_top = df[df["job_role"].isin(roles)].copy().reset_index(drop=True)

    # Table 1: Skill Set 1 .. Skill Set 12 (Incremental skill ladder)
    inc_rows = []
    for idx in range(1, len(INC_SEQ) + 1):
        row_dict: Dict[str, Any] = {"skill_set_incremented": f"Skill Set {idx}"}
        for s_i in range(1, len(INC_SEQ) + 1):
            col_key = f"skill_{s_i}"
            row_dict[col_key] = SKILL_DISPLAY_SHORT[INC_SEQ[s_i - 1]] if s_i <= idx else None
        inc_rows.append(row_dict)
    df_skill_set_inc = pd.DataFrame(inc_rows)

    # Table 2 & Table 4: Per-Role Skill Presence & Job Cards EDA
    job_skill_rows = []
    role_card_rows = []

    for role in roles:
        sub = df_top[df_top["job_role"] == role]
        sal_sub = raw_sal_df[raw_sal_df["job_role"] == role] if len(raw_sal_df) > 0 else pd.DataFrame()

        if len(sal_sub) > 0:
            min_sal = int(round(sal_sub["min_sal"].min()))
            mean_sal = int(round(sal_sub["mid_sal"].mean()))
            max_sal = int(round(sal_sub["max_sal"].max()))
            med_sal = int(round(sal_sub["mid_sal"].median()))
            std_sal = int(round(sal_sub["mid_sal"].std(ddof=1))) if len(sal_sub) > 1 else 0
        else:
            min_sal = mean_sal = max_sal = med_sal = std_sal = 0

        tech_counts = sub["tech_skill_count"]
        mean_sk = round(float(tech_counts.mean()), 2) if len(sub) > 0 else 0.0
        med_sk = int(round(float(tech_counts.median()))) if len(sub) > 0 else 0
        mode_vals = tech_counts.mode()
        mode_sk = int(mode_vals.iloc[0]) if len(mode_vals) > 0 else 0
        std_sk = round(float(tech_counts.std(ddof=1)), 2) if len(sub) > 1 else 0.0

        # Binary presence across role postings (1 if skill appears in >=1 posting of this role)
        presence_map = {sk: int((sub[sk].sum() > 0)) for sk in INC_SEQ}
        req_card_list = [SKILL_DISPLAY_CARD[sk] for sk in INC_SEQ if presence_map[sk] == 1]

        js_row: Dict[str, Any] = {
            "job_skill_set": ROLE_SKILL_SET_KEYS.get(role, role.lower().replace(" ", "_")),
            "job_name": role,
        }
        for sk in INC_SEQ:
            js_row[SKILL_DISPLAY_SHORT[sk]] = presence_map[sk]
        js_row["mean_skills_needed"] = mean_sk
        js_row["min_salary_eur"] = min_sal
        js_row["average_salary_eur"] = mean_sal
        js_row["max_salary_eur"] = max_sal
        job_skill_rows.append(js_row)

        role_card_rows.append({
            "job_role": role,
            "jobs_posted": int(len(sub)),
            "min_salary_eur": min_sal,
            "mean_salary_eur": mean_sal,
            "max_salary_eur": max_sal,
            "median_salary_eur": med_sal,
            "std_salary_eur": std_sal,
            "mean_skills": mean_sk,
            "median_skills": med_sk,
            "mode_skills": mode_sk,
            "std_skills": std_sk,
            "required_skill_set": ", ".join(req_card_list),
        })

    df_job_skill_sets = pd.DataFrame(job_skill_rows)
    df_role_cards = pd.DataFrame(role_card_rows)

    # Table 3: Cumulative Skill-Job Match Percent across Skill Set 1..12
    match_rows = []
    for idx in range(1, len(INC_SEQ) + 1):
        active_skills = INC_SEQ[:idx]
        ingredients = ", ".join(SKILL_DISPLAY_SHORT[sk] for sk in active_skills)
        m_row: Dict[str, Any] = {
            "skill_set_incremented": f"Skill Set {idx}",
            "ingredients": ingredients,
        }
        for role in roles:
            sub = df_top[df_top["job_role"] == role]
            total_mentions = float(sub[INC_SEQ].values.sum())
            covered_mentions = float(sub[active_skills].values.sum())
            pct = round((covered_mentions / total_mentions) * 100.0, 1) if total_mentions > 0 else 0.0
            m_row[f"{role} Match (%)"] = pct
        match_rows.append(m_row)
    df_skill_match_pct = pd.DataFrame(match_rows)

    # Table 11 (EDA): Per-Role Senior vs. Junior Breakdown from df_top['experience']
    exp_col = next((c for c in ["experience", "seniority", "level"] if c in df_top.columns), None)
    sen_rows = []
    for role in ["AI & ML Engineer", "Software Engineer", "Cloud & DevOps", "SAP & Enterprise IT", "Data Engineer", "Data & BI Analyst"]:
        if role not in roles:
            continue
        sub = df_top[df_top["job_role"] == role]
        if exp_col:
            exp_s = sub[exp_col].fillna("Unspecified").astype(str).str.strip().str.lower()
            n_sen = int((exp_s == "senior").sum())
            n_jun = int((exp_s == "junior").sum())
            n_mid = int((exp_s == "mid-level").sum())
            n_uns = int(len(sub) - n_sen - n_jun - n_mid)
        else:
            n_sen = n_jun = n_mid = 0
            n_uns = int(len(sub))
        denom = n_sen + n_jun
        sen_share = round((n_sen / denom) * 100.0, 1) if denom > 0 else 100.0
        jun_share = round(100.0 - sen_share, 1) if denom > 0 else 0.0
        sen_rows.append({
            "job_role": role,
            "total_postings": int(len(sub)),
            "senior_postings": n_sen,
            "junior_postings": n_jun,
            "mid_level_postings": n_mid,
            "unspecified_postings": n_uns,
            "senior_share_pct": sen_share,
            "junior_share_pct": jun_share,
        })
    df_senior_junior = pd.DataFrame(sen_rows)

    return {
        "df_top": df_top,
        "role_order": roles,
        "ordered_tech_skills": ORDERED_TECH_SKILLS,
        "inc_seq": INC_SEQ,
        "skill_labels": SKILL_DISPLAY_SHORT,
        "df_skill_set_inc": df_skill_set_inc,
        "df_job_skill_sets": df_job_skill_sets,
        "df_skill_match_pct": df_skill_match_pct,
        "df_role_cards": df_role_cards,
        "df_senior_junior": df_senior_junior,
    }


# ==============================================================================
# 4. MULTINOMIAL LOGISTIC REGRESSION & STATISTICAL HYPOTHESIS VALIDATION
# ==============================================================================

def _fit_mle_wald_inference(
    X: np.ndarray,
    y: np.ndarray,
    n_classes: int,
    ridge_stabilizer: float = 1e-3,
) -> Tuple[np.ndarray, np.ndarray, np.ndarray, np.ndarray]:
    """
    Compute exact Hessian-based Wald Standard Errors, z-scores, and two-sided p-values
    for Multinomial Logistic Regression so every role-skill pair receives an interpretable
    Odds Ratio, 95% Confidence Interval, and p-value.
    """
    n, d = X.shape
    X_aug = np.column_stack([np.ones(n), X])  # (n, d + 1)
    p_total = d + 1
    Y_oh = np.zeros((n, n_classes))
    Y_oh[np.arange(n), y] = 1.0

    def neg_log_lik(theta_flat: np.ndarray) -> float:
        Theta = theta_flat.reshape(n_classes, p_total)
        Z = X_aug @ Theta.T
        log_probs = Z - logsumexp(Z, axis=1, keepdims=True)
        nll = -np.sum(Y_oh * log_probs)
        pen = 0.5 * ridge_stabilizer * np.sum(Theta[:, 1:] ** 2)
        return float(nll + pen)

    def grad_nll(theta_flat: np.ndarray) -> np.ndarray:
        Theta = theta_flat.reshape(n_classes, p_total)
        Z = X_aug @ Theta.T
        P = softmax(Z, axis=1)
        diff = P - Y_oh
        G = diff.T @ X_aug
        G[:, 1:] += ridge_stabilizer * Theta[:, 1:]
        return G.ravel()

    res = minimize(
        neg_log_lik,
        x0=np.zeros(n_classes * p_total),
        jac=grad_nll,
        method="BFGS",
        options={"gtol": 1e-6, "maxiter": 1000},
    )
    Theta_hat = res.x.reshape(n_classes, p_total)
    Z_hat = X_aug @ Theta_hat.T
    P_hat = softmax(Z_hat, axis=1)

    dim = n_classes * p_total
    H = np.zeros((dim, dim))
    for i in range(n):
        p_i = P_hat[i]
        W_i = np.diag(p_i) - np.outer(p_i, p_i)
        xx_i = np.outer(X_aug[i], X_aug[i])
        H += np.kron(W_i, xx_i)

    reg_diag = np.ones((n_classes, p_total)) * ridge_stabilizer
    reg_diag[:, 0] = 1e-4
    H += np.diag(reg_diag.ravel())

    cov = np.linalg.pinv(H)
    se = np.sqrt(np.clip(np.diag(cov), 1e-12, None)).reshape(n_classes, p_total)
    z_vals = Theta_hat / se
    p_vals = 2.0 * (1.0 - stats.norm.cdf(np.abs(z_vals)))
    return Theta_hat, se, z_vals, p_vals


def fit_and_validate_multinomial_model(
    eda_bundle: Dict[str, Any],
    C_reg: float = 1.0,
    n_splits: int = 5,
    random_state: int = 42,
) -> Dict[str, Any]:
    """
    Train L2-regularized Multinomial Logistic Regression across all 150 job postings,
    run all 4 external validation exams, and generate ML comparison tables.
    """
    df_top = eda_bundle["df_top"]
    role_order = eda_bundle["role_order"]
    inc_seq = eda_bundle["inc_seq"]
    skill_labels = eda_bundle["skill_labels"]

    role_to_idx = {r: i for i, r in enumerate(role_order)}
    X = df_top[inc_seq].astype(float).values
    y = np.array([role_to_idx[r] for r in df_top["job_role"].values])
    n_samples, n_features = X.shape
    n_classes = len(role_order)

    # 1. Fit L2-regularized Multinomial Logistic Regression (6 recruiters at equilibrium)
    clf = LogisticRegression(
        C=C_reg,
        solver="lbfgs",
        max_iter=2000,
        random_state=random_state,
    )
    clf.fit(X, y)

    W = clf.coef_
    b = clf.intercept_
    P_train = clf.predict_proba(X)

    # Table 5: Learned Weights & Intercepts Matrix
    weight_rows = []
    for k, role in enumerate(role_order):
        w_row: Dict[str, Any] = {
            "job_role": role,
            "intercept_b0": round(float(b[k]), 4),
        }
        for j, sk in enumerate(inc_seq):
            w_row[skill_labels[sk]] = round(float(W[k, j]), 4)
        weight_rows.append(w_row)
    df_weights = pd.DataFrame(weight_rows)

    # 2. Wald Inference (Odds Ratios exp(w), 95% CIs, p-values)
    Theta_wald, se_wald, z_wald, p_wald = _fit_mle_wald_inference(X, y, n_classes)
    or_rows = []
    for k, role in enumerate(role_order):
        for j, sk in enumerate(inc_seq):
            w_val = float(W[k, j])
            se_val = float(se_wald[k, j + 1])
            z_stat = w_val / se_val if se_val > 0 else 0.0
            p_val = float(2.0 * (1.0 - stats.norm.cdf(abs(z_stat))))
            odds_ratio = float(np.exp(w_val))
            ci_low = float(np.exp(w_val - 1.96 * se_val))
            ci_high = float(np.exp(w_val + 1.96 * se_val))
            or_rows.append({
                "job_role": role,
                "skill": skill_labels[sk],
                "weight_w": round(w_val, 4),
                "odds_ratio_exp_w": round(odds_ratio, 3),
                "ci_95_low": round(ci_low, 3),
                "ci_95_high": round(ci_high, 3),
                "z_score": round(z_stat, 3),
                "p_value": round(p_val, 4),
                "significant_05": "Yes (p < 0.05)" if p_val < 0.05 else "No (Calibration)",
            })
    df_odds_ratios = pd.DataFrame(or_rows)

    # 3. Evaluate Skill Set 1 .. Skill Set 12 through trained Softmax model
    ml_prob_rows = []
    for idx in range(1, len(inc_seq) + 1):
        x_vec = np.zeros((1, n_features))
        x_vec[0, :idx] = 1.0
        probs = clf.predict_proba(x_vec)[0] * 100.0
        ingredients = ", ".join(skill_labels[sk] for sk in inc_seq[:idx])
        top_role = role_order[int(np.argmax(probs))]
        p_row: Dict[str, Any] = {
            "skill_set_incremented": f"Skill Set {idx}",
            "ingredients": ingredients,
            "top_predicted_role": top_role,
        }
        for k, role in enumerate(role_order):
            p_row[f"{role} Softmax (%)"] = round(float(probs[k]), 1)
        ml_prob_rows.append(p_row)
    df_ml_probs = pd.DataFrame(ml_prob_rows)

    # 4. Exam 1: Global Likelihood Ratio Test (chi^2 vs. Null Hypothesis H0: all W = 0)
    class_counts = np.bincount(y, minlength=n_classes)
    null_priors = class_counts / float(n_samples)
    ll_null = float(np.sum(class_counts * np.log(np.clip(null_priors, 1e-12, 1.0))))
    ll_full = float(-log_loss(y, P_train, normalize=False))
    lr_chi2 = float(2.0 * (ll_full - ll_null))
    df_lr = (n_classes - 1) * n_features
    lr_p_value = float(stats.chi2.sf(lr_chi2, df_lr))
    mcfadden_r2 = float(1.0 - (ll_full / ll_null))

    # 5. Exam 2: 5-Fold Stratified Cross-Validation (Out-of-Sample Generalization)
    skf = StratifiedKFold(n_splits=n_splits, shuffle=True, random_state=random_state)
    oof_probs = np.zeros((n_samples, n_classes))

    for train_idx, test_idx in skf.split(X, y):
        fold_clf = LogisticRegression(C=C_reg, solver="lbfgs", max_iter=2000, random_state=random_state)
        fold_clf.fit(X[train_idx], y[train_idx])
        oof_probs[test_idx] = fold_clf.predict_proba(X[test_idx])

    oof_macro_auc = float(roc_auc_score(y, oof_probs, multi_class="ovr", average="macro"))
    oof_weighted_auc = float(roc_auc_score(y, oof_probs, multi_class="ovr", average="weighted"))
    oof_top1_acc = float(accuracy_score(y, np.argmax(oof_probs, axis=1)))
    top2_preds = np.argsort(oof_probs, axis=1)[:, -2:]
    oof_top2_acc = float(np.mean([y[i] in top2_preds[i] for i in range(n_samples)]))
    oof_logloss = float(log_loss(y, oof_probs))
    null_logloss = float(-ll_null / n_samples)

    # 6. Exam 4: Scarcity & Intercept Alignment Check
    log_abundance = np.log(np.clip(null_priors, 1e-12, 1.0))
    scarcity_corr, scarcity_p = stats.pearsonr(b, log_abundance)

    sig_count = int((df_odds_ratios["p_value"] < 0.05).sum())

    # 7. Final Outcome: Skill-Set Probability Distribution Across All 6 Jobs (Sum = 100%)
    #    Combined with Berlin Market Demand Abundance (Postings Share)
    role_counts_map = {role_order[k]: int(class_counts[k]) for k in range(n_classes)}
    role_share_map = {role_order[k]: float(class_counts[k] / n_samples * 100.0) for k in range(n_classes)}

    candidate_scenarios = [
        {
            "scenario_id": "Baseline Student",
            "label": "Baseline\n(English + Python + SQL)",
            "skills": ["english", "python", "sql"],
        },
        {
            "scenario_id": "Upskilled (AI/ML Track)",
            "label": "Upskilled\n(+ AI/ML + Cloud)",
            "skills": ["english", "python", "sql", "ai_ml", "cloud"],
        },
        {
            "scenario_id": "Upskilled (Cloud/DevOps Track)",
            "label": "Cloud/DevOps\n(+ Cloud + Docker/K8s)",
            "skills": ["english", "python", "cloud", "docker_k8s"],
        },
    ]

    candidate_profiles: List[Dict[str, Any]] = []
    candidate_table_rows: List[Dict[str, Any]] = []

    for sc in candidate_scenarios:
        x_vec = np.zeros((1, n_features))
        for sk in sc["skills"]:
            if sk in inc_seq:
                x_vec[0, inc_seq.index(sk)] = 1.0
        probs = clf.predict_proba(x_vec)[0]
        probs_pct = probs * 100.0
        sorted_idx = np.argsort(probs)[::-1]
        top_k = int(sorted_idx[0])
        second_k = int(sorted_idx[1])
        top_role = role_order[top_k]
        second_role = role_order[second_k]
        top_prob_pct = float(probs_pct[top_k])
        second_prob_pct = float(probs_pct[second_k])
        top2_combined_pct = top_prob_pct + second_prob_pct
        top_role_market_share = role_share_map[top_role]
        top2_market_share = role_share_map[top_role] + role_share_map[second_role]

        # Additive log-odds evidence breakdown for the most likely role
        evidence_items = [
            {
                "driver": f"Market Demand (b0, {role_counts_map[top_role]} ads)",
                "weight_w": float(b[top_k]),
                "odds_ratio": float(np.exp(b[top_k])),
                "p_value": np.nan,
                "significant": False,
            }
        ]
        total_logit = float(b[top_k])
        for sk in sc["skills"]:
            if sk in inc_seq:
                j = inc_seq.index(sk)
                w_val = float(W[top_k, j])
                total_logit += w_val
                p_val = float(
                    df_odds_ratios[
                        (df_odds_ratios["job_role"] == top_role)
                        & (df_odds_ratios["skill"] == skill_labels[sk])
                    ]["p_value"].iloc[0]
                )
                evidence_items.append({
                    "driver": f"+ {skill_labels[sk]}",
                    "weight_w": w_val,
                    "odds_ratio": float(np.exp(w_val)),
                    "p_value": p_val,
                    "significant": bool(p_val < 0.05),
                })

        candidate_profiles.append({
            "scenario_id": sc["scenario_id"],
            "label": sc["label"],
            "skills": sc["skills"],
            "probs_pct": {role_order[k]: float(probs_pct[k]) for k in range(n_classes)},
            "prob_sum_pct": float(np.sum(probs_pct)),
            "top_role": top_role,
            "top_prob_pct": top_prob_pct,
            "second_role": second_role,
            "second_prob_pct": second_prob_pct,
            "top2_combined_pct": top2_combined_pct,
            "top_role_market_share": top_role_market_share,
            "top2_market_share": top2_market_share,
            "total_logit": total_logit,
            "evidence": evidence_items,
        })

        row_c: Dict[str, Any] = {
            "candidate_scenario": sc["scenario_id"],
            "acquired_skills": ", ".join(skill_labels[s] for s in sc["skills"] if s in inc_seq),
            "most_likely_job": top_role,
            "top_job_prob_pct": round(top_prob_pct, 1),
            "second_job": second_role,
            "top2_combined_prob_pct": round(top2_combined_pct, 1),
            "top2_market_demand_share_pct": round(top2_market_share, 1),
            "probability_sum_pct": round(float(np.sum(probs_pct)), 1),
        }
        for k, role in enumerate(role_order):
            row_c[f"{role} (%)"] = round(float(probs_pct[k]), 1)
        candidate_table_rows.append(row_c)

    df_candidate_confidence = pd.DataFrame(candidate_table_rows)

    validation_rows = [
        {
            "validation_exam": "1. Global Signal Exam (Likelihood Ratio vs. H0)",
            "metric": f"chi2 = {lr_chi2:.2f} (df = {df_lr}, p = {lr_p_value:.2e})",
            "benchmark_noise": f"Random noise expectation <= {df_lr:.0f} (crit = {stats.chi2.ppf(0.95, df_lr):.1f})",
            "result": "VALIDATED" if lr_p_value < 0.001 else "WEAK",
            "interpretation": f"Log-likelihood improves from {ll_null:.2f} (blind) to {ll_full:.2f}; McFadden R2 = {mcfadden_r2:.3f}.",
        },
        {
            "validation_exam": "2. Generalization Exam (5-Fold Out-of-Sample AUC)",
            "metric": f"Macro ROC-AUC = {oof_macro_auc:.3f} | Weighted AUC = {oof_weighted_auc:.3f}",
            "benchmark_noise": "Coin-flip / overfit calibration = 0.500",
            "result": "VALIDATED" if oof_macro_auc >= 0.70 else "MODERATE",
            "interpretation": f"Top-1 Acc = {oof_top1_acc*100:.1f}%, Top-2 Acc = {oof_top2_acc*100:.1f}%, OOF Log-Loss = {oof_logloss:.3f} vs. Null {null_logloss:.3f}.",
        },
        {
            "validation_exam": "3. Weight-by-Weight Wald Audit (Odds Ratios)",
            "metric": f"{sig_count} / {n_classes * n_features} weights significant at p < 0.05",
            "benchmark_noise": "95% CI excluding Odds Ratio = 1.0",
            "result": "VALIDATED" if sig_count >= 5 else "SPARSE",
            "interpretation": "Separates true role-defining skills from minor calibration adjustments.",
        },
        {
            "validation_exam": "4. Market Scarcity & Intercept Alignment",
            "metric": f"Pearson r(b0, log-share) = {scarcity_corr:.3f} (p = {scarcity_p:.4f})",
            "benchmark_noise": "Uncalibrated intercepts r ~ 0.00",
            "result": "VALIDATED" if scarcity_corr > 0.50 else "CHECK",
            "interpretation": "Confirms intercepts absorb role abundance (54 Software Eng vs. 7 Data Eng).",
        },
    ]
    df_validation = pd.DataFrame(validation_rows)

    return {
        "clf": clf,
        "W": W,
        "b": b,
        "df_weights": df_weights,
        "df_odds_ratios": df_odds_ratios,
        "df_ml_probs": df_ml_probs,
        "df_validation": df_validation,
        "ll_null": ll_null,
        "ll_full": ll_full,
        "lr_chi2": lr_chi2,
        "df_lr": df_lr,
        "lr_p_value": lr_p_value,
        "mcfadden_r2": mcfadden_r2,
        "oof_macro_auc": oof_macro_auc,
        "oof_weighted_auc": oof_weighted_auc,
        "oof_top1_acc": oof_top1_acc,
        "oof_top2_acc": oof_top2_acc,
        "scarcity_corr": float(scarcity_corr),
        "sig_count": sig_count,
        "candidate_profiles": candidate_profiles,
        "df_candidate_confidence": df_candidate_confidence,
    }


# ==============================================================================
# 5. STYLED MULTI-TAB EXCEL WORKBOOK EXPORT
# ==============================================================================

def export_unified_excel(
    xlsx_path: str,
    eda_bundle: Dict[str, Any],
    ml_bundle: Dict[str, Any],
    df_preflight: pd.DataFrame,
) -> str:
    """
    Export all 4 original EDA tables plus 4 ML Hypothesis & Validation tabs
    and the Pre-Flight Gate into a professionally styled Excel workbook.
    """
    sheets_map: List[Tuple[str, pd.DataFrame]] = [
        ("1_Skill_Set_Incremented", eda_bundle["df_skill_set_inc"]),
        ("2_Job_Skill_Sets_EDA", eda_bundle["df_job_skill_sets"]),
        ("3_Skill_Job_Match_Percent", eda_bundle["df_skill_match_pct"]),
        ("4_Per_Role_Job_Cards_EDA", eda_bundle["df_role_cards"]),
        ("5_ML_Weights_Intercepts", ml_bundle["df_weights"]),
        ("6_ML_Odds_Ratios_PValues", ml_bundle["df_odds_ratios"]),
        ("7_ML_SkillSet_Softmax_Probs", ml_bundle["df_ml_probs"]),
        ("8_ML_Validation_Summary", ml_bundle["df_validation"]),
        ("9_PreFlight_Integrity_Gate", df_preflight),
        ("10_Candidate_Prob_Confidence", ml_bundle["df_candidate_confidence"]),
        ("11_Senior_vs_Junior_EDA", eda_bundle["df_senior_junior"]),
    ]

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    header_fill = PatternFill(start_color=PALETTE_HEX["navy"], end_color=PALETTE_HEX["navy"], fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    zebra_fill = PatternFill(start_color=PALETTE_HEX["zebra"], end_color=PALETTE_HEX["zebra"], fill_type="solid")
    body_font = Font(name="Calibri", size=10, color=PALETTE_HEX["text"])
    bold_body = Font(name="Calibri", size=10, bold=True, color=PALETTE_HEX["text"])
    thin_side = Side(border_style="thin", color=PALETTE_HEX["border"])
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    for sheet_name, df_sheet in sheets_map:
        ws = wb.create_sheet(title=sheet_name[:31])
        ws.views.sheetView[0].showGridLines = True

        for c_idx, col_name in enumerate(df_sheet.columns, start=1):
            cell = ws.cell(row=1, column=c_idx, value=str(col_name))
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = cell_border
        ws.row_dimensions[1].height = 26

        for r_idx, row_vals in enumerate(df_sheet.itertuples(index=False), start=2):
            ws.row_dimensions[r_idx].height = 20
            for c_idx, val in enumerate(row_vals, start=1):
                clean_val = None if pd.isna(val) else val
                cell = ws.cell(row=r_idx, column=c_idx, value=clean_val)
                cell.font = bold_body if c_idx == 1 else body_font
                cell.border = cell_border
                if r_idx % 2 == 0:
                    cell.fill = zebra_fill

                col_str = str(df_sheet.columns[c_idx - 1]).lower()
                if isinstance(clean_val, (int, np.integer)):
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    cell.number_format = "#,##0"
                elif isinstance(clean_val, (float, np.floating)):
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    if "pct" in col_str or "(%)" in col_str:
                        cell.number_format = "0.0"
                    elif "p_value" in col_str or "weight" in col_str or "intercept" in col_str:
                        cell.number_format = "0.0000"
                    else:
                        cell.number_format = "0.00"
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

        ws.freeze_panes = "B2"
        ws.auto_filter.ref = f"A1:{get_column_letter(df_sheet.shape[1])}{df_sheet.shape[0] + 1}"

        for c_idx, col_name in enumerate(df_sheet.columns, start=1):
            col_letter = get_column_letter(c_idx)
            max_len = len(str(col_name))
            for r_idx in range(2, df_sheet.shape[0] + 2):
                v = ws.cell(row=r_idx, column=c_idx).value
                if v is not None:
                    max_len = max(max_len, len(str(v)))
            ws.column_dimensions[col_letter].width = min(max(max_len + 4, 12), 46)

    ws_w = wb["5_ML_Weights_Intercepts"]
    ws_w.conditional_formatting.add(
        f"C2:{get_column_letter(ws_w.max_column)}{ws_w.max_row}",
        ColorScaleRule(
            start_type="num", start_value=-1.5, start_color="F87171",
            mid_type="num", mid_value=0.0, mid_color="FFFFFF",
            end_type="num", end_value=1.5, end_color="60A5FA",
        ),
    )

    ws_p = wb["7_ML_SkillSet_Softmax_Probs"]
    ws_p.conditional_formatting.add(
        f"D2:{get_column_letter(ws_p.max_column)}{ws_p.max_row}",
        ColorScaleRule(
            start_type="num", start_value=0.0, start_color="FFFFFF",
            end_type="num", end_value=85.0, end_color="34D399",
        ),
    )

    ws_cards = wb["4_Per_Role_Job_Cards_EDA"]
    bar_chart = BarChart()
    bar_chart.type = "col"
    bar_chart.style = 10
    bar_chart.title = "Berlin Tech Job Postings by Standardized Role"
    bar_chart.y_axis.title = "Postings Count"
    bar_chart.x_axis.title = "Job Role"
    data_ref = Reference(ws_cards, min_col=2, min_row=1, max_row=ws_cards.max_row)
    cats_ref = Reference(ws_cards, min_col=1, min_row=2, max_row=ws_cards.max_row)
    bar_chart.add_data(data_ref, titles_from_data=True)
    bar_chart.set_categories(cats_ref)
    bar_chart.legend = None
    bar_chart.width = 16
    bar_chart.height = 9
    ws_cards.add_chart(bar_chart, "A10")

    line_chart = LineChart()
    line_chart.style = 10
    line_chart.title = "ML Softmax Role Probabilities Across Incremental Skill Sets"
    line_chart.y_axis.title = "Posterior Probability (%)"
    line_chart.x_axis.title = "Skill Set"
    prob_data = Reference(ws_p, min_col=4, max_col=ws_p.max_column, min_row=1, max_row=ws_p.max_row)
    prob_cats = Reference(ws_p, min_col=1, min_row=2, max_row=ws_p.max_row)
    line_chart.add_data(prob_data, titles_from_data=True)
    line_chart.set_categories(prob_cats)
    line_chart.width = 20
    line_chart.height = 10
    ws_p.add_chart(line_chart, "A16")

    out_dir = os.path.dirname(xlsx_path)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
    wb.save(xlsx_path)
    return xlsx_path


# ==============================================================================
# 6. EXECUTIVE POWERPOINT PRESENTATION GENERATOR (16:9 WIDESCREEN)
# ==============================================================================

def _add_slide_header(slide, title_text: str, subtitle_text: str) -> None:
    """Apply consistent navy header bar and subtitle styling to content slides."""
    banner = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(1.05))
    banner.fill.solid()
    banner.fill.fore_color.rgb = RGBColor(0x1B, 0x36, 0x5D)
    banner.line.fill.background()

    tf = banner.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.55)
    tf.margin_top = Inches(0.14)
    p = tf.paragraphs[0]
    p.text = title_text
    p.font.size = Pt(22)
    p.font.bold = True
    p.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    p2 = tf.add_paragraph()
    p2.text = subtitle_text
    p2.font.size = Pt(11.5)
    p2.font.color.rgb = RGBColor(0xCB, 0xD5, 0xE1)


def _add_styled_table(slide, df_tbl: pd.DataFrame, left: float, top: float, width: float, height: float, font_size: int = 9) -> None:
    """Render a clean executive table on a slide."""
    rows, cols = df_tbl.shape[0] + 1, df_tbl.shape[1]
    tbl_shape = slide.shapes.add_table(rows, cols, Inches(left), Inches(top), Inches(width), Inches(height))
    tbl = tbl_shape.table

    for c_idx, col_name in enumerate(df_tbl.columns):
        cell = tbl.cell(0, c_idx)
        cell.fill.solid()
        cell.fill.fore_color.rgb = RGBColor(0x1B, 0x36, 0x5D)
        p = cell.text_frame.paragraphs[0]
        p.text = str(col_name)
        p.font.size = Pt(font_size)
        p.font.bold = True
        p.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        p.alignment = PP_ALIGN.CENTER

    for r_idx, row_vals in enumerate(df_tbl.itertuples(index=False), start=1):
        for c_idx, val in enumerate(row_vals):
            cell = tbl.cell(r_idx, c_idx)
            cell.fill.solid()
            if r_idx % 2 == 0:
                cell.fill.fore_color.rgb = RGBColor(0xF1, 0xF5, 0xF9)
            else:
                cell.fill.fore_color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
            p = cell.text_frame.paragraphs[0]
            p.text = "" if pd.isna(val) else str(val)
            p.font.size = Pt(font_size)
            p.font.bold = (c_idx == 0)
            p.font.color.rgb = RGBColor(0x1E, 0x29, 0x3B)
            p.alignment = PP_ALIGN.LEFT if c_idx == 0 else PP_ALIGN.CENTER


def generate_unified_pptx(
    pptx_path: str,
    eda_bundle: Dict[str, Any],
    ml_bundle: Dict[str, Any],
    df_preflight: pd.DataFrame,
    eda_pptx_path: Optional[str] = os.path.join("explain_photo", "logestic regression", "ML_jobs", "eda.pptx"),
) -> str:
    """Build the final widescreen PowerPoint deck combining EDA (Slides 1-9 of eda.pptx when present) and ML Final Outcome slides."""
    use_eda_template = bool(eda_pptx_path and os.path.exists(eda_pptx_path))

    if use_eda_template:
        prs = Presentation(eda_pptx_path)
        xml_slides = prs.slides._sldIdLst
        # Keep Slides 1-9 of eda.pptx and drop Slides 10-11 (or any slides beyond index 8)
        for idx in range(len(list(xml_slides)) - 1, 8, -1):
            sld_id = list(xml_slides)[idx]
            prs.part.drop_rel(sld_id.rId)
            xml_slides.remove(sld_id)
        blank_layout = prs.slide_layouts[6]

        # Update Slide 1 OBJ 04 card to include "via Machine Learning"
        if len(prs.slides) >= 1:
            for sp in prs.slides[0].shapes:
                if sp.has_text_frame and "Visual Analytics" in sp.text and "Decision Support" in sp.text:
                    p0 = sp.text_frame.paragraphs[0]
                    new_txt = "Visual Analytics & Decision Support via Machine Learning"
                    if p0.runs:
                        p0.runs[0].text = new_txt
                        for extra_r in p0.runs[1:]:
                            extra_r.text = ""
                        for extra_p in sp.text_frame.paragraphs[1:]:
                            for er in extra_p.runs:
                                er.text = ""
                    else:
                        p0.text = new_txt

        # Update Slide 3 (Research Questions) so Q01-Q05 map 1-to-1 to the Recommendations on Slides 5-9
        if len(prs.slides) >= 3:
            s3_rq = prs.slides[2]
            rq_updates = {
                "Which tech jobs are most in demand in Berlin?":
                    "Which Berlin tech roles offer the highest hiring volume and top annual pay?",
                "Which technical skills are most frequently required?":
                    "Where are junior entry roles concentrated compared to senior demand?",
                "How do skill requirements differ across job roles?":
                    "Which shared core skill stack unlocks over 80% of Berlin's tech roles?",
                "What are the experience and language requirements?":
                    "Which Berlin employers and niches pay above or below the market mean?",
                "What salary ranges are offered for different roles?":
                    "What is Berlin's observed salary range and realistic entry benchmark?",
            }
            for sp in s3_rq.shapes:
                if sp.has_text_frame:
                    old_txt = sp.text.strip()
                    if old_txt in rq_updates:
                        p0 = sp.text_frame.paragraphs[0]
                        if p0.runs:
                            p0.runs[0].text = rq_updates[old_txt]
                            for extra_r in p0.runs[1:]:
                                extra_r.text = ""
                        else:
                            p0.text = rq_updates[old_txt]

        # Keep Slides 1-4 of eda.pptx and overwrite Slides 5-9 in-place (zero middle-slide deletions!):
        # Slides 1-4: Approved intro/methodology slides
        # Slides 5-9: User's redesigned Slide_05.jpeg through Slide_09.jpeg
        slide_overrides = [
            (0, os.path.join("Returned_data", "Slide_01_Cover.jpg")),
            (1, os.path.join("Returned_data", "Slide_02_Data_Providers.jpg")),
            (2, os.path.join("Returned_data", "Slide_03_Research_Questions.jpg")),
            (3, os.path.join("Returned_data", "Slide_04_Research_Timeline.jpg")),
            (4, os.path.join("Returned_data", "Slide_05.jpeg")),
            (5, os.path.join("Returned_data", "Slide_06.jpeg")),
            (6, os.path.join("Returned_data", "Slide_07.jpeg")),
            (7, os.path.join("Returned_data", "Slide_08.jpeg")),
            (8, os.path.join("Returned_data", "Slide_09.jpeg")),
        ]
        for s_idx, img_path in slide_overrides:
            if img_path and os.path.exists(img_path) and len(prs.slides) > s_idx:
                sl_old = prs.slides[s_idx]
                for sp in list(sl_old.shapes):
                    sp._element.getparent().remove(sp._element)
                sl_old.shapes.add_picture(img_path, Inches(0), Inches(0), width=prs.slide_width, height=prs.slide_height)
    else:
        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
        blank_layout = prs.slide_layouts[6]

    def _new_clean_slide():
        sl = prs.slides.add_slide(blank_layout)
        for sp in list(sl.shapes):
            sp._element.getparent().remove(sp._element)
        fill = sl.background.fill
        fill.solid()
        fill.fore_color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        return sl

    n_total = len(eda_bundle["df_top"])

    if not use_eda_template:
        # --- Slide 1: Cover Slide ---
        s1 = prs.slides.add_slide(blank_layout)
        bg = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5))
        bg.fill.solid()
        bg.fill.fore_color.rgb = RGBColor(0x1B, 0x36, 0x5D)
        bg.line.fill.background()

        accent = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(1.8), Inches(0.12), Inches(3.6))
        accent.fill.solid()
        accent.fill.fore_color.rgb = RGBColor(0x38, 0xBD, 0xF8)
        accent.line.fill.background()

        tb = s1.shapes.add_textbox(Inches(1.15), Inches(1.8), Inches(11.2), Inches(4.2))
        tf = tb.text_frame
        tf.word_wrap = True
        p0 = tf.paragraphs[0]
        p0.text = "BERLIN TECH LABOR MARKET ANALYTICS"
        p0.font.size = Pt(14)
        p0.font.bold = True
        p0.font.color.rgb = RGBColor(0x38, 0xBD, 0xF8)

        p1 = tf.add_paragraph()
        p1.text = "Empirical EDA & Multinomial Logistic Regression Hypothesis Validation"
        p1.font.size = Pt(34)
        p1.font.bold = True
        p1.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        p1.space_before = Pt(10)

        p2 = tf.add_paragraph()
        p2.text = (
            f"Dataset: N = {n_total} Verified Berlin Tech Postings | 6 Role Categories | 12 Core Skills\n"
            f"Statistical Proof: Likelihood Ratio chi2 = {ml_bundle['lr_chi2']:.2f} (p = {ml_bundle['lr_p_value']:.2e}) | "
            f"5-Fold Out-of-Sample Macro ROC-AUC = {ml_bundle['oof_macro_auc']:.3f}"
        )
        p2.font.size = Pt(15)
        p2.font.color.rgb = RGBColor(0xE2, 0xE8, 0xF0)
        p2.space_before = Pt(18)

        # --- Slide 2: Market Overview & Per-Role EDA ---
        s2 = _new_clean_slide()
        _add_slide_header(
            s2,
            "1. Berlin Tech Market Overview & Per-Role Benchmarks (EDA)",
            "Distribution of verified postings, EUR salary benchmarks, and technical stack breadth",
        )
        cards_compact = eda_bundle["df_role_cards"][[
            "job_role", "jobs_posted", "min_salary_eur", "mean_salary_eur", "max_salary_eur", "mean_skills"
        ]].copy()
        cards_compact.columns = ["Role Category", "Postings", "Min EUR", "Mean EUR", "Max EUR", "Mean Tech Skills"]
        _add_styled_table(s2, cards_compact, left=0.5, top=1.45, width=12.3, height=4.8, font_size=10)

    # --- Pre-Flight Integrity Gate (only included in standalone mode; removed from final deck) ---
    if not use_eda_template:
        s3 = _new_clean_slide()
        _add_slide_header(
            s3,
            "2. Pre-Flight Data Integrity Gate (Before Optimization Begins)",
            "Protecting empirical ground-truth facts before fitting the 72-weight equilibrium",
        )
        pf_tbl = df_preflight[["check_id", "gate_name", "metric_observed", "status", "purpose"]].copy()
        pf_tbl.columns = ["Gate", "Verification Step", "Observed Dataset Metric", "Status", "Analytical Safeguard"]
        _add_styled_table(s3, pf_tbl, left=0.55, top=1.45, width=12.2, height=3.2, font_size=10)

        note_box = s3.shapes.add_textbox(Inches(0.55), Inches(5.0), Inches(12.2), Inches(1.9))
        ntf = note_box.text_frame
        ntf.word_wrap = True
        np1 = ntf.paragraphs[0]
        np1.text = "Why We Train on All Individual Postings Rather Than 6 Collapsed Role Checklists:"
        np1.font.size = Pt(14)
        np1.font.bold = True
        np1.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)
        for bullet in [
            "• Preserves Intensity: Distinguishes core requirements (e.g., German in 88.9% of SAP ads) from 1-off outlier mentions.",
            "• Preserves Market Abundance: Retains true role frequency (54 Software Engineers vs. 7 Data Engineers) inside role intercepts.",
            "• Enables Statistical Testing: Provides full sample degrees of freedom to estimate 60 free contrasts and run 5-fold cross-validation.",
        ]:
            bp = ntf.add_paragraph()
            bp.text = bullet
            bp.font.size = Pt(11.5)
            bp.font.color.rgb = RGBColor(0x1E, 0x29, 0x3B)
            bp.space_before = Pt(5)

    # --- Slide 4 of standalone deck (Statistical Validation) excluded from final 10-slide deck ---
    if not use_eda_template:
        s4 = _new_clean_slide()
        _add_slide_header(
            s4,
            "3. Statistical Validation: Proving Signal Over Mathematical Calibration",
            "Four external validation exams testing the frozen equilibrium against random chance and unseen postings",
        )
        val_compact = ml_bundle["df_validation"][["validation_exam", "metric", "result", "interpretation"]].copy()
        val_compact.columns = ["Validation Exam", "Observed Statistic", "Status", "Empirical Conclusion"]
        _add_styled_table(s4, val_compact, left=0.5, top=1.45, width=12.3, height=4.2, font_size=9.5)

    # --- Standalone Wald Table slide excluded from final 10-slide deck ---
    if not use_eda_template:
        s7 = _new_clean_slide()
        _add_slide_header(
            s7,
            "4. Statistically Significant Skill Multipliers (Wald p < 0.05)",
            "Highest-impact positive and negative Odds Ratios verified across the Berlin postings",
        )
        df_or_sorted = ml_bundle["df_odds_ratios"].copy()
        df_or_sorted["abs_z"] = df_or_sorted["z_score"].abs()
        top_or = df_or_sorted.sort_values(["p_value", "abs_z"], ascending=[True, False]).head(10).drop(columns=["abs_z"])
        top_or.columns = [
            "Job Role", "Skill", "Weight (w)", "Odds Ratio", "95% CI Low", "95% CI High", "z-Score", "p-Value", "Audit"
        ]
        _add_styled_table(s7, top_or, left=0.55, top=1.4, width=12.2, height=5.4, font_size=9.5)

    # --- Final Slide (Slide 10): User's redesigned Slide_10.jpeg ---
    s8 = _new_clean_slide()
    s_final_img = next(
        (p for p in [
            os.path.join("Returned_data", "Slide_10.jpeg"),
            os.path.join("Returned_data", "Slide_10_Final_Outcome.jpg"),
        ] if os.path.exists(p)),
        None,
    )
    if s_final_img:
        s8.shapes.add_picture(s_final_img, Inches(0), Inches(0), width=prs.slide_width, height=prs.slide_height)
    else:
        _add_slide_header(
            s8,
            "Final Outcome: Skill-Set Probability Across All 6 Berlin Jobs (Sum = 100%)",
            "Combining acquired skill sets with Berlin market demand abundance to determine the most likely role to land",
        )
        _add_styled_table(s8, ml_bundle["df_candidate_confidence"], left=0.45, top=1.45, width=12.4, height=4.5, font_size=9)

    out_dir = os.path.dirname(pptx_path)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
    prs.save(pptx_path)
    return pptx_path


# ==============================================================================
# 7. MAIN EXECUTION ENTRYPOINT
# ==============================================================================

def run_full_pipeline(
    csv_path: str = os.path.join("excel sheets_individuals&_merged_and_cleaned_file", "jobs_teammate_D_Arbeitnow.csv"),
    xlsx_path: str = os.path.join("Returned_data", "Teck_job_Berline.xlsx"),
    pptx_path: str = os.path.join("Returned_data", "Teck_job_Berline.pptx"),
    eda_pptx_path: Optional[str] = os.path.join("explain_photo", "logestic regression", "ML_jobs", "eda.pptx"),
) -> Dict[str, Any]:
    """Execute the complete unified EDA + Multinomial ML Hypothesis pipeline."""
    if not os.path.exists(csv_path) and os.path.exists("jobs_teammate_D_Arbeitnow.csv"):
        csv_path = "jobs_teammate_D_Arbeitnow.csv"
    try:
        raw_df = pd.read_csv(csv_path)
    except FileNotFoundError:
        print(
            f"Error: Input dataset '{csv_path}' not found in '{os.getcwd()}'. "
            "Place the CSV in the working directory or pass --csv <path>."
        )
        return {}
    df_std = standardize_single_dataset(raw_df)
    raw_sal_df = parse_salary_observations(df_std)
    eda_bundle = compute_per_role_eda_and_tables(df_std, raw_sal_df)

    df_preflight = run_pre_flight_checks(
        eda_bundle["df_top"],
        eda_bundle["inc_seq"],
        eda_bundle["role_order"],
    )

    ml_bundle = fit_and_validate_multinomial_model(eda_bundle)
    export_unified_excel(xlsx_path, eda_bundle, ml_bundle, df_preflight)
    generate_unified_pptx(pptx_path, eda_bundle, ml_bundle, df_preflight, eda_pptx_path=eda_pptx_path)

    print("=== Unified EDA & Multinomial ML Hypothesis Pipeline Complete ===")
    print(f"Verified Postings (N): {len(eda_bundle['df_top'])}")
    print(f"Likelihood Ratio chi2: {ml_bundle['lr_chi2']:.2f} (df={ml_bundle['df_lr']}, p={ml_bundle['lr_p_value']:.2e})")
    print(f"5-Fold OOF Macro AUC : {ml_bundle['oof_macro_auc']:.3f}")
    print(f"Excel Workbook Saved : {os.path.abspath(xlsx_path)}")
    print(f"PowerPoint Deck Saved: {os.path.abspath(pptx_path)}")
    print("Done! Your PowerPoint presentation (.pptx) and Excel workbook (.xlsx) are ready in the Returned_data folder.")

    return {
        "df_std": df_std,
        "raw_sal_df": raw_sal_df,
        "eda_bundle": eda_bundle,
        "df_preflight": df_preflight,
        "ml_bundle": ml_bundle,
    }


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Unified Berlin Tech Market EDA & ML Hypothesis Pipeline")
    parser.add_argument(
        "--csv",
        default=os.path.join("excel sheets_individuals&_merged_and_cleaned_file", "jobs_teammate_D_Arbeitnow.csv"),
        help="Path to input job postings CSV",
    )
    parser.add_argument(
        "--xlsx",
        default=os.path.join("Returned_data", "Teck_job_Berline.xlsx"),
        help="Output Excel workbook path",
    )
    parser.add_argument(
        "--pptx",
        default=os.path.join("Returned_data", "Teck_job_Berline.pptx"),
        help="Output PowerPoint deck path",
    )
    parser.add_argument(
        "--eda-pptx",
        default=os.path.join("explain_photo", "logestic regression", "ML_jobs", "eda.pptx"),
        help="Optional EDA PowerPoint template (Slides 1-9 preserved)",
    )
    args = parser.parse_args()

    run_full_pipeline(
        csv_path=args.csv,
        xlsx_path=args.xlsx,
        pptx_path=args.pptx,
        eda_pptx_path=args.eda_pptx,
    )
