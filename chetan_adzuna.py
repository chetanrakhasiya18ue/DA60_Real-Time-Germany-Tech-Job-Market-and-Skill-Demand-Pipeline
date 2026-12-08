import html
import os
import re
from datetime import datetime, timezone

import pandas as pd
import requests

TARGET_COLUMNS = [
    "job_id", "job_title", "job_role", "company_name", "industry",
    "city", "country", "job_description", "skills_found", "experience_level",
    "language_req", "min_salary", "max_salary", "employment_type",
    "posting_date", "source_platform", "job_url",
    "sql", "excel", "power_bi", "tableau", "dbt", "python",
    "machine_learning", "statistics", "spark", "docker", "airflow",
    "aws", "cloud", "german", "english"
]

APP_ID = os.getenv("ADZUNA_APP_ID", "YOUR_ADZUNA_APP_ID")      # Replace or set ADZUNA_APP_ID env var
APP_KEY = os.getenv("ADZUNA_APP_KEY", "YOUR_ADZUNA_APP_KEY")   # Replace or set ADZUNA_APP_KEY env var

SEARCH_QUERIES = [
    "data analyst",
    "data scientist",
    "data engineer",
    "business intelligence",
    "machine learning",
]
LOCATION = "Berlin"
RESULTS_PER_PAGE = 50
MAX_PAGES_PER_QUERY = 2


def format_posting_date(raw_date) -> str:
    if raw_date is None or raw_date == "":
        return ""
    if isinstance(raw_date, (int, float)):
        return datetime.fromtimestamp(raw_date, tz=timezone.utc).strftime("%Y-%m-%d")
    raw_str = str(raw_date).strip()
    if raw_str.isdigit():
        return datetime.fromtimestamp(int(raw_str), tz=timezone.utc).strftime("%Y-%m-%d")
    # Handle ISO timestamps like "2026-12-03T14:22:01Z"
    match = re.match(r"^(\d{4}-\d{2}-\d{2})", raw_str)
    return match.group(1) if match else raw_str


def parse_adzuna_city(location_obj: dict, fallback: str = "Berlin") -> str:
    area = (location_obj or {}).get("area") or []
    if not area:
        return fallback
    # Adzuna DE area looks like ["Deutschland", "Berlin", "Mitte"] -> keep "Berlin" instead of sub-district
    if any(str(part).strip().lower() == "berlin" for part in area):
        return "Berlin"
    # Otherwise pick the most specific entry after country/state
    return str(area[-1]).strip() or fallback


def is_data_job(title: str) -> bool:
    t = (title or "").lower()
    patterns = [
        r"\bdata\b",
        r"\bdaten\b",
        r"\banalyst\b",
        r"\banalytics\b",
        r"\bscientist\b",
        r"\bbi\b",
        r"\bbusiness intelligence\b",
        r"\bmachine learning\b",
        r"\bml\b",
        r"\bai\b",
        r"\bki\b",
        r"\bartificial intelligence\b",
        r"\bdeep learning\b",
        r"\betl\b",
        r"\bdatabase\b",
        r"\bsnowflake\b",
        r"\bdatabricks\b",
    ]
    return any(re.search(p, t) for p in patterns)


def classify_role(title: str) -> str:
    t = (title or "").lower()
    if "analytics engineer" in t:
        return "Analytics Engineer"
    if (
        "machine learning" in t
        or re.search(r"\bml\b", t)
        or (re.search(r"\b(?:ai|ki)\b", t) and "engineer" in t)
    ):
        return "ML Engineer"
    if "scientist" in t:
        return "Data Scientist"
    if "architect" in t or "architekt" in t:
        return "Data Architect"
    if re.search(r"\bbi\b", t) or "business intelligence" in t:
        return "BI Analyst"
    if (("data" in t or "daten" in t) and "engineer" in t) or re.search(r"\betl\b", t):
        return "Data Engineer"
    if "analyst" in t or "analytics" in t:
        return "Data Analyst"
    return "Other Data Role"


def detect_experience_level(title_lower: str, emp_hint_lower: str, desc_lower: str) -> str:
    junior_pattern = (
        r"\b(?:junior|entry[\s_-]?level|entry|graduate|werkstudent|working student|"
        r"intern|internship|praktikum|praktikant|stage|trainee|berufseinstieg|débutant)\b"
    )
    senior_pattern = (
        r"\b(?:senior|sr\.?|lead|principal|staff|head of|director|manager|"
        r"chief|vp|partner|executive|teamleitung|berufserfahren)\b"
    )

    for text in (title_lower, emp_hint_lower):
        if re.search(junior_pattern, text):
            return "junior"
        if re.search(senior_pattern, text):
            return "senior"

    if re.search(r"\b(?:junior|entry[\s_-]?level|werkstudent|working student|internship|praktikum)\b", desc_lower):
        return "junior"
    if re.search(r"\b(?:senior|lead|principal|staff)\b", desc_lower):
        return "senior"
    return "mid-level"


def build_standard_row(job_id, title, company, industry, city, country, raw_desc,
                       min_sal, max_sal, emp_hint, posting_date, platform, job_url):
    title_lower = (title or "").lower()
    clean_desc = re.sub(r"<[^>]+>", " ", raw_desc or "")
    clean_desc = re.sub(r"\s+", " ", html.unescape(clean_desc)).strip()
    desc_lower = clean_desc.lower()
    emp_hint_lower = (emp_hint or "").lower()

    # Experience level
    experience_level = detect_experience_level(title_lower, emp_hint_lower, desc_lower)

    # Employment type (handles Adzuna's "part_time" / "full_time" & avoids "partner"/"department")
    emp_text = f"{emp_hint_lower} {title_lower} {desc_lower}"
    part_time_pattern = r"\b(?:part[\s_-]?time|teilzeit|teilzeitbeschäftigung|minijob|werkstudent|working student)\b"
    employment_type = "part-time" if re.search(part_time_pattern, emp_text) else "full-time"

    # Skill & language flags (word-boundary safe)
    flags = {
        "sql": bool(re.search(r"\bsql\b", desc_lower)),
        "excel": bool(re.search(r"\bexcel\b", desc_lower)),
        "power_bi": bool(re.search(r"\bpower\s?bi\b", desc_lower)),
        "tableau": bool(re.search(r"\btableau\b", desc_lower)),
        "dbt": bool(re.search(r"\bdbt\b", desc_lower)),
        "python": bool(re.search(r"\bpython\b", desc_lower)),
        "machine_learning": bool(re.search(r"\bmachine learning\b", desc_lower)),
        "statistics": bool(re.search(r"\bstatistic(?:s|al)?\b", desc_lower)),
        "spark": bool(re.search(r"\bspark\b", desc_lower)),
        "docker": bool(re.search(r"\bdocker\b", desc_lower)),
        "airflow": bool(re.search(r"\bairflow\b", desc_lower)),
        "aws": bool(re.search(r"\baws\b", desc_lower)),
        "cloud": bool(re.search(r"\b(?:aws|gcp|google cloud|azure|cloud)\b", desc_lower)),
        "german": bool(re.search(r"\b(?:german|deutsch)\b", desc_lower)),
        "english": bool(re.search(r"\b(?:english|englisch)\b", desc_lower)),
    }

    skill_keys = [
        "sql", "excel", "power_bi", "tableau", "dbt", "python",
        "machine_learning", "statistics", "spark", "docker", "airflow", "aws", "cloud"
    ]
    skills_found = ", ".join([k.replace("_", " ").upper() for k in skill_keys if flags[k]])

    langs = []
    if flags["german"]:
        langs.append("German")
    if flags["english"]:
        langs.append("English")

    return {
        "job_id": job_id,
        "job_title": title or "",
        "job_role": classify_role(title),
        "company_name": company or "",
        "industry": industry or "",
        "city": city or "Unspecified",
        "country": country or "Germany",
        "job_description": clean_desc,
        "skills_found": skills_found,
        "experience_level": experience_level,
        "language_req": ", ".join(langs),
        "min_salary": min_sal,
        "max_salary": max_sal,
        "employment_type": employment_type,
        "posting_date": format_posting_date(posting_date),
        "source_platform": platform,
        "job_url": job_url or "",
        **flags,
    }


def fetch_adzuna_jobs(app_id: str, app_key: str) -> list[dict]:
    if not app_id or not app_key or "YOUR_ADZUNA_" in app_id or "YOUR_ADZUNA_" in app_key:
        raise ValueError(
            "Missing Adzuna credentials. Set ADZUNA_APP_ID and ADZUNA_APP_KEY "
            "environment variables or replace APP_ID and APP_KEY in chetan_adzuna.py."
        )

    seen_ids = set()
    rows = []

    for query in SEARCH_QUERIES:
        for page in range(1, MAX_PAGES_PER_QUERY + 1):
            url = f"https://api.adzuna.com/v1/api/jobs/de/search/{page}"
            params = {
                "app_id": app_id,
                "app_key": app_key,
                "what": query,
                "where": LOCATION,
                "results_per_page": RESULTS_PER_PAGE,
            }
            response = requests.get(url, params=params, timeout=30)
            response.raise_for_status()
            raw_jobs = response.json().get("results", [])
            if not raw_jobs:
                break

            for idx, job in enumerate(raw_jobs):
                job_id = str(job.get("id") or f"adzuna_{query}_{page}_{idx}")
                if job_id in seen_ids:
                    continue

                title = job.get("title") or ""
                if not is_data_job(title):
                    continue

                seen_ids.add(job_id)
                company = (job.get("company") or {}).get("display_name")
                category = (job.get("category") or {}).get("label")
                city = parse_adzuna_city(job.get("location"), fallback=LOCATION)
                emp_hint = " ".join(
                    filter(None, [job.get("contract_time"), job.get("contract_type")])
                )

                row = build_standard_row(
                    job_id=job_id,
                    title=title,
                    company=company,
                    industry=category,
                    city=city,
                    country="Germany",
                    raw_desc=job.get("description"),
                    min_sal=job.get("salary_min"),
                    max_sal=job.get("salary_max"),
                    emp_hint=emp_hint,
                    posting_date=job.get("created"),
                    platform="Adzuna",
                    job_url=job.get("redirect_url"),
                )
                rows.append(row)

            if len(raw_jobs) < RESULTS_PER_PAGE:
                break

    return rows


if __name__ == "__main__":
    rows = fetch_adzuna_jobs(APP_ID, APP_KEY)
    df_c = pd.DataFrame(rows, columns=TARGET_COLUMNS)
    df_c.to_excel("jobs_teammate_C_adzuna.xlsx", index=False, engine="openpyxl")
    print(f"Teammate C saved {len(df_c)} rows to jobs_teammate_C_adzuna.xlsx")

