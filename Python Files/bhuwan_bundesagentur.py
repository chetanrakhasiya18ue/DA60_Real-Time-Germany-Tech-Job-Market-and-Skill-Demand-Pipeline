import base64
import html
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

BASE_URL = "https://rest.arbeitsagentur.de/jobboerse/jobsuche-service"
SEARCH_URL = f"{BASE_URL}/pc/v6/jobs"
DETAIL_URL_TEMPLATE = f"{BASE_URL}/pc/v4/jobdetails/{{encoded_refnr}}"
HEADERS = {
    "X-API-Key": "jobboerse-jobsuche",
    "Accept": "application/json",
}

SEARCH_QUERIES = [
    "Data Analyst",
    "Data Scientist",
    "Data Engineer",
    "Business Intelligence",
    "Machine Learning",
]
LOCATION = "Berlin"
PAGE_SIZE = 100
MAX_PAGES_PER_QUERY = 2

COUNTRY_MAP = {
    "deutschland": "Germany",
    "germany": "Germany",
    "österreich": "Austria",
    "austria": "Austria",
    "schweiz": "Switzerland",
    "switzerland": "Switzerland",
}


def normalize_country(raw_country: str | None, fallback: str = "Germany") -> str:
    cleaned = (raw_country or "").strip()
    if not cleaned:
        return fallback
    return COUNTRY_MAP.get(cleaned.lower(), cleaned)


def format_posting_date(raw_date) -> str:
    if raw_date is None or raw_date == "":
        return ""
    if isinstance(raw_date, (int, float)):
        return datetime.fromtimestamp(raw_date, tz=timezone.utc).strftime("%Y-%m-%d")
    raw_str = str(raw_date).strip()
    if raw_str.isdigit():
        return datetime.fromtimestamp(int(raw_str), tz=timezone.utc).strftime("%Y-%m-%d")
    match = re.match(r"^(\d{4}-\d{2}-\d{2})", raw_str)
    return match.group(1) if match else raw_str


def is_data_job(title: str, occupation: str = "") -> bool:
    combined = f"{title or ''} {occupation or ''}".lower()
    patterns = [
        r"\bdata\b",
        r"\bdaten(?:analyse|analyst\w*|bank\w*|wissenschaft\w*|ingenieur\w*|architekt\w*|modell\w*|management|integration|pipeline\w*)?\b",
        r"\banalyst\w*",
        r"\banalytics\b",
        r"\bscientist\w*",
        r"\bbi\b",
        r"\bbusiness intelligence\b",
        r"\bmachine learning\b",
        r"\bml\b",
        r"\bai\b",
        r"\bki\b",
        r"\bartificial intelligence\b",
        r"\bkünstliche intelligenz\b",
        r"\bdeep learning\b",
        r"\betl\b",
        r"\bdatabase\b",
        r"\bsnowflake\b",
        r"\bdatabricks\b",
    ]
    return any(re.search(p, combined) for p in patterns)


def classify_role(title: str, occupation: str = "") -> str:
    for candidate in (title or "", occupation or ""):
        t = candidate.lower()
        if not t:
            continue
        if "analytics engineer" in t:
            return "Analytics Engineer"
        if (
            "machine learning" in t
            or re.search(r"\bml\b", t)
            or (re.search(r"\b(?:ai|ki)\b", t) and ("engineer" in t or "entwickler" in t or "ingenieur" in t))
        ):
            return "ML Engineer"
        if "scientist" in t:
            return "Data Scientist"
        if "architect" in t or "architekt" in t:
            return "Data Architect"
        if re.search(r"\bbi\b", t) or "business intelligence" in t:
            return "BI Analyst"
        if (
            (("data" in t or "daten" in t) and ("engineer" in t or "ingenieur" in t or "entwickler" in t))
            or re.search(r"\betl\b", t)
        ):
            return "Data Engineer"
        if "analyst" in t or "analytics" in t or "datenanalyse" in t:
            return "Data Analyst"
    return "Other Data Role"


def detect_experience_level(title_lower: str, emp_hint_lower: str, desc_lower: str) -> str:
    junior_pattern = (
        r"\b(?:junior|entry[\s_-]?level|entry|graduate|werkstudent\w*|working student|"
        r"intern|internship|praktikum|praktikant\w*|trainee|berufseinstieg|berufseinsteiger\w*)\b"
    )
    senior_pattern = (
        r"\b(?:senior|sr\.?|lead|principal|staff|head of|director|manager|"
        r"chief|vp|teamleitung|teamleiter\w*|berufserfahren)\b"
    )

    for text in (title_lower, emp_hint_lower):
        if re.search(junior_pattern, text):
            return "junior"
        if re.search(senior_pattern, text):
            return "senior"

    if re.search(r"\b(?:junior|entry[\s_-]?level|werkstudent\w*|working student|internship|praktikum)\b", desc_lower):
        return "junior"
    if re.search(r"\b(?:senior|lead|principal|staff)\b", desc_lower):
        return "senior"
    return "mid-level"


def detect_employment_type(emp_hint: str, title_lower: str, desc_lower: str) -> str:
    hint_tokens = {tok for tok in re.split(r"[;\s,|/]+", (emp_hint or "").lower()) if tok}
    # Bundesagentur work-time codes: "tz" = Teilzeit, "mj" = Minijob, "vz" = Vollzeit
    if hint_tokens & {"tz", "mj", "teilzeit", "minijob", "part-time", "part_time"}:
        return "part-time"

    part_time_pattern = (
        r"\b(?:part[\s_-]?time|teilzeit\w*|minijob|werkstudent\w*|working student)\b"
    )
    if re.search(part_time_pattern, f"{title_lower} {desc_lower}"):
        return "part-time"
    return "full-time"


def build_standard_row(
    job_id,
    title,
    company,
    industry,
    city,
    country,
    raw_desc,
    min_sal,
    max_sal,
    emp_hint,
    posting_date,
    platform,
    job_url,
    occupation="",
):
    title_lower = (title or "").lower()
    clean_desc = re.sub(r"<[^>]+>", " ", raw_desc or "")
    clean_desc = re.sub(r"\s+", " ", html.unescape(clean_desc)).strip()
    desc_lower = clean_desc.lower()
    emp_hint_lower = (emp_hint or "").lower()
    searchable_text = f"{title_lower} {desc_lower}"

    experience_level = detect_experience_level(title_lower, emp_hint_lower, desc_lower)
    employment_type = detect_employment_type(emp_hint_lower, title_lower, desc_lower)

    flags = {
        "sql": bool(re.search(r"\bsql\b", searchable_text)),
        "excel": bool(re.search(r"\bexcel\b", searchable_text)),
        "power_bi": bool(re.search(r"\bpower\s?bi\b", searchable_text)),
        "tableau": bool(re.search(r"\btableau\b", searchable_text)),
        "dbt": bool(re.search(r"\bdbt\b", searchable_text)),
        "python": bool(re.search(r"\bpython\b", searchable_text)),
        "machine_learning": bool(re.search(r"\bmachine learning\b", searchable_text)),
        "statistics": bool(re.search(r"\b(?:statistic(?:s|al)?|statistik)\b", searchable_text)),
        "spark": bool(re.search(r"\bspark\b", searchable_text)),
        "docker": bool(re.search(r"\bdocker\b", searchable_text)),
        "airflow": bool(re.search(r"\bairflow\b", searchable_text)),
        "aws": bool(re.search(r"\baws\b", searchable_text)),
        "cloud": bool(re.search(r"\b(?:aws|gcp|google cloud|azure|cloud)\b", searchable_text)),
        "german": bool(re.search(r"\b(?:german|deutsch|deutschkenntnisse)\b", searchable_text)),
        "english": bool(re.search(r"\b(?:english|englisch|englischkenntnisse)\b", searchable_text)),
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
        "job_role": classify_role(title, occupation),
        "company_name": company or "",
        "industry": industry or "",
        "city": city or "Unspecified",
        "country": normalize_country(country, fallback="Germany"),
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


def fetch_job_details(session: requests.Session, refnr: str) -> dict:
    """Fetch full job details for a BA reference number; returns {} if unavailable."""
    if not refnr:
        return {}
    encoded_refnr = base64.b64encode(refnr.encode("utf-8")).decode("ascii")
    url = DETAIL_URL_TEMPLATE.format(encoded_refnr=encoded_refnr)
    try:
        resp = session.get(url, timeout=15)
        if resp.status_code == 200:
            return resp.json() or {}
    except requests.RequestException:
        pass
    return {}


def fetch_bundesagentur_jobs(
    queries: list[str] = SEARCH_QUERIES,
    location: str = LOCATION,
    page_size: int = PAGE_SIZE,
    max_pages: int = MAX_PAGES_PER_QUERY,
    include_details: bool = True,
) -> list[dict]:
    seen_ids: set[str] = set()
    rows: list[dict] = []

    with requests.Session() as session:
        session.headers.update(HEADERS)

        for query in queries:
            for page in range(1, max_pages + 1):
                params = {
                    "was": query,
                    "wo": location,
                    "size": page_size,
                    "page": page,
                }
                response = session.get(SEARCH_URL, params=params, timeout=30)
                response.raise_for_status()
                payload = response.json() or {}
                raw_jobs = payload.get("stellenangebote") or payload.get("ergebnisliste") or []
                if not raw_jobs:
                    break

                for idx, job in enumerate(raw_jobs):
                    raw_refnr = job.get("refnr") or job.get("referenznummer")
                    refnr = str(raw_refnr or f"ba_{query}_{page}_{idx}")
                    if refnr in seen_ids:
                        continue

                    occupation = job.get("beruf") or job.get("hauptberuf") or ""
                    title = job.get("titel") or job.get("stellenangebotsTitel") or occupation
                    if not is_data_job(title, occupation):
                        continue

                    seen_ids.add(refnr)
                    details = fetch_job_details(session, raw_refnr) if include_details else {}

                    description = (
                        details.get("stellenbeschreibung")
                        or details.get("stellenangebotsBeschreibung")
                        or job.get("stellenbeschreibung")
                        or f"{title} {occupation}".strip()
                    )
                    industry = (
                        job.get("branche")
                        or details.get("branche")
                        or details.get("branchengruppe")
                        or ""
                    )

                    arbeitsort = job.get("arbeitsort") or {}
                    if not arbeitsort and job.get("stellenlokationen"):
                        first_loc = job["stellenlokationen"][0] or {}
                        arbeitsort = first_loc.get("adresse") or first_loc
                    city = arbeitsort.get("ort") or location
                    country = arbeitsort.get("land") or "Germany"

                    arbeitszeit_models = details.get("arbeitszeitmodelle") or []
                    if isinstance(arbeitszeit_models, list):
                        models_str = " ".join(str(m) for m in arbeitszeit_models)
                    else:
                        models_str = str(arbeitszeit_models)
                    emp_hint = " ".join(filter(None, [job.get("arbeitszeit"), models_str]))

                    posting_date = (
                        job.get("aktuelleVeroeffentlichungsdatum")
                        or details.get("aktuelleVeroeffentlichungsdatum")
                        or job.get("veroeffentlichtungszeitraum", {}).get("von")
                    )
                    job_url = (
                        job.get("externeUrl")
                        or details.get("externeUrl")
                        or f"https://www.arbeitsagentur.de/jobsuche/jobdetail/{refnr}"
                    )

                    row = build_standard_row(
                        job_id=refnr,
                        title=title,
                        company=(
                            job.get("arbeitgeber")
                            or job.get("firma")
                            or details.get("arbeitgeber")
                            or details.get("firma")
                        ),
                        industry=industry,
                        city=city,
                        country=country,
                        raw_desc=description,
                        min_sal=None,
                        max_sal=None,
                        emp_hint=emp_hint,
                        posting_date=posting_date,
                        platform="Bundesagentur für Arbeit",
                        job_url=job_url,
                        occupation=occupation,
                    )
                    rows.append(row)

                if len(raw_jobs) < page_size:
                    break

    return rows


if __name__ == "__main__":
    rows = fetch_bundesagentur_jobs()
    df_b = pd.DataFrame(rows, columns=TARGET_COLUMNS)
    df_b.to_excel("jobs_teammate_B_ba.xlsx", index=False, engine="openpyxl")
    print(f"Teammate B saved {len(df_b)} rows to jobs_teammate_B_ba.xlsx")
