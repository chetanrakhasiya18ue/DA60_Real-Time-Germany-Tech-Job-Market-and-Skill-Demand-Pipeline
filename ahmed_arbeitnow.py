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

COUNTRY_ALIASES = {
    "germany": "Germany",
    "deutschland": "Germany",
    "uk": "United Kingdom",
    "united kingdom": "United Kingdom",
    "northern ireland": "United Kingdom",
    "france": "France",
    "netherlands": "Netherlands",
    "nederland": "Netherlands",
    "switzerland": "Switzerland",
    "schweiz": "Switzerland",
    "suisse": "Switzerland",
    "austria": "Austria",
    "österreich": "Austria",
}

REGION_OR_CITY_TO_COUNTRY = {
    "berlin": "Germany", "munich": "Germany", "münchen": "Germany", "bavaria": "Germany",
    "hamburg": "Germany", "frankfurt": "Germany", "frankfurt am main": "Germany",
    "cologne": "Germany", "köln": "Germany", "düsseldorf": "Germany", "stuttgart": "Germany",
    "leipzig": "Germany", "dortmund": "Germany", "bochum": "Germany", "freiburg": "Germany",
    "brandenburg": "Germany", "magdeburg": "Germany", "halle": "Germany", "osnabrück": "Germany",
    "pforzheim": "Germany", "worms": "Germany", "ratingen": "Germany", "siegburg": "Germany",
    "laupheim": "Germany", "bad homburg": "Germany", "friedrichshafen": "Germany",
    "schönefeld": "Germany", "ludwigsfelde": "Germany", "monheim": "Germany",
    
    "london": "United Kingdom", "manchester": "United Kingdom", "birmingham": "United Kingdom",
    "bristol": "United Kingdom", "glasgow": "United Kingdom", "belfast": "United Kingdom",
    "edinburgh": "United Kingdom", "suffolk": "United Kingdom",
    
    "paris": "France", "lyon": "France", "toulouse": "France", "bordeaux": "France",
    "saint-denis": "France", "marseille": "France", "lille": "France", "nantes": "France",
    "île-de-france": "France", "occitanie": "France", "grand est": "France",
    "hauts-de-france": "France", "auvergne-rhône-alpes": "France",
    "provence-alpes-côte d'azur": "France",
    
    "amsterdam": "Netherlands", "utrecht": "Netherlands", "rotterdam": "Netherlands",
    "almere": "Netherlands", "zwolle": "Netherlands", "eindhoven": "Netherlands",
    "the hague": "Netherlands", "den haag": "Netherlands", "noord-holland": "Netherlands",
    "zuid-holland": "Netherlands", "flevoland": "Netherlands", "overijssel": "Netherlands",
    "noord-brabant": "Netherlands", "gelderland": "Netherlands",
    # Switzerland
    "zurich": "Switzerland", "zürich": "Switzerland", "geneva": "Switzerland",
    "basel": "Switzerland", "bern": "Switzerland", "lausanne": "Switzerland",
    "luzern": "Switzerland", "st. gallen": "Switzerland", "winterthur": "Switzerland",
    "vaud": "Switzerland", "neuchâtel": "Switzerland", "thun": "Switzerland",
    "adliswil": "Switzerland", "kreuzlingen": "Switzerland",
}


def parse_location(raw_location: str) -> tuple[str, str]:
    loc = (raw_location or "").strip()
    if not loc:
        return "Unspecified", "Unspecified"

    loc_lower = loc.lower()

    
    if "remote" in loc_lower or "anywhere in" in loc_lower:
        for key, normalized in COUNTRY_ALIASES.items():
            if re.search(rf"\b{re.escape(key)}\b", loc_lower):
                return "Remote", normalized
        return "Remote", "Unspecified"

    parts = [p.strip() for p in loc.split(",") if p.strip()]
    city = parts[0] if parts else "Unspecified"

    
    if " - " in city:
        left, right = [s.strip() for s in city.split(" - ", 1)]
        if left.lower() in COUNTRY_ALIASES:
            country = COUNTRY_ALIASES[left.lower()]
            cleaned_city = re.sub(r"\s+office$", "", right, flags=re.IGNORECASE).strip()
            return cleaned_city or "Unspecified", country
    city = re.sub(r"\s+office$", "", city, flags=re.IGNORECASE).strip()

    
    for part in reversed(parts):
        part_clean = re.sub(r"\s+office$", "", part, flags=re.IGNORECASE).strip().lower()
        if part_clean in COUNTRY_ALIASES:
            return city, COUNTRY_ALIASES[part_clean]
        if part_clean in REGION_OR_CITY_TO_COUNTRY:
            return city, REGION_OR_CITY_TO_COUNTRY[part_clean]
        # Partial token match (e.g. "Berlin; Munich", "Schönefeld bei Berlin")
        for token, mapped_country in REGION_OR_CITY_TO_COUNTRY.items():
            if re.search(rf"\b{re.escape(token)}\b", part_clean):
                return city, mapped_country

    return city, "Unspecified"


def format_posting_date(raw_date) -> str:
    if raw_date is None or raw_date == "":
        return ""
    if isinstance(raw_date, (int, float)):
        return datetime.fromtimestamp(raw_date, tz=timezone.utc).strftime("%Y-%m-%d")
    if isinstance(raw_date, str) and raw_date.isdigit():
        return datetime.fromtimestamp(int(raw_date), tz=timezone.utc).strftime("%Y-%m-%d")
    return str(raw_date)


def is_data_job(title: str) -> bool:
    t = (title or "").lower()
    patterns = [
        r"\bdata\b",
        r"\banalyst\b",
        r"\banalytics\b",
        r"\bscientist\b",
        r"\bbi\b",
        r"\bbusiness intelligence\b",
        r"\bmachine learning\b",
        r"\bml\b",
        r"\bai\b",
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
        or (re.search(r"\bai\b", t) and "engineer" in t)
    ):
        return "ML Engineer"
    if "scientist" in t:
        return "Data Scientist"
    if "architect" in t:
        return "Data Architect"
    if re.search(r"\bbi\b", t) or "business intelligence" in t:
        return "BI Analyst"
    if ("data" in t and "engineer" in t) or re.search(r"\betl\b", t):
        return "Data Engineer"
    if "analyst" in t or "analytics" in t:
        return "Data Analyst"
    return "Other Data Role"


def detect_experience_level(title_lower: str, emp_hint_lower: str, desc_lower: str) -> str:
    junior_pattern = (
        r"\b(?:junior|entry[\s-]?level|entry|graduate|werkstudent|working student|"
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

    if re.search(r"\b(?:junior|entry[\s-]?level|werkstudent|working student|internship|praktikum)\b", desc_lower):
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

    
    experience_level = detect_experience_level(title_lower, emp_hint_lower, desc_lower)


    emp_text = f"{emp_hint_lower} {title_lower} {desc_lower}"
    part_time_pattern = r"\b(?:part[\s-]?time|teilzeit|teilzeitbeschäftigung|minijob|werkstudent|working student)\b"
    employment_type = "part-time" if re.search(part_time_pattern, emp_text) else "full-time"

    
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
        "country": country or "Unspecified",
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


if __name__ == "__main__":
    url = "https://www.arbeitnow.com/api/job-board-api"
    response = requests.get(url, timeout=30)
    response.raise_for_status()
    raw_jobs = response.json().get("data", [])

    rows = []
    for idx, job in enumerate(raw_jobs):
        title = job.get("title") or ""
        if not is_data_job(title):
            continue

        city, country = parse_location(job.get("location"))

        row = build_standard_row(
            job_id=job.get("slug") or f"arbeitnow_{idx}",
            title=title,
            company=job.get("company_name"),
            industry=", ".join(job.get("tags") or []),
            city=city,
            country=country,
            raw_desc=job.get("description"),
            min_sal=None,
            max_sal=None,
            emp_hint=" ".join(job.get("job_types") or []),
            posting_date=job.get("created_at"),
            platform="Arbeitnow",
            job_url=job.get("url"),
        )
        rows.append(row)

    df_a = pd.DataFrame(rows, columns=TARGET_COLUMNS)
    df_a.to_excel("jobs_teammate_A_arbeitnow.xlsx", index=False, engine="openpyxl")
    print(f"Teammate A saved {len(df_a)} rows to jobs_teammate_A_arbeitnow.xlsx")


