from pathlib import Path
import re

import pandas as pd

TARGET_COLUMNS = [
    "job_id", "job_title", "job_role", "company_name", "industry",
    "city", "country", "job_description", "skills_found", "experience_level",
    "language_req", "min_salary", "max_salary", "employment_type",
    "posting_date", "source_platform", "job_url",
    "sql", "excel", "power_bi", "tableau", "dbt", "python",
    "machine_learning", "statistics", "spark", "docker", "airflow",
    "aws", "cloud", "german", "english"
]

SKILL_COLUMNS = [
    "sql", "excel", "power_bi", "tableau", "dbt", "python",
    "machine_learning", "statistics", "spark", "docker", "airflow",
    "aws", "cloud"
]
LANGUAGE_COLUMNS = ["german", "english"]
BOOL_COLUMNS = SKILL_COLUMNS + LANGUAGE_COLUMNS

INPUT_FILES = [
    ("Teammate A (Arbeitnow)", "jobs_teammate_A_arbeitnow.xlsx"),
    ("Teammate B (Bundesagentur)", "jobs_teammate_B_ba.xlsx"),
    ("Teammate C (Adzuna)", "jobs_teammate_C_adzuna.xlsx"),
]
OUTPUT_FILE = "master_berlin_germany_data_jobs.xlsx"
FILTER_GERMANY_ONLY = False  # Set True to restrict master dataset strictly to country == "Germany"

GENDER_TAG_PATTERN = re.compile(
    r"\(\s*(?:m/w/d|f/m/d|w/m/d|d/f/m|m/f/d|m/f/x|f/m/x|w/m/x|gn|all\s+genders?)\s*\)",
    flags=re.IGNORECASE,
)
LEGAL_SUFFIX_PATTERN = re.compile(
    r"(?:,|\s)+(?:gmbh\s*&\s*co\.?\s*kg|gmbh|ggmbh|mbh|ag|se|ug(?:\s*\(haftungsbeschränkt\))?|kg|ohg|e\.?\s*v\.?|ltd\.?|inc\.?|plc|b\.?\s*v\.?|s\.?\s*a\.?)\s*$",
    flags=re.IGNORECASE,
)


def coerce_bool_series(series: pd.Series) -> pd.Series:
    if pd.api.types.is_bool_dtype(series):
        return series.fillna(False)
    mapped = (
        series.astype(str)
        .str.strip()
        .str.lower()
        .map({"true": True, "1": True, "1.0": True, "yes": True})
    )
    return mapped.fillna(False).astype(bool)


def standardize_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    for col in TARGET_COLUMNS:
        if col not in df.columns:
            df[col] = False if col in BOOL_COLUMNS else pd.NA

    df = df[TARGET_COLUMNS]

    text_cols = [
        "job_id", "job_title", "job_role", "company_name", "industry",
        "city", "country", "job_description", "skills_found", "experience_level",
        "language_req", "employment_type", "posting_date", "source_platform", "job_url"
    ]
    for col in text_cols:
        df[col] = df[col].fillna("").astype(str).str.strip()

    for col in ("min_salary", "max_salary"):
        df[col] = pd.to_numeric(df[col], errors="coerce").astype("float64")

    for col in BOOL_COLUMNS:
        df[col] = coerce_bool_series(df[col])

    return df


def normalize_title(title: str) -> str:
    t = GENDER_TAG_PATTERN.sub(" ", title or "")
    t = re.sub(r"[^\w\s]", " ", t.lower())
    return re.sub(r"\s+", " ", t).strip()


def normalize_company(company: str) -> str:
    c = LEGAL_SUFFIX_PATTERN.sub(" ", company or "")
    c = re.sub(r"[^\w\s]", " ", c.lower())
    return re.sub(r"\s+", " ", c).strip()


def normalize_city(city: str) -> str:
    c = (city or "").strip().lower()
    if c.startswith("berlin"):
        return "berlin"
    return re.sub(r"\s+", " ", c)


def load_source_files(input_files: list[tuple[str, str]]) -> tuple[pd.DataFrame, dict[str, int]]:
    frames: list[pd.DataFrame] = []
    raw_counts_by_source: dict[str, int] = {}

    for label, filepath in input_files:
        path = Path(filepath)
        if not path.exists():
            print(f"[Warning] Skipping missing input file for {label}: {filepath}")
            continue

        df = pd.read_excel(path)
        if df.empty:
            print(f"[Info] Input file for {label} is empty (0 rows): {filepath}")
            continue

        df_std = standardize_dataframe(df)
        for src, cnt in df_std["source_platform"].value_counts().items():
            raw_counts_by_source[src] = raw_counts_by_source.get(src, 0) + int(cnt)
        frames.append(df_std)

    if not frames:
        raise FileNotFoundError(
            "No non-empty teammate Excel files were found. Run the data collection scripts first."
        )

    return pd.concat(frames, ignore_index=True), raw_counts_by_source


def merge_and_deduplicate(combined: pd.DataFrame) -> pd.DataFrame:
    if combined.empty:
        return combined.copy()

    df = combined.copy()
    if FILTER_GERMANY_ONLY:
        df = df[df["country"].str.lower() == "germany"].copy()

    # Step 1: Drop exact same-platform job_id duplicates first
    non_empty_id = df["job_id"] != ""
    df_with_id = df[non_empty_id].drop_duplicates(subset=["source_platform", "job_id"], keep="first")
    df = pd.concat([df_with_id, df[~non_empty_id]], ignore_index=True)

    # Step 2: Build normalized cross-platform deduplication key
    norm_title = df["job_title"].map(normalize_title)
    norm_company = df["company_name"].map(normalize_company)
    norm_city = df["city"].map(normalize_city)

    # Prevent unrelated anonymous postings (empty company_name) from collapsing together
    fallback_company = norm_company.where(
        norm_company != "",
        other="__anon__:" + df["source_platform"] + ":" + df["job_id"] + ":" + df.index.astype(str),
    )
    df["_dedup_key"] = norm_title + "||" + fallback_company + "||" + norm_city

    # Rank rows so the richest record (longest description, salary present, latest date) comes first
    df["_desc_len"] = df["job_description"].str.len()
    df["_has_salary"] = df["min_salary"].notna() | df["max_salary"].notna()
    df = df.sort_values(
        by=["_desc_len", "_has_salary", "posting_date"],
        ascending=[False, False, False],
        kind="mergesort",
    )

    # Coalesce salaries, industry, and union skill/language flags across duplicate postings
    grouped = df.groupby("_dedup_key", sort=False)
    deduped = grouped.first().reset_index(drop=True)

    if len(deduped) < len(df):
        flag_union = grouped[BOOL_COLUMNS].any().reset_index(drop=True)
        for col in BOOL_COLUMNS:
            deduped[col] = flag_union[col]

        # Fill blank industry from secondary duplicate rows if primary had ""
        industry_fill = (
            df["industry"].replace("", pd.NA).groupby(df["_dedup_key"], sort=False).first().fillna("").values
        )
        deduped["industry"] = industry_fill

        # Recompute skills_found & language_req to stay consistent with merged boolean flags
        deduped["skills_found"] = deduped[SKILL_COLUMNS].apply(
            lambda row: ", ".join(k.replace("_", " ").upper() for k in SKILL_COLUMNS if row[k]),
            axis=1,
        )
        deduped["language_req"] = deduped[LANGUAGE_COLUMNS].apply(
            lambda row: ", ".join(
                lang for col, lang in (("german", "German"), ("english", "English")) if row[col]
            ),
            axis=1,
        )

    deduped = deduped.drop(columns=["_dedup_key", "_desc_len", "_has_salary"], errors="ignore")
    deduped = deduped.sort_values(
        by=["posting_date", "job_role", "job_title"],
        ascending=[False, True, True],
        kind="mergesort",
    ).reset_index(drop=True)

    return deduped[TARGET_COLUMNS]


def build_summaries(
    deduped: pd.DataFrame, raw_counts_by_source: dict[str, int]
) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    role_summary = (
        deduped.groupby("job_role", dropna=False)
        .agg(
            job_count=("job_id", "count"),
            sql_count=("sql", "sum"),
            excel_count=("excel", "sum"),
            power_bi_count=("power_bi", "sum"),
            tableau_count=("tableau", "sum"),
            dbt_count=("dbt", "sum"),
            python_count=("python", "sum"),
            ml_count=("machine_learning", "sum"),
            statistics_count=("statistics", "sum"),
            spark_count=("spark", "sum"),
            docker_count=("docker", "sum"),
            airflow_count=("airflow", "sum"),
            aws_count=("aws", "sum"),
            cloud_count=("cloud", "sum"),
            german_mentions=("german", "sum"),
            english_mentions=("english", "sum"),
            avg_min_salary=("min_salary", "mean"),
            avg_max_salary=("max_salary", "mean"),
        )
        .reset_index()
        .sort_values("job_count", ascending=False)
    )
    role_summary["avg_min_salary"] = role_summary["avg_min_salary"].round(0)
    role_summary["avg_max_salary"] = role_summary["avg_max_salary"].round(0)

    unique_counts = deduped["source_platform"].value_counts().to_dict()
    all_sources = list(dict.fromkeys([*raw_counts_by_source.keys(), *unique_counts.keys()]))
    source_summary = pd.DataFrame({
        "source_platform": all_sources,
        "raw_jobs": [raw_counts_by_source.get(s, 0) for s in all_sources],
        "unique_jobs": [int(unique_counts.get(s, 0)) for s in all_sources],
    })
    source_summary["duplicates_removed"] = (
        source_summary["raw_jobs"] - source_summary["unique_jobs"]
    ).clip(lower=0)
    total_unique = max(len(deduped), 1)
    source_summary["share_pct"] = (source_summary["unique_jobs"] / total_unique * 100).round(1)
    source_summary = source_summary.sort_values("unique_jobs", ascending=False).reset_index(drop=True)

    exp_summary = (
        deduped.groupby(["experience_level", "employment_type"], dropna=False)
        .agg(
            job_count=("job_id", "count"),
            german_mentions=("german", "sum"),
            english_mentions=("english", "sum"),
        )
        .reset_index()
        .sort_values("job_count", ascending=False)
    )

    return role_summary, source_summary, exp_summary


def main() -> None:
    combined, raw_counts_by_source = load_source_files(INPUT_FILES)
    total_before = len(combined)

    deduped = merge_and_deduplicate(combined)
    total_after = len(deduped)
    duplicates_removed = total_before - total_after

    role_summary, source_summary, exp_summary = build_summaries(deduped, raw_counts_by_source)

    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        deduped.to_excel(writer, sheet_name="Master_Deduplicated_Jobs", index=False)
        role_summary.to_excel(writer, sheet_name="Role_Skill_Summary", index=False)
        source_summary.to_excel(writer, sheet_name="Source_Breakdown", index=False)
        exp_summary.to_excel(writer, sheet_name="Experience_Type_Summary", index=False)

    print(
        f"Combined {total_before} rows -> Removed {duplicates_removed} duplicates "
        f"-> Saved {total_after} unique jobs to {OUTPUT_FILE}"
    )


if __name__ == "__main__":
    main()
