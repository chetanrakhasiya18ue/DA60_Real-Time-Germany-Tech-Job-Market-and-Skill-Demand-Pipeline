# Data dictionary: `data/processed/skillradar_clean.csv`

3,966 rows and 20 columns. Each row is one job ad.

| Column | Meaning |
|---|---|
| `file` | Team file the ad came from (A, B, C or D) |
| `platform` | Site or career board where the ad was found |
| `title` | Job title as written in the ad |
| `company` | Employer name as written in the ad |
| `location` | Original location text (91 blank) |
| `city` | Main German city, "Other" or "Several cities"; blank outside Germany |
| `country` | Country worked out from `location`; also "Multiple" or "Remote / not stated" |
| `role` | Role group worked out from the title |
| `is_data_role` | True if the ad is one of the eight data role groups |
| `seniority` | Level worked out from the title |
| `employment_clean` | Standardised employment type |
| `ad_language` | Language the ad is written in |
| `posted` | Date given by the source (UTC); for some rows in file B it is a "last updated" date |
| `n_skills` | Number of the 29 tracked skills found in the ad |
| `skills` | Names of the skills found; blank if none |
| `sal_low`, `sal_high` | Yearly salary range in euros; blank if missing or implausible |
| `sal_mid` | Midpoint of the salary range |
| `desc_len` | Length of the original description in characters |
| `url` | Link to the ad, which may have expired |

**Warning:** do not use `skills` or `n_skills` for file C. Adzuna cuts descriptions at 500 characters, so most skills are missing.
