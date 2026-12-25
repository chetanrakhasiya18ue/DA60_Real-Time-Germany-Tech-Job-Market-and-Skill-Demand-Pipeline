# SkillRadar: which skills do data jobs ask for?

Exploratory data analysis (EDA) of online job ads, mainly from Germany. Data Analytics course project, Team DSC_60.

We combined four job ad files collected by the team, cleaned them, and studied which skills employers ask for by role, seniority and location.

![Most requested skills](images/07_top_skills.png)

## Main findings

Based on 585 data-role ads out of 3,966 ads after cleaning.

- Python appears in 56% of data ads and SQL in 46% (343 ads with full text).
- Skills depend on the role. Analysts need SQL first, data engineers need cloud tools, and AI engineers need LLM skills.
- Junior or graduate titles make up 4% of data ads. Senior titles make up 38%.
- About half (51%) of data ads in Germany are written in English.
- Only 21 data ads give a usable salary, which is too few to compare roles.

![Skills by role](images/08_skills_by_role.png)

## What is in this repository

| Path | Content |
|---|---|
| [`reports/`](reports) | Full project report (Word and PDF) |
| [`notebooks/SkillRadar_EDA.ipynb`](notebooks/SkillRadar_EDA.ipynb) | All code, charts and explanations |
| [`data/processed/skillradar_clean.csv`](data/processed/skillradar_clean.csv) | Cleaned dataset |
| [`data/raw/README.md`](data/raw/README.md) | List of the raw files, which are not published |
| [`docs/DATA_DICTIONARY.md`](docs/DATA_DICTIONARY.md) | Meaning of every column |
| [`images/`](images) | The 12 charts |

## How to run

The notebook was last run with Python 3.13. You need the raw files listed in [`data/raw/README.md`](data/raw/README.md).

```bash
pip install -r requirements.txt
jupyter notebook notebooks/SkillRadar_EDA.ipynb
```

Then choose **Run All**.

## Limitations

The ads come from a few sites and the team's own search terms, so they do not represent the whole job market. Roles, seniority and skills come from keyword rules and contain some errors. The [report](reports) explains these limits in full.
