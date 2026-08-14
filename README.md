# Data Analyst Portfolio — Yash Roy

Five self-contained projects, each built around a different core tool in the
data analyst toolkit: Excel, Power BI, SQL, Tableau, and Python. Every project
has its own dataset, code/formulas, and README with what it demonstrates and
how to reproduce it.

| # | Project | Primary Tool | What it shows |
|---|---|---|---|
| 1 | [Retail Sales Dashboard](./01-Excel-Retail-Sales-Dashboard) | Excel | Formula-driven reporting (SUMIFS/SUMPRODUCT), KPI cards, native charts |
| 2 | [HR Attrition Analysis](./02-PowerBI-HR-Attrition-Analysis) | Power BI | DAX measures, data modeling, attrition-driver storytelling |
| 3 | [E-commerce Sales Analysis](./03-SQL-Ecommerce-Analysis) | SQL | Relational schema design, joins, window functions, RFM-style segmentation |
| 4 | [Airline Delay Dashboard](./04-Tableau-Airline-Delay-Dashboard) | Tableau | Calculated fields, geo mapping, dashboard actions/filters |
| 5 | [Customer Churn Prediction](./05-Python-Customer-Churn-Prediction) | Python | EDA, feature engineering, Logistic Regression + Random Forest, ROC-AUC evaluation |

## How to use this on GitHub

1. Upload this whole folder as a repo (or one repo per project if you'd
   rather they show up separately on your GitHub profile).
2. Add screenshots of the Power BI report and Tableau dashboard once you've
   built them locally (see each project's README) — visuals matter more than
   code for these two on a portfolio page.
3. Link each project from your resume/portfolio site with a one-line result
   (e.g. "Built a churn model with 92% ROC-AUC identifying month-to-month
   contracts as the top churn driver").

## Note on the data

All datasets are **synthetically generated** (see each project's `gen_data.py`)
to keep this portfolio fully self-contained and reproducible without needing
external downloads or API keys. The generation logic bakes in realistic
correlations (e.g. month-to-month contracts and low tenure driving churn) so
the analysis and charts tell a genuine, defensible story — call this out
honestly if asked about it in an interview.
