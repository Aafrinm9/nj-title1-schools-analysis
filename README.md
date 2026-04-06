# NJ Title 1 Schools – Grade 5-8 Enrollment Analysis

## Project Overview
Analysis of New Jersey Title 1 schools ranking counties and schools 
by Grade 5-8 student enrollment using 2024-25 NJ DOE data.

## Data Sources
- NJ DOE Directory of Schools
- Federal Title 1 Schools PDF (ed.gov)
- NJ DOE Enrollment Data 2024-25

## Tools Used
- Python (pdfplumber, pandas) — data extraction & merging
- MySQL — data analysis & ranking
- Google Looker Studio — visualization

## How to Run
1. Install dependencies: pip install pandas openpyxl pdfplumber tabulate
2. Place title1_nj.pdf and enrollment_2425.xlsx in root folder
3. Run: python src/extract_merge.py
4. Import output/title1_schools_enrollment.csv into MySQL
5. Run sql/analysis_queries.sql

## Dashboard
[View Looker Studio Dashboard](https://lookerstudio.google.com/reporting/ca2696b1-3526-4068-a711-9d15de045c59)
