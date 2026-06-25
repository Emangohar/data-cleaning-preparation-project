# Data Cleaning & Preparation Project

**Data Analytics Internship - Project 1**

Python-based data cleaning pipeline for an e-commerce order dataset.

## Files

| File | Description |
|------|-------------|
| `Dataset for Data Analytics.xlsx` | Raw input dataset |
| `data_cleaning.py` | Main cleaning script |
| `cleaned_dataset.xlsx` | Cleaned output (generated) |
| `PROJECT_REPORT.md` | Full project report |
| `requirements.txt` | Python dependencies |

## Setup

```bash
pip install -r requirements.txt
```

## Run

```bash
python data_cleaning.py
```

## What the script does

1. Loads the Excel dataset
2. Analyzes structure and data types
3. Handles missing values (CouponCode)
4. Removes duplicate records
5. Standardizes dates, numbers, and text
6. Standardizes column values
7. Validates all entries
8. Verifies zero duplicate IDs and zero bad dates
9. Saves `cleaned_dataset.xlsx`
