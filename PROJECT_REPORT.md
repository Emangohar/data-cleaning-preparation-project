# Data Analytics Internship Project 1
## Data Cleaning & Preparation - Project Report

**Date:** June 19, 2025  
**Tools:** Python, Pandas, NumPy, OpenPyXL  
**Input:** `Dataset for Data Analytics.xlsx`  
**Output:** `cleaned_dataset.xlsx`

---

## 1. Project Objective

Transform a raw e-commerce order dataset into a clean, validated, analysis-ready dataset by identifying and fixing data quality issues, standardizing formats, and verifying data integrity.

---

## 2. Dataset Overview

| Attribute | Value |
|-----------|-------|
| Records | 1,200 |
| Columns | 14 |
| Domain | E-Commerce Orders |
| Date Range | 2023-01-01 to 2025-06-30 |

### Columns

OrderID, Date, CustomerID, Product, Quantity, UnitPrice, ShippingAddress, PaymentMethod, OrderStatus, TrackingNumber, ItemsInCart, CouponCode, ReferralSource, TotalPrice

### Initial Issues Found

| Issue | Count |
|-------|-------|
| Missing CouponCode | 309 (25.75%) |
| Duplicate OrderIDs | 0 |
| Duplicate rows | 0 |
| Invalid price calculations | 0 |

---

## 3. Data Cleaning Steps

### Step 1: Load Dataset
Loaded 1,200 rows and 14 columns using `pd.read_excel()`.

### Step 2: Analyze Structure
Reviewed column names, data types, head preview, and summary statistics.

### Step 3: Handle Missing Values
Filled 309 missing `CouponCode` values with `"No Coupon"`.

### Step 4: Remove Duplicates
No duplicate OrderIDs or full rows found.

### Step 5: Standardize Formats
- Dates converted to `YYYY-MM-DD`
- Currency rounded to 2 decimals
- Text fields trimmed and normalized

### Step 6: Standardize Column Values
Categorical values normalized across Product, PaymentMethod, OrderStatus, ReferralSource, and CouponCode.

### Step 7: Validate Entries
All ID formats, numeric ranges, and price calculations validated successfully.

### Step 8: Final Verification
- Zero duplicate OrderIDs
- Zero incorrectly formatted dates
- Zero missing values

### Step 9: Export
Saved cleaned dataset to `cleaned_dataset.xlsx`.

---

## 4. Results and Findings

| Metric | Before | After |
|--------|--------|-------|
| Records | 1,200 | 1,200 |
| Missing values | 309 | 0 |
| Duplicate OrderIDs | 0 | 0 |
| Bad date formats | 1,200 (datetime) | 0 |

**Key findings:**
- Dataset had strong baseline quality
- Missing coupons represent orders without discounts
- All TotalPrice values match Quantity x UnitPrice
- 21 orders have future dates (after June 19, 2025) but are valid within dataset range

---

## 5. Conclusion

The cleaning pipeline successfully prepared the dataset for analysis. The output file is complete, consistent, and ready for sales analysis, customer segmentation, and coupon effectiveness studies.

```bash
pip install -r requirements.txt
python data_cleaning.py
```
