"""
Data Analytics Internship Project 1: Data Cleaning & Preparation
================================================================
Description: Loads a raw e-commerce order dataset, performs data cleaning
             and validation, and exports a cleaned dataset for analysis.

Libraries: Pandas, NumPy, OpenPyXL
"""

import re
import sys
from datetime import datetime

import numpy as np
import pandas as pd

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------
INPUT_FILE = "Dataset for Data Analytics.xlsx"
OUTPUT_FILE = "cleaned_dataset.xlsx"
REFERENCE_DATE = pd.Timestamp("2025-06-19")

VALID_PRODUCTS = {"Chair", "Desk", "Laptop", "Monitor", "Phone", "Printer", "Tablet"}
VALID_PAYMENT_METHODS = {"Cash", "Credit Card", "Debit Card", "Gift Card", "Online"}
VALID_ORDER_STATUSES = {"Cancelled", "Delivered", "Pending", "Returned", "Shipped"}
VALID_REFERRAL_SOURCES = {"Email", "Facebook", "Google", "Instagram", "Referral"}
VALID_COUPON_CODES = {"FREESHIP", "SAVE10", "WINTER15", "No Coupon"}

ORDER_ID_PATTERN = re.compile(r"^ORD\d+$")
CUSTOMER_ID_PATTERN = re.compile(r"^C\d+$")
TRACKING_NUMBER_PATTERN = re.compile(r"^TRK\d+$")
DATE_STRING_PATTERN = re.compile(r"^\d{4}-\d{2}-\d{2}$")


def print_section(title: str) -> None:
    """Print a formatted section header."""
    print("\n" + "=" * 70)
    print(f"  {title}")
    print("=" * 70)


def load_dataset(file_path: str) -> pd.DataFrame:
    """Task 1: Load the Excel dataset using Pandas."""
    print_section("TASK 1: Loading Dataset")
    df = pd.read_excel(file_path, engine="openpyxl")
    print(f"Dataset loaded from '{file_path}'")
    print(f"Shape: {df.shape[0]} rows x {df.shape[1]} columns")
    return df


def analyze_structure(df: pd.DataFrame) -> None:
    """Task 2: Analyze dataset structure and data types."""
    print_section("TASK 2: Dataset Structure & Data Types")

    print("\nColumn Names:")
    for i, col in enumerate(df.columns, start=1):
        print(f"  {i:2d}. {col}")

    print("\nData Types:")
    print(df.dtypes.to_string())

    print("\nFirst 5 Rows:")
    print(df.head().to_string(index=False))

    print("\nBasic Statistical Summary:")
    print(df.describe().to_string())


def handle_missing_values(df: pd.DataFrame) -> tuple[pd.DataFrame, dict]:
    """Task 3: Identify and handle missing/null values."""
    print_section("TASK 3: Missing / Null Value Handling")

    missing_before = df.isnull().sum()
    missing_report = {"before": missing_before.to_dict(), "actions": []}

    print("\nMissing Values (Before Cleaning):")
    for col, count in missing_before.items():
        pct = (count / len(df)) * 100
        print(f"  {col}: {count} ({pct:.2f}%)")

    df_clean = df.copy()

    coupon_missing = df_clean["CouponCode"].isnull().sum()
    if coupon_missing > 0:
        df_clean["CouponCode"] = df_clean["CouponCode"].fillna("No Coupon")
        missing_report["actions"].append(
            f"Filled {coupon_missing} missing CouponCode values with 'No Coupon'"
        )
        print(f"\nAction: Filled {coupon_missing} missing CouponCode values with 'No Coupon'")

    for col in df_clean.select_dtypes(include="object").columns:
        empty_mask = df_clean[col].astype(str).str.strip() == ""
        empty_count = empty_mask.sum()
        if empty_count > 0 and col == "CouponCode":
            df_clean.loc[empty_mask, col] = "No Coupon"
            missing_report["actions"].append(
                f"Replaced {empty_count} empty strings in '{col}'"
            )

    missing_after = df_clean.isnull().sum()
    missing_report["after"] = missing_after.to_dict()

    print("\nMissing Values (After Cleaning):")
    if missing_after.sum() == 0:
        print("  No missing values remain.")
    else:
        print(missing_after[missing_after > 0].to_string())

    return df_clean, missing_report


def remove_duplicates(df: pd.DataFrame) -> tuple[pd.DataFrame, dict]:
    """Task 4: Detect and remove duplicate records."""
    print_section("TASK 4: Duplicate Detection & Removal")

    full_duplicates = df.duplicated().sum()
    order_id_duplicates = df["OrderID"].duplicated().sum()
    tracking_duplicates = df["TrackingNumber"].duplicated().sum()

    dup_report = {
        "full_row_duplicates": int(full_duplicates),
        "order_id_duplicates": int(order_id_duplicates),
        "tracking_duplicates": int(tracking_duplicates),
    }

    print(f"Full row duplicates: {full_duplicates}")
    print(f"Duplicate OrderID values: {order_id_duplicates}")
    print(f"Duplicate TrackingNumber values: {tracking_duplicates}")

    rows_before = len(df)
    df_clean = df.drop_duplicates(subset=["OrderID"], keep="first")
    dup_report["rows_removed"] = rows_before - len(df_clean)

    if dup_report["rows_removed"] > 0:
        print(f"\nRemoved {dup_report['rows_removed']} duplicate record(s)")
    else:
        print("\nNo duplicate records required removal.")

    return df_clean, dup_report


def standardize_formats(df: pd.DataFrame) -> tuple[pd.DataFrame, dict]:
    """Task 5: Correct inconsistent date, number, and text formats."""
    print_section("TASK 5: Format Standardization")

    df_clean = df.copy()
    format_report = {"date_corrections": 0, "number_corrections": 0, "text_corrections": 0}

    print("\n[Dates] Converting to YYYY-MM-DD...")
    df_clean["Date"] = pd.to_datetime(df_clean["Date"], errors="coerce")
    invalid_dates = df_clean["Date"].isnull().sum()
    format_report["date_corrections"] = int(invalid_dates)
    df_clean["Date"] = df_clean["Date"].dt.strftime("%Y-%m-%d")

    print("[Numbers] Ensuring correct numeric types...")
    for col in ["Quantity", "UnitPrice", "ItemsInCart", "TotalPrice"]:
        df_clean[col] = pd.to_numeric(df_clean[col], errors="coerce")

    for col in ["UnitPrice", "TotalPrice"]:
        before = df_clean[col].copy()
        df_clean[col] = df_clean[col].round(2)
        format_report["number_corrections"] += int((before != df_clean[col]).sum())

    df_clean["Quantity"] = df_clean["Quantity"].astype(int)
    df_clean["ItemsInCart"] = df_clean["ItemsInCart"].astype(int)

    print("[Text] Cleaning text fields...")
    text_columns = [
        "OrderID", "CustomerID", "Product", "ShippingAddress",
        "PaymentMethod", "OrderStatus", "TrackingNumber",
        "CouponCode", "ReferralSource",
    ]
    for col in text_columns:
        before = df_clean[col].astype(str)
        df_clean[col] = (
            df_clean[col].astype(str).str.strip().str.replace(r"\s+", " ", regex=True)
        )
        format_report["text_corrections"] += int((before != df_clean[col]).sum())

    return df_clean, format_report


def standardize_column_values(df: pd.DataFrame) -> tuple[pd.DataFrame, dict]:
    """Task 6: Standardize column values and remove extra spaces."""
    print_section("TASK 6: Column Value Standardization")

    df_clean = df.copy()
    value_report = {"standardizations": []}

    mappings = {
        "Product": {p.lower(): p for p in VALID_PRODUCTS},
        "PaymentMethod": {p.lower(): p for p in VALID_PAYMENT_METHODS},
        "OrderStatus": {s.lower(): s for s in VALID_ORDER_STATUSES},
        "ReferralSource": {r.lower(): r for r in VALID_REFERRAL_SOURCES},
        "CouponCode": {c.lower(): c for c in VALID_COUPON_CODES},
    }

    for col, mapping in mappings.items():
        original = df_clean[col].copy()
        df_clean[col] = df_clean[col].apply(
            lambda x: mapping.get(x.strip().lower(), x.strip()) if isinstance(x, str) else x
        )
        changed = (original != df_clean[col]).sum()
        if changed:
            value_report["standardizations"].append(f"{col}: {changed} values standardized")

    original_address = df_clean["ShippingAddress"].copy()
    df_clean["ShippingAddress"] = (
        df_clean["ShippingAddress"].str.strip().str.replace(r"\s+", " ", regex=True)
    )
    changed = (original_address != df_clean["ShippingAddress"]).sum()
    if changed:
        value_report["standardizations"].append(f"ShippingAddress: {changed} values cleaned")

    if value_report["standardizations"]:
        print("\nStandardizations applied:")
        for item in value_report["standardizations"]:
            print(f"  - {item}")
    else:
        print("\nAll column values were already standardized.")

    return df_clean, value_report


def validate_entries(df: pd.DataFrame) -> dict:
    """Task 7: Check for invalid or incorrect entries."""
    print_section("TASK 7: Invalid Entry Detection")

    validation_report = {
        "invalid_order_ids": df[~df["OrderID"].str.match(ORDER_ID_PATTERN, na=False)]["OrderID"].tolist(),
        "invalid_customer_ids": df[~df["CustomerID"].str.match(CUSTOMER_ID_PATTERN, na=False)]["CustomerID"].tolist(),
        "invalid_tracking_numbers": df[~df["TrackingNumber"].str.match(TRACKING_NUMBER_PATTERN, na=False)]["TrackingNumber"].tolist(),
        "invalid_products": df[~df["Product"].isin(VALID_PRODUCTS)]["Product"].unique().tolist(),
        "invalid_payment_methods": df[~df["PaymentMethod"].isin(VALID_PAYMENT_METHODS)]["PaymentMethod"].unique().tolist(),
        "invalid_order_statuses": df[~df["OrderStatus"].isin(VALID_ORDER_STATUSES)]["OrderStatus"].unique().tolist(),
        "invalid_referral_sources": df[~df["ReferralSource"].isin(VALID_REFERRAL_SOURCES)]["ReferralSource"].unique().tolist(),
        "invalid_coupon_codes": df[~df["CouponCode"].isin(VALID_COUPON_CODES)]["CouponCode"].unique().tolist(),
        "invalid_quantities": int((df["Quantity"] <= 0).sum()),
        "invalid_unit_prices": int((df["UnitPrice"] <= 0).sum()),
        "invalid_items_in_cart": int((df["ItemsInCart"] < 0).sum()),
        "price_calculation_mismatches": int((abs(df["TotalPrice"] - (df["Quantity"] * df["UnitPrice"]).round(2)) > 0.01).sum()),
        "invalid_date_formats": int((~df["Date"].str.match(DATE_STRING_PATTERN, na=False)).sum()),
        "future_dates": int((pd.to_datetime(df["Date"], errors="coerce") > REFERENCE_DATE).sum()),
    }

    print(f"Invalid OrderID format: {len(validation_report['invalid_order_ids'])}")
    print(f"Invalid CustomerID format: {len(validation_report['invalid_customer_ids'])}")
    print(f"Invalid TrackingNumber format: {len(validation_report['invalid_tracking_numbers'])}")
    print(f"Invalid Product values: {len(validation_report['invalid_products'])}")
    print(f"Invalid PaymentMethod values: {len(validation_report['invalid_payment_methods'])}")
    print(f"Invalid OrderStatus values: {len(validation_report['invalid_order_statuses'])}")
    print(f"Invalid ReferralSource values: {len(validation_report['invalid_referral_sources'])}")
    print(f"Invalid CouponCode values: {len(validation_report['invalid_coupon_codes'])}")
    print(f"Invalid Quantity (<= 0): {validation_report['invalid_quantities']}")
    print(f"Invalid UnitPrice (<= 0): {validation_report['invalid_unit_prices']}")
    print(f"TotalPrice mismatches: {validation_report['price_calculation_mismatches']}")
    print(f"Incorrectly formatted dates: {validation_report['invalid_date_formats']}")
    print(f"Future dates (after {REFERENCE_DATE.date()}): {validation_report['future_dates']}")

    return validation_report


def verify_cleaned_data(df: pd.DataFrame) -> bool:
    """Task 8: Verify zero duplicate IDs and zero incorrectly formatted dates."""
    print_section("TASK 8: Final Verification")

    checks_passed = True
    checks = [
        ("Zero duplicate OrderID values", df["OrderID"].duplicated().sum() == 0),
        ("Zero incorrectly formatted dates", (~df["Date"].str.match(DATE_STRING_PATTERN, na=False)).sum() == 0),
        ("Zero missing/null values", df.isnull().sum().sum() == 0),
        ("Zero duplicate rows", df.duplicated().sum() == 0),
        ("Zero duplicate TrackingNumber values", df["TrackingNumber"].duplicated().sum() == 0),
    ]

    for label, passed in checks:
        status = "PASS" if passed else "FAIL"
        print(f"  [{status}] {label}")
        if not passed:
            checks_passed = False

    if checks_passed:
        print("\nAll verification checks PASSED!")
    else:
        print("\nSome verification checks FAILED.")

    return checks_passed


def save_cleaned_dataset(df: pd.DataFrame, file_path: str) -> None:
    """Task 9: Save the cleaned dataset as an Excel file."""
    print_section("TASK 9: Saving Cleaned Dataset")
    df.to_excel(file_path, index=False, engine="openpyxl")
    print(f"Cleaned dataset saved to '{file_path}'")
    print(f"Final shape: {df.shape[0]} rows x {df.shape[1]} columns")


def main() -> None:
    """Run the complete data cleaning pipeline."""
    print("\n" + "#" * 70)
    print("#  DATA CLEANING & PREPARATION PIPELINE")
    print("#  Data Analytics Internship Project 1")
    print(f"#  Run Date: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print("#" * 70)

    df_original = load_dataset(INPUT_FILE)
    analyze_structure(df_original)

    df, missing_report = handle_missing_values(df_original)
    df, dup_report = remove_duplicates(df)
    df, format_report = standardize_formats(df)
    df, value_report = standardize_column_values(df)
    validation_report = validate_entries(df)
    all_checks_passed = verify_cleaned_data(df)
    save_cleaned_dataset(df, OUTPUT_FILE)

    print_section("PIPELINE COMPLETE")
    if all_checks_passed:
        print("Status: SUCCESS - Dataset is clean and ready for analysis.")
    else:
        print("Status: COMPLETED WITH WARNINGS.")
        sys.exit(1)


if __name__ == "__main__":
    main()
