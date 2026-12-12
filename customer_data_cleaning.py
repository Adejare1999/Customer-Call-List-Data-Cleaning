"""
CUSTOMER CALL LIST — DATA CLEANING PROJECT
A reproducible data-cleaning project for a customer contact dataset.

Expected input:
    data/Customer Call List.xlsx

Run:
    python customer_data_cleaning.py

The source workbook is intentionally not included in this repository.
Do not publish customer personal information to GitHub.
"""

from pathlib import Path
import pandas as pd
import numpy as np


PROJECT_DIR = Path(__file__).resolve().parent
INPUT_FILE = PROJECT_DIR / "data" / "Customer Call List.xlsx"
OUTPUT_DIR = PROJECT_DIR / "outputs"

OUTPUT_CSV = OUTPUT_DIR / "Customer_Call_List_Cleaned.csv"
OUTPUT_EXCEL = OUTPUT_DIR / "Customer_Call_List_Cleaned.xlsx"
QUALITY_REPORT = OUTPUT_DIR / "Data_Quality_Report.csv"

REQUIRED_COLUMNS = [
    "CustomerID",
    "First_Name",
    "Last_Name",
    "Phone_Number",
    "Paying Customer",
    "Do_Not_Contact",
    "Address",
]


def standardize_status(series: pd.Series) -> pd.Series:
    """Normalize common Yes/No values to Y/N; preserve unknowns as missing."""
    mapping = {
        "YES": "Y", "Y": "Y", "TRUE": "Y", "1": "Y",
        "NO": "N", "N": "N", "FALSE": "N", "0": "N",
    }
    cleaned = series.astype("string").str.strip().str.upper()
    return cleaned.map(mapping)


def clean_phone_numbers(series: pd.Series) -> pd.Series:
    """Keep digits only and format valid 10-digit numbers as 123-456-7890."""
    digits = (
        series.astype("string")
        .str.replace(r"\D", "", regex=True)
        .replace("", pd.NA)
    )
    valid = digits.str.fullmatch(r"\d{10}", na=False)
    result = digits.copy()
    result.loc[valid] = digits.loc[valid].str.replace(
        r"(\d{3})(\d{3})(\d{4})", r"\1-\2-\3", regex=True
    )
    return result


def split_address(series: pd.Series) -> pd.DataFrame:
    """Split address text into street, state, and ZIP-code fields."""
    parts = series.astype("string").str.split(",", n=2, expand=True)
    for position in range(3):
        if position not in parts.columns:
            parts[position] = pd.NA

    result = pd.DataFrame(index=series.index)
    result["Street_Address"] = parts[0].astype("string").str.strip()
    result["State"] = parts[1].astype("string").str.strip()
    result["Zip_code"] = parts[2].astype("string").str.strip()
    return result.replace("", pd.NA)


def main() -> None:
    if not INPUT_FILE.exists():
        raise FileNotFoundError(
            f"Input workbook not found: {INPUT_FILE}\n"
            "Place your Excel file in the project's data folder and name it "
            "'Customer Call List.xlsx'."
        )

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    df = pd.read_excel(INPUT_FILE)
    print("CUSTOMER DATASET LOADED")
    print("=" * 60)
    print(f"Original rows: {len(df):,}")
    print(f"Original columns: {len(df.columns):,}")

    # Normalize column labels and validate the expected schema.
    df.columns = df.columns.astype(str).str.strip()
    missing_columns = [col for col in REQUIRED_COLUMNS if col not in df.columns]
    if missing_columns:
        raise ValueError(
            "The workbook is missing required columns: "
            + ", ".join(missing_columns)
        )

    original_rows = len(df)
    original_duplicates = int(df.duplicated().sum())

    print("\nINITIAL DATA QUALITY")
    print("-" * 60)
    print("Missing values by column:")
    print(df.isna().sum().to_string())
    print(f"Duplicate rows: {original_duplicates:,}")

    # Work on a copy; normalize common text representations of missing data.
    df = df.copy()
    df = df.replace(
        r"(?i)^\s*(n/a|na|none|null)\s*$",
        np.nan,
        regex=True,
    )

    # Remove duplicate rows and an optional known-unnecessary column.
    df = df.drop_duplicates().copy()
    if "Not_Useful_Column" in df.columns:
        df = df.drop(columns=["Not_Useful_Column"])

    # Clean names without converting missing values into the text "NAN".
    for column in ["First_Name", "Last_Name"]:
        df[column] = df[column].astype("string").str.strip()
    df["Last_Name"] = df["Last_Name"].str.strip("./_ ")

    # Standardize contact details and status fields.
    df["Phone_Number"] = clean_phone_numbers(df["Phone_Number"])
    for column in ["Paying Customer", "Do_Not_Contact"]:
        df[column] = standardize_status(df[column])

    # Split address while retaining the original Address column.
    address_parts = split_address(df["Address"])
    df[["Street_Address", "State", "Zip_code"]] = address_parts

    # Respect opt-out and unknown contact preferences: only retain explicit N.
    opt_out_or_unknown_count = int((df["Do_Not_Contact"] != "N").sum())
    df = df[df["Do_Not_Contact"] == "N"].copy()

    # Retain only records with a valid 10-digit phone number.
    phone_digits = df["Phone_Number"].astype("string").str.replace(
        r"\D", "", regex=True
    )
    valid_phone = phone_digits.str.fullmatch(r"\d{10}", na=False)
    invalid_phone_count = int((~valid_phone).sum())
    df = df.loc[valid_phone].copy()

    df = df.reset_index(drop=True)

    # Build a concise, reproducible quality report.
    quality_report = pd.DataFrame(
        {
            "Metric": [
                "Original records",
                "Duplicate records in original data",
                "Records removed by duplicate removal",
                "Records removed: opted out or unknown contact status",
                "Records removed: invalid or missing phone",
                "Final records",
                "Duplicate records remaining",
                "Missing phone numbers remaining",
                "Rows with missing first name",
                "Rows with missing last name",
                "Customers marked Do Not Contact in final data",
            ],
            "Value": [
                original_rows,
                original_duplicates,
                original_duplicates,
                opt_out_or_unknown_count,
                invalid_phone_count,
                len(df),
                int(df.duplicated().sum()),
                int(df["Phone_Number"].isna().sum()),
                int(df["First_Name"].isna().sum()),
                int(df["Last_Name"].isna().sum()),
                int((df["Do_Not_Contact"] == "Y").sum()),
            ],
        }
    )

    # Export results.
    df.to_csv(OUTPUT_CSV, index=False)
    df.to_excel(OUTPUT_EXCEL, index=False)
    quality_report.to_csv(QUALITY_REPORT, index=False)

    print("\nCLEANING SUMMARY")
    print("=" * 60)
    print(f"Original records: {original_rows:,}")
    print(f"Final records: {len(df):,}")
    print(f"Total records removed: {original_rows - len(df):,}")
    print(f"Remaining duplicates: {df.duplicated().sum():,}")
    print("\nQuality report:")
    print(quality_report.to_string(index=False))
    print("\nOutput files created:")
    print(f"- {OUTPUT_CSV}")
    print(f"- {OUTPUT_EXCEL}")
    print(f"- {QUALITY_REPORT}")
    print("\nProject completed successfully.")


if __name__ == "__main__":
    main()
