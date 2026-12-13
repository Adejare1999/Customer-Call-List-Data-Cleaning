# ============================================================
# CUSTOMER CALL LIST - DATA CLEANING PROJECT
# Data Analyst Portfolio Project
# ============================================================

# PROJECT OBJECTIVES
# 1. Load customer data from Excel.
# 2. Inspect the dataset and identify data-quality issues.
# 3. Remove duplicate customer records.
# 4. Clean customer names.
# 5. Standardize phone numbers.
# 6. Standardize customer status columns.
# 7. Split addresses into separate columns.
# 8. Handle missing and inconsistent values.
# 9. Remove customers who requested not to be contacted.
# 10. Remove records without phone numbers.
# 11. Export the cleaned dataset and quality report.


# ============================================================
# 1. IMPORT LIBRARIES
# ============================================================

import pandas as pd
import numpy as np

from pathlib import Path


# ============================================================
# 2. PROJECT SETTINGS
# ============================================================

INPUT_FILE = (
    Path.home()
    / "Downloads"
    / "Customer Call List (1).xlsx"
)

OUTPUT_FOLDER = (
    Path.cwd()
    / "Customer_Data_Cleaning_Project"
)

OUTPUT_FOLDER.mkdir(
    parents=True,
    exist_ok=True
)

CLEANED_CSV = (
    OUTPUT_FOLDER
    / "Customer_Call_List_Cleaned.csv"
)

CLEANED_EXCEL = (
    OUTPUT_FOLDER
    / "Customer_Call_List_Cleaned.xlsx"
)

QUALITY_REPORT = (
    OUTPUT_FOLDER
    / "Data_Quality_Report.csv"
)


# ============================================================
# 3. LOAD THE DATASET
# ============================================================

df = pd.read_excel(INPUT_FILE)

print("CUSTOMER DATASET LOADED SUCCESSFULLY")
print("=" * 60)

print("Original number of rows:", len(df))

print("Original number of columns:", len(df.columns))

print("\nFIRST FIVE RECORDS")

display(df.head())


# ============================================================
# 4. INITIAL DATA INSPECTION
# ============================================================

print("\nDATASET INFORMATION")
print("=" * 60)

df.info()

print("\nSTATISTICAL SUMMARY")

display(df.describe(include="all"))

print("\nMISSING VALUES")

display(df.isnull().sum())

print("\nDUPLICATE RECORDS")

print(df.duplicated().sum())


# ============================================================
# 5. CREATE A COPY OF THE ORIGINAL DATA
# ============================================================

# Keep the original dataset unchanged.
# All cleaning operations will be performed on this copy.

df = df.copy()

original_rows = len(df)


# ============================================================
# 6. STANDARDIZE COLUMN NAMES
# ============================================================

df.columns = (
    df.columns
    .str.strip()
)

print("\nCOLUMN NAMES STANDARDIZED")

print(df.columns.tolist())


# ============================================================
# 7. REMOVE DUPLICATE RECORDS
# ============================================================

duplicates_before = df.duplicated().sum()

df = df.drop_duplicates().copy()

duplicates_removed = duplicates_before

print("\nDUPLICATE RECORDS REMOVED")
print("-" * 60)

print("Duplicates removed:", duplicates_removed)

print("Remaining records:", len(df))


# ============================================================
# 8. REMOVE UNNECESSARY COLUMNS
# ============================================================

if "Not_Useful_Column" in df.columns:

    df = df.drop(
        columns=["Not_Useful_Column"]
    )

print("\nUNNECESSARY COLUMNS REMOVED")

print(df.columns.tolist())


# ============================================================
# 9. CLEAN CUSTOMER NAMES
# ============================================================

# Remove unwanted characters from surnames.
# Examples:
# /White       -> White
# ...Potter    -> Potter
# Flenderson_  -> Flenderson

df["First_Name"] = (
    df["First_Name"]
    .astype("string")
    .str.strip()
)

df["Last_Name"] = (
    df["Last_Name"]
    .astype("string")
    .str.strip()
    .str.strip("./_ ")
)

print("\nCUSTOMER NAMES CLEANED")

display(
    df[["First_Name", "Last_Name"]].head(10)
)


# ============================================================
# 10. CLEAN PHONE NUMBERS
# ============================================================

# Convert phone numbers to string values.
# Remove all characters except digits.

df["Phone_Number"] = (
    df["Phone_Number"]
    .astype("string")
    .str.replace(
        r"\D",
        "",
        regex=True
    )
)

# Standardize 10-digit numbers into this format:
# 123-456-7890

valid_phone = df["Phone_Number"].str.fullmatch(
    r"\d{10}",
    na=False
)

df.loc[valid_phone, "Phone_Number"] = (
    df.loc[valid_phone, "Phone_Number"]
    .str.replace(
        r"(\d{3})(\d{3})(\d{4})",
        r"\1-\2-\3",
        regex=True
    )
)

print("\nPHONE NUMBERS STANDARDIZED")

display(
    df[["CustomerID", "Phone_Number"]].head(10)
)


# ============================================================
# 11. STANDARDIZE CUSTOMER STATUS COLUMNS
# ============================================================

# Convert Yes, Y, No and N into consistent values.

status_mapping = {
    "YES": "Y",
    "Y": "Y",
    "NO": "N",
    "N": "N"
}

status_columns = [
    "Paying Customer",
    "Do_Not_Contact"
]

for column in status_columns:

    df[column] = (
        df[column]
        .astype("string")
        .str.strip()
        .str.upper()
        .map(status_mapping)
    )

print("\nCUSTOMER STATUS COLUMNS STANDARDIZED")

display(
    df[status_columns].head(10)
)


# ============================================================
# 12. CLEAN MISSING VALUES
# ============================================================

# Convert common missing-value labels into actual missing values.

df = df.replace(
    r"(?i)^\s*(n/a|na|none|null)\s*$",
    np.nan,
    regex=True
)

# Remove unnecessary spaces from address
df["Address"] = (
    df["Address"]
    .astype("string")
    .str.strip()
)

print("\nMISSING VALUES AFTER STANDARDIZATION")

display(df.isnull().sum())


# ============================================================
# 13. SPLIT ADDRESS INTO SEPARATE COLUMNS
# ============================================================

# Separate the address into:
# Street_Address
# State
# Zip_code

address_parts = df["Address"].str.split(
    ",",
    n=2,
    expand=True
)

# Ensure three columns exist even when an address
# contains fewer than two commas.

for position in range(3):

    if position not in address_parts.columns:

        address_parts[position] = pd.NA

df["Street_Address"] = (
    address_parts[0].str.strip()
)

df["State"] = (
    address_parts[1].str.strip()
)

df["Zip_code"] = (
    address_parts[2].str.strip()
)

# Standardize blank address components
address_columns = [
    "Street_Address",
    "State",
    "Zip_code"
]

df[address_columns] = (
    df[address_columns]
    .replace("", np.nan)
)

print("\nADDRESSES SPLIT SUCCESSFULLY")

display(
    df[
        [
            "Address",
            "Street_Address",
            "State",
            "Zip_code"
        ]
    ].head(10)
)


# ============================================================
# 14. REMOVE CUSTOMERS WHO REQUESTED NO CONTACT
# ============================================================

# Customers marked Y in Do_Not_Contact
# must not be included in the contact list.

opt_out_count = (
    df["Do_Not_Contact"] == "Y"
).sum()

df = df[
    df["Do_Not_Contact"] != "Y"
].copy()

print("\nDO-NOT-CONTACT RECORDS REMOVED")

print("Records removed:", opt_out_count)

print("Remaining records:", len(df))


# ============================================================
# 15. REMOVE RECORDS WITHOUT PHONE NUMBERS
# ============================================================

# Only retain customers with a valid 10-digit phone number.

phone_digits = (
    df["Phone_Number"]
    .astype("string")
    .str.replace(
        r"\D",
        "",
        regex=True
    )
)

valid_phone = phone_digits.str.fullmatch(
    r"\d{10}",
    na=False
)

missing_phone_count = (~valid_phone).sum()

df = df[valid_phone].copy()

print("\nINVALID OR MISSING PHONE NUMBERS REMOVED")

print("Records removed:", missing_phone_count)

print("Remaining records:", len(df))


# ============================================================
# 16. RESET DATASET INDEX
# ============================================================

df = df.reset_index(drop=True)

print("\nDATASET INDEX RESET")

display(df.head())


# ============================================================
# 17. FINAL DATA QUALITY CHECK
# ============================================================

print("\nFINAL DATA QUALITY REPORT")
print("=" * 60)

print("Original records:", original_rows)

print("Final records:", len(df))

print("Records removed:", original_rows - len(df))

print("\nRemaining duplicate records:")

print(df.duplicated().sum())

print("\nRemaining missing values:")

display(df.isnull().sum())

print("\nPhone number format:")

display(df["Phone_Number"].head(10))

print("\nCustomer contact preferences:")

display(
    df["Do_Not_Contact"].value_counts(
        dropna=False
    )
)


# ============================================================
# 18. CREATE DATA QUALITY REPORT
# ============================================================

quality_report = pd.DataFrame({
    "Metric": [
        "Original records",
        "Final records",
        "Total records removed",
        "Duplicate records remaining",
        "Missing phone numbers remaining",
        "Missing customer names",
        "Customers marked Do Not Contact"
    ],

    "Value": [
        original_rows,
        len(df),
        original_rows - len(df),
        df.duplicated().sum(),
        df["Phone_Number"].isna().sum(),
        df["First_Name"].isna().sum()
        + df["Last_Name"].isna().sum(),
        (df["Do_Not_Contact"] == "Y").sum()
    ]
})

print("\nDATA QUALITY SUMMARY")

display(quality_report)


# ============================================================
# 19. EXPORT CLEANED DATASET
# ============================================================

# Save as CSV
df.to_csv(
    CLEANED_CSV,
    index=False
)

# Save as Excel
df.to_excel(
    CLEANED_EXCEL,
    index=False
)

# Save quality report
quality_report.to_csv(
    QUALITY_REPORT,
    index=False
)

print("\nPROJECT FILES EXPORTED SUCCESSFULLY")
print("=" * 60)

print("Cleaned CSV:", CLEANED_CSV)

print("Cleaned Excel:", CLEANED_EXCEL)

print("Quality report:", QUALITY_REPORT)


# ============================================================
# 20. FINAL PROJECT SUMMARY
# ============================================================

print("\nCUSTOMER DATA CLEANING PROJECT COMPLETED")
print("=" * 60)

print("Original records:", original_rows)

print("Final clean records:", len(df))

print(
    "Remaining Do Not Contact customers:",
    (df["Do_Not_Contact"] == "Y").sum()
)

print(
    "Remaining invalid phone numbers:",
    (~df["Phone_Number"].str.fullmatch(
        r"\d{3}-\d{3}-\d{4}",
        na=False
    )).sum()
)

print("\nFinal cleaned dataset:")

display(df)

print("\nAll project files saved in:")

print(OUTPUT_FOLDER)
