# Customer Call List — Data Cleaning Project

A Python data-cleaning project that prepares a customer call list for analysis and responsible contact management.

## Project objectives

- Load customer records from an Excel workbook.
- Inspect missing values and duplicate records.
- Remove duplicate rows and an optional unnecessary column.
- Clean customer names and standardize phone numbers.
- Normalize customer status fields.
- Split the address into street, state, and ZIP-code columns.
- Exclude customers who opted out **and records whose contact preference is unknown**.
- Exclude records without a valid 10-digit phone number.
- Export the cleaned dataset and a data-quality report.

## Tools and libraries

- Python
- pandas
- NumPy
- openpyxl

## Repository structure

```text
customer-call-list-data-cleaning/
├── data/
│   └── README.md
├── outputs/
│   └── .gitkeep
├── customer_data_cleaning.py
├── requirements.txt
├── .gitignore
└── README.md
```

## Setup

1. Install Python 3.10 or later.
2. Clone or download this repository.
3. Open a terminal in the project folder.
4. Create and activate a virtual environment (recommended).

### Windows

```bash
python -m venv .venv
.venv\Scripts\activate
```

### macOS / Linux

```bash
python3 -m venv .venv
source .venv/bin/activate
```

5. Install the dependencies:

```bash
python -m pip install -r requirements.txt
```

## Add the source dataset

Place your Excel workbook in the `data/` folder and name it exactly:

```text
Customer Call List.xlsx
```

The expected columns are:

- `CustomerID`
- `First_Name`
- `Last_Name`
- `Phone_Number`
- `Paying Customer`
- `Do_Not_Contact`
- `Address`

The script checks that these columns exist before processing the workbook.

## Run the project

From the repository root, run:

```bash
python customer_data_cleaning.py
```

The script creates an `outputs/` folder containing:

- `Customer_Call_List_Cleaned.csv`
- `Customer_Call_List_Cleaned.xlsx`
- `Data_Quality_Report.csv`

## Important data-handling note

Customer names, phone numbers, addresses, and contact preferences are personal information. **Do not upload the original workbook or cleaned customer-level output files to a public GitHub repository.** The `.gitignore` file excludes the contents of `data/` and `outputs/` by default. Share only synthetic or properly anonymized sample data if you need to demonstrate the results.

The script retains only rows explicitly marked `N` in `Do_Not_Contact`. Rows marked `Y`, blank, or otherwise unrecognized are excluded so that uncertain contact preferences are not treated as permission to contact.

## Limitations

- Phone validation assumes 10-digit phone numbers. Adapt the validation rule if the source contains international numbers or a different numbering plan.
- Address splitting assumes comma-separated values in the order street, state, ZIP code. Inspect the source format before relying on the split fields.
- The project does not verify whether a phone number is active or belongs to the named customer.
