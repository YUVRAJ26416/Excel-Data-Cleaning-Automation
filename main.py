
import pandas as pd
import os

INPUT_FILE = "input/sample_data.xlsx"
OUTPUT_FILE = "output/cleaned_data.xlsx"


def clean_excel_data():

    print("\n===== EXCEL DATA CLEANING TOOL =====")

    if not os.path.exists(INPUT_FILE):
        print("Error: Input Excel file not found!")
        return

    os.makedirs("output", exist_ok=True)

    df = pd.read_excel(INPUT_FILE)

    original_rows = len(df)

    print(f"\nOriginal rows: {original_rows}")

    # Clean column names
    df.columns = (
        df.columns
        .str.strip()
        .str.replace(" ", "_")
        .str.lower()
    )

    # Remove completely empty rows
    before_blank = len(df)
    df = df.dropna(how="all")
    blank_removed = before_blank - len(df)

    # Clean text columns
    for column in df.select_dtypes(include="object").columns:
        df[column] = df[column].apply(
            lambda value: value.strip()
            if isinstance(value, str)
            else value
        )

    # Standardize names
    if "name" in df.columns:
        df["name"] = df["name"].apply(
            lambda value: value.title()
            if isinstance(value, str) and value.strip()
            else value
        )

    # Standardize email
    if "email" in df.columns:
        df["email"] = df["email"].apply(
            lambda value: value.lower().strip()
            if isinstance(value, str)
            else value
        )

    # Standardize city
    if "city" in df.columns:
        df["city"] = df["city"].apply(
            lambda value: value.title()
            if isinstance(value, str) and value.strip()
            else value
        )

    # Remove duplicate rows
    before_duplicates = len(df)
    df = df.drop_duplicates()
    duplicates_removed = before_duplicates - len(df)

    # Handle missing values
    missing_before = int(df.isna().sum().sum())

    if "name" in df.columns:
        df["name"] = df["name"].fillna("Unknown")

    if "email" in df.columns:
        df["email"] = df["email"].fillna("Not Provided")

    if "city" in df.columns:
        df["city"] = df["city"].fillna("Unknown")

    if "age" in df.columns:
        median_age = df["age"].median()

        if pd.notna(median_age):
            df["age"] = df["age"].fillna(median_age)

    missing_after = int(df.isna().sum().sum())

    # Create cleaning report
    report = pd.DataFrame({
        "Cleaning Operation": [
            "Original Rows",
            "Empty Rows Removed",
            "Duplicate Rows Removed",
            "Missing Values Before",
            "Missing Values After",
            "Final Rows"
        ],
        "Result": [
            original_rows,
            blank_removed,
            duplicates_removed,
            missing_before,
            missing_after,
            len(df)
        ]
    })

    # Save cleaned data and report
    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:

        df.to_excel(
            writer,
            sheet_name="Cleaned Data",
            index=False
        )

        report.to_excel(
            writer,
            sheet_name="Cleaning Report",
            index=False
        )

    print("\n===== CLEANING COMPLETED =====")
    print(f"Original rows: {original_rows}")
    print(f"Empty rows removed: {blank_removed}")
    print(f"Duplicate rows removed: {duplicates_removed}")
    print(f"Missing values remaining: {missing_after}")
    print(f"Final rows: {len(df)}")

    print(f"\nOutput saved at: {OUTPUT_FILE}")


if __name__ == "__main__":
    clean_excel_data()


from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment

# Open the cleaned Excel file
file_path = "output/cleaned_data.xlsx"
wb = load_workbook(file_path)

# Format both sheets
for ws in wb.worksheets:

    # Header formatting
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(
            start_color="1F4E78",
            end_color="1F4E78",
            fill_type="solid"
        )
        cell.alignment = Alignment(horizontal="center")

    # Adjust column widths
    for column in ws.columns:
        max_length = 0
        column_letter = column[0].column_letter

        for cell in column:
            if cell.value is not None:
                max_length = max(max_length, len(str(cell.value)))

        ws.column_dimensions[column_letter].width = max_length + 4

    # Freeze header and enable filters
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

# Save formatted workbook
wb.save(file_path)

print("Professional Excel formatting completed!")
