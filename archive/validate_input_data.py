"""Validate the structure of Excel files before combining sales data."""

from pathlib import Path

import pandas as pd


REQUIRED_COLUMNS = {
    "Date",
    "Order ID",
    "Region",
    "Product",
    "Category",
    "Quantity",
    "Unit Price",
    "Salesperson",
}


def validate_file(excel_file: Path) -> list[str]:
    """Return a list of validation errors found in one Excel workbook."""
    errors = []

    try:
        sales_data = pd.read_excel(excel_file, sheet_name="Sales")
    except ValueError:
        return ["The required worksheet 'Sales' was not found."]

    actual_columns = set(sales_data.columns)
    missing_columns = REQUIRED_COLUMNS - actual_columns

    if missing_columns:
        missing_names = ", ".join(sorted(missing_columns))
        errors.append(f"Missing required columns: {missing_names}.")
        return errors

    if sales_data.empty:
        errors.append("The Sales worksheet contains no data rows.")

    for column_name in ["Quantity", "Unit Price"]:
        if sales_data[column_name].isna().any():
            errors.append(f"Column '{column_name}' contains missing values.")

    return errors


def main() -> None:
    """Validate every Excel source file and report the results."""
    project_root = Path(__file__).resolve().parent.parent
    input_directory = project_root / "data" / "input"
    excel_files = sorted(input_directory.glob("*.xlsx"))

    if not excel_files:
        print("No Excel files were found in data/input.")
        return

    has_errors = False

    for excel_file in excel_files:
        errors = validate_file(excel_file)

        if errors:
            has_errors = True
            print(f"FAIL: {excel_file.name}")
            for error in errors:
                print(f"  - {error}")
        else:
            print(f"PASS: {excel_file.name}")

    if has_errors:
        print("\nValidation failed. Fix the listed problems before processing files.")
    else:
        print("\nValidation passed. All files are ready for processing.")


if __name__ == "__main__":
    main()
