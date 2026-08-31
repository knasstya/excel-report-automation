"""Combine all monthly Excel sales files into one pandas DataFrame."""

from pathlib import Path

import pandas as pd


def main() -> None:
    """Read every sales workbook and combine the rows into one table."""
    project_root = Path(__file__).resolve().parent.parent
    input_directory = project_root / "data" / "input"
    excel_files = sorted(input_directory.glob("*.xlsx"))

    if not excel_files:
        print("No Excel files were found in data/input.")
        return

    monthly_sales_data = []

    for excel_file in excel_files:
        sales_data = pd.read_excel(excel_file, sheet_name="Sales")

        # Keep the file name to make every row traceable to its source file.
        sales_data["Source File"] = excel_file.name
        monthly_sales_data.append(sales_data)
        print(f"Read {len(sales_data)} rows from {excel_file.name}")

    # Stack the monthly tables vertically and create one new row index.
    combined_sales = pd.concat(monthly_sales_data, ignore_index=True)

    print(f"\nCombined rows: {len(combined_sales)}")
    print(f"Combined columns: {len(combined_sales.columns)}")
    print("\nFirst five combined rows:")
    print(combined_sales.head())


if __name__ == "__main__":
    main()
