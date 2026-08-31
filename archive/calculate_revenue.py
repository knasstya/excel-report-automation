"""Calculate sales revenue after combining all monthly Excel files."""

from pathlib import Path

import pandas as pd


def main() -> None:
    """Combine sales files and add a Revenue column to the resulting table."""
    project_root = Path(__file__).resolve().parent.parent
    input_directory = project_root / "data" / "input"
    excel_files = sorted(input_directory.glob("*.xlsx"))

    if not excel_files:
        print("No Excel files were found in data/input.")
        return

    monthly_sales_data = []

    for excel_file in excel_files:
        sales_data = pd.read_excel(excel_file, sheet_name="Sales")
        sales_data["Source File"] = excel_file.name
        monthly_sales_data.append(sales_data)

    combined_sales = pd.concat(monthly_sales_data, ignore_index=True)

    # Revenue is derived from the number of items sold and the price per item.
    combined_sales["Revenue"] = (
        combined_sales["Quantity"] * combined_sales["Unit Price"]
    )

    print("First five rows with calculated revenue:")
    print(combined_sales[["Order ID", "Quantity", "Unit Price", "Revenue"]].head())
    print(f"\nTotal revenue: ${combined_sales['Revenue'].sum():,.2f}")


if __name__ == "__main__":
    main()
