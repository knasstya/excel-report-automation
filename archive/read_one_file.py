"""Read one Excel sales file and display a small data preview."""

from pathlib import Path

import pandas as pd


def main() -> None:
    """Load the first available sales workbook into a pandas DataFrame."""
    project_root = Path(__file__).resolve().parent.parent
    input_directory = project_root / "data" / "input"
    excel_files = sorted(input_directory.glob("*.xlsx"))

    if not excel_files:
        print("No Excel files were found in data/input.")
        return

    selected_file = excel_files[0]

    # Read the worksheet named Sales into a table-like pandas DataFrame.
    sales_data = pd.read_excel(selected_file, sheet_name="Sales")

    print(f"Reading: {selected_file.name}")
    print(f"Rows: {sales_data.shape[0]}")
    print(f"Columns: {', '.join(sales_data.columns)}")
    print("\nFirst five rows:")
    print(sales_data.head())


if __name__ == "__main__":
    main()
