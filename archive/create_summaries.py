"""Create sales summaries by product category and region."""

from pathlib import Path

import pandas as pd


def load_combined_sales(input_directory: Path) -> pd.DataFrame:
    """Read every source workbook and return one combined sales DataFrame."""
    excel_files = sorted(input_directory.glob("*.xlsx"))

    if not excel_files:
        raise FileNotFoundError("No Excel files were found in data/input.")

    monthly_sales_data = []

    for excel_file in excel_files:
        sales_data = pd.read_excel(excel_file, sheet_name="Sales")
        sales_data["Source File"] = excel_file.name
        monthly_sales_data.append(sales_data)

    combined_sales = pd.concat(monthly_sales_data, ignore_index=True)
    combined_sales["Revenue"] = (
        combined_sales["Quantity"] * combined_sales["Unit Price"]
    )

    return combined_sales


def create_summary(sales_data: pd.DataFrame, group_column: str) -> pd.DataFrame:
    """Aggregate order count, units sold, and revenue for one grouping column."""
    summary = sales_data.groupby(group_column, as_index=False).agg(
        Orders=("Order ID", "nunique"),
        Units_Sold=("Quantity", "sum"),
        Revenue=("Revenue", "sum"),
    )

    return summary.sort_values(by="Revenue", ascending=False)


def main() -> None:
    """Print sales summaries by category and by region."""
    project_root = Path(__file__).resolve().parent.parent
    input_directory = project_root / "data" / "input"

    combined_sales = load_combined_sales(input_directory)
    category_summary = create_summary(combined_sales, "Category")
    region_summary = create_summary(combined_sales, "Region")

    print("Sales summary by category:")
    print(category_summary.to_string(index=False))
    print("\nSales summary by region:")
    print(region_summary.to_string(index=False))


if __name__ == "__main__":
    main()
