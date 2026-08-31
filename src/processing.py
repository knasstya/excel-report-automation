"""Core data-processing functions for the sales report automation project."""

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


def find_input_files(input_directory: Path) -> list[Path]:
    """Return Excel input files in chronological filename order."""
    excel_files = list(input_directory.glob("*.xlsx"))

    def get_file_date(file: Path) -> pd.Timestamp:
        parts = file.stem.split("_")

        if len(parts) >= 3:
            month = parts[-2]
            year = parts[-1]
            return pd.to_datetime(
                f"{month} {year}",
                format="%B %Y",
                errors="coerce",
            )

        return pd.Timestamp.max

    return sorted(excel_files, key=lambda file: (get_file_date(file), file.name))


def read_sales_file(excel_file: Path) -> pd.DataFrame:
    """Read the Sales worksheet from one Excel workbook."""
    return pd.read_excel(excel_file, sheet_name="Sales")


def validate_sales_data(sales_data: pd.DataFrame) -> list[str]:
    """Return validation errors for one sales DataFrame."""
    errors: list[str] = []

    missing_columns = REQUIRED_COLUMNS - set(sales_data.columns)

    if missing_columns:
        missing_names = ", ".join(sorted(missing_columns))
        errors.append(f"Missing required columns: {missing_names}.")
        return errors

    if sales_data.empty:
        errors.append("The Sales worksheet contains no data rows.")
        return errors

    for column_name in ["Quantity", "Unit Price"]:
        numeric_values = pd.to_numeric(sales_data[column_name], errors="coerce")

        if numeric_values.isna().any():
            errors.append(
                f"Column '{column_name}' contains non-numeric or missing values."
            )

        if (numeric_values < 0).any():
            errors.append(f"Column '{column_name}' contains negative values.")

    invalid_dates = pd.to_datetime(
        sales_data["Date"],
        format="%Y-%m-%d",
        errors="coerce",
    ).isna()

    if invalid_dates.any():
        errors.append("Column 'Date' contains invalid or missing dates.")

    return errors


def combine_sales_files(excel_files: list[Path]) -> pd.DataFrame:
    """Read and combine multiple validated sales workbooks."""
    if not excel_files:
        raise ValueError("No Excel input files were provided.")

    monthly_sales_data: list[pd.DataFrame] = []

    for excel_file in excel_files:
        sales_data = read_sales_file(excel_file)
        sales_data["Source File"] = excel_file.name
        monthly_sales_data.append(sales_data)

    combined_sales = pd.concat(monthly_sales_data, ignore_index=True)

    combined_sales["Revenue"] = (
        combined_sales["Quantity"] * combined_sales["Unit Price"]
    )

    return combined_sales


def create_summary(
    sales_data: pd.DataFrame,
    group_column: str,
) -> pd.DataFrame:
    """Create an order, unit, and revenue summary for one grouping column."""
    summary = (
        sales_data.groupby(group_column, as_index=False)
        .agg(
            Orders=("Order ID", "nunique"),
            Units_Sold=("Quantity", "sum"),
            Revenue=("Revenue", "sum"),
        )
        .sort_values(by="Revenue", ascending=False)
    )

    return summary