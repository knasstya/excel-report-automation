"""Tests for the sales data processing functions."""

from pathlib import Path

import pandas as pd

from src.export_report import export_report
from src.processing import (
    combine_sales_files,
    create_summary,
    find_input_files,
    validate_sales_data,
)


REQUIRED_DATA = {
    "Date": ["2026-01-15", "2026-01-16"],
    "Order ID": ["1001", "1002"],
    "Region": ["Minsk", "Brest"],
    "Product": ["Laptop", "Chair"],
    "Category": ["Electronics", "Furniture"],
    "Quantity": [2, 3],
    "Unit Price": [500, 100],
    "Salesperson": ["Anna", "Peter"],
}


def make_sales_data() -> pd.DataFrame:
    """Return a small valid sales DataFrame for testing."""
    return pd.DataFrame(REQUIRED_DATA)


def test_validate_valid_data():
    """Valid sales data should produce no validation errors."""
    sales_data = make_sales_data()

    errors = validate_sales_data(sales_data)

    assert errors == []


def test_validate_missing_column():
    """Missing required columns should be reported."""
    sales_data = make_sales_data().drop(columns=["Region"])

    errors = validate_sales_data(sales_data)

    assert "Missing required columns: Region." in errors


def test_validate_invalid_numeric_value():
    """Non-numeric quantities should be reported."""
    sales_data = make_sales_data().astype({"Quantity": object})
    sales_data.loc[0, "Quantity"] = "invalid"

    errors = validate_sales_data(sales_data)

    assert "Column 'Quantity' contains non-numeric or missing values." in errors


def test_validate_negative_value():
    """Negative quantities should be reported."""
    sales_data = make_sales_data()
    sales_data.loc[0, "Quantity"] = -2

    errors = validate_sales_data(sales_data)

    assert "Column 'Quantity' contains negative values." in errors


def test_validate_invalid_date():
    """Invalid dates should be reported."""
    sales_data = make_sales_data()
    sales_data.loc[0, "Date"] = "not-a-date"

    errors = validate_sales_data(sales_data)

    assert "Column 'Date' contains invalid or missing dates." in errors


def test_create_summary():
    """Summary should calculate orders, units, and revenue correctly."""
    sales_data = make_sales_data()

    sales_data["Revenue"] = (
        sales_data["Quantity"] * sales_data["Unit Price"]
    )

    summary = create_summary(sales_data, "Category")

    electronics = summary[summary["Category"] == "Electronics"].iloc[0]

    assert electronics["Orders"] == 1
    assert electronics["Units_Sold"] == 2
    assert electronics["Revenue"] == 1000


def test_combine_sales_files(tmp_path):
    """Combining files should calculate revenue correctly."""
    first_file = tmp_path / "sales_january_2026.xlsx"
    second_file = tmp_path / "sales_february_2026.xlsx"

    first_data = make_sales_data().iloc[[0]]
    second_data = make_sales_data().iloc[[1]]

    first_data.to_excel(first_file, sheet_name="Sales", index=False)
    second_data.to_excel(second_file, sheet_name="Sales", index=False)

    combined = combine_sales_files([first_file, second_file])

    assert len(combined) == 2
    assert combined["Revenue"].tolist() == [1000, 300]
    assert combined["Source File"].tolist() == [
        "sales_january_2026.xlsx",
        "sales_february_2026.xlsx",
    ]

def test_export_report(tmp_path):
    """Export should create the expected Excel workbook and tables."""
    combined_sales = make_sales_data()
    combined_sales["Source File"] = "test_sales.xlsx"

    combined_sales["Revenue"] = (
        combined_sales["Quantity"] * combined_sales["Unit Price"]
    )

    category_summary = create_summary(combined_sales, "Category")
    region_summary = create_summary(combined_sales, "Region")

    output_file = tmp_path / "sales_report.xlsx"

    export_report(
        combined_sales=combined_sales,
        category_summary=category_summary,
        region_summary=region_summary,
        output_file=output_file,
    )

    assert output_file.exists()

    import openpyxl

    workbook = openpyxl.load_workbook(output_file)

    assert workbook.sheetnames == [
        "Combined Sales",
        "By Category",
        "By Region",
    ]

    assert "CombinedSalesTable" in workbook["Combined Sales"].tables
    assert "CategorySummaryTable" in workbook["By Category"].tables
    assert "RegionSummaryTable" in workbook["By Region"].tables