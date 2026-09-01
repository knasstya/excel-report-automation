"""Run the complete sales report automation pipeline."""
import sys
from pathlib import Path

from src.export_report import export_report
from src.processing import (
    combine_sales_files,
    create_summary,
    find_input_files,
    read_sales_file,
    validate_sales_data,
)


def get_application_root() -> Path:
    """Return the folder containing the application."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent

    return Path(__file__).resolve().parent.parent


PROJECT_ROOT = get_application_root()

if getattr(sys, "frozen", False):
    INPUT_DIRECTORY = PROJECT_ROOT / "input"
    OUTPUT_FILE = PROJECT_ROOT / "output" / "sales_report.xlsx"
else:
    INPUT_DIRECTORY = PROJECT_ROOT / "data" / "input"
    OUTPUT_FILE = PROJECT_ROOT / "data" / "output" / "sales_report.xlsx"


def main() -> None:
    """Run the sales report processing pipeline."""
    print("Starting sales report automation...")

    # 1. Find input files.
    input_files = find_input_files(INPUT_DIRECTORY)

    if not input_files:
        raise FileNotFoundError(
            f"No Excel files found in {INPUT_DIRECTORY}."
        )

    print(f"Found {len(input_files)} input files.")

    # 2. Validate every input file.
    for input_file in input_files:
        sales_data = read_sales_file(input_file)
        errors = validate_sales_data(sales_data)

        if errors:
            print(f"\nValidation failed: {input_file.name}")

            for error in errors:
                print(f" - {error}")

            raise ValueError("Input validation failed.")

    print("Validation passed.")

    # 3. Combine files and calculate revenue.
    sales_data = combine_sales_files(input_files)

    print(f"Combined {len(sales_data)} sales rows.")
    print(f"Total revenue: {sales_data['Revenue'].sum():.2f}")

    # 4. Create summaries.
    category_summary = create_summary(sales_data, "Category")
    region_summary = create_summary(sales_data, "Region")

    print("\nCategory summary:")
    print(category_summary.to_string(index=False))

    print("\nRegion summary:")
    print(region_summary.to_string(index=False))

    export_report(
        combined_sales=sales_data,
        category_summary=category_summary,
        region_summary=region_summary,
        output_file=OUTPUT_FILE,
    )

    print(f"Report created: {OUTPUT_FILE}")
    print("\nProcessing completed successfully.")


if __name__ == "__main__":
    main()