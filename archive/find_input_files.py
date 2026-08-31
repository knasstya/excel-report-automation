"""Find Excel source files used by the report automation project."""

from pathlib import Path


def main() -> None:
    """Print the Excel files available for processing."""
    # Start from this file's location so the script works from any terminal folder.
    project_root = Path(__file__).resolve().parent.parent
    input_directory = project_root / "data" / "input"

    # glob() searches for files whose names end with the .xlsx extension.
    excel_files = sorted(input_directory.glob("*.xlsx"))

    if not excel_files:
        print("No Excel files were found in data/input.")
        return

    print(f"Found {len(excel_files)} Excel file(s):")
    for excel_file in excel_files:
        print(f"- {excel_file.name}")


if __name__ == "__main__":
    main()
