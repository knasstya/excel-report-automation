"""Create a formatted Excel sales report."""

from pathlib import Path

import pandas as pd
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(color="FFFFFF", bold=True)
CURRENCY_FORMAT = '$#,##0.00'


def format_worksheet(worksheet) -> None:
    """Apply consistent readability formatting to one report worksheet."""
    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions

    for cell in worksheet[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT

    for column_cells in worksheet.columns:
        column_letter = get_column_letter(column_cells[0].column)
        longest_value_length = max(
            len(str(cell.value or "")) for cell in column_cells
        )

        worksheet.column_dimensions[column_letter].width = min(
            longest_value_length + 2,
            30,
        )

def add_excel_table(worksheet, table_name: str) -> None:
    """Convert the worksheet data range into a formatted Excel table."""
    table = Table(
        displayName=table_name,
        ref=worksheet.dimensions,
    )

    style = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )

    table.tableStyleInfo = style
    worksheet.add_table(table)

def export_report(
    combined_sales: pd.DataFrame,
    category_summary: pd.DataFrame,
    region_summary: pd.DataFrame,
    output_file: Path,
) -> None:
    """Export sales data and summaries to a formatted Excel workbook."""
    output_file.parent.mkdir(parents=True, exist_ok=True)

    with pd.ExcelWriter(
        output_file,
        engine="openpyxl",
        date_format="YYYY-MM-DD",
    ) as writer:
        combined_sales.to_excel(
            writer,
            sheet_name="Combined Sales",
            index=False,
        )

        category_summary.to_excel(
            writer,
            sheet_name="By Category",
            index=False,
        )

        region_summary.to_excel(
            writer,
            sheet_name="By Region",
            index=False,
        )

        for worksheet in writer.book.worksheets:
            format_worksheet(worksheet)

        add_excel_table(writer.book["Combined Sales"], "CombinedSalesTable")
        add_excel_table(writer.book["By Category"], "CategorySummaryTable")
        add_excel_table(writer.book["By Region"], "RegionSummaryTable")

        combined_sheet = writer.book["Combined Sales"]

        combined_sheet.column_dimensions["D"].width = 24
        combined_sheet.column_dimensions["I"].width = 28

        for row in combined_sheet.iter_rows(min_row=2):
            row[0].number_format = "YYYY-MM-DD"
            row[6].number_format = CURRENCY_FORMAT
            row[9].number_format = CURRENCY_FORMAT

        for worksheet in [
            writer.book["By Category"],
            writer.book["By Region"],
        ]:
            for row in worksheet.iter_rows(
                min_row=2,
                min_col=4,
                max_col=4,
            ):
                row[0].number_format = CURRENCY_FORMAT