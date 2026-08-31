# Excel Sales Report Automation

A Python automation tool that processes monthly Excel sales files, validates the data, calculates revenue, creates business summaries, and exports a formatted Excel report.

The project is designed around a common freelance/business automation task: receiving multiple Excel files with the same structure and turning them into one consistent management report.

## What It Does

The automation pipeline:

1. Finds Excel files in `data/input/`
2. Processes them in chronological filename order
3. Validates required columns and data quality
4. Combines the monthly sales data
5. Calculates revenue from quantity × unit price
6. Creates summaries by category and region
7. Exports a formatted Excel workbook
8. Runs automated tests against the core business logic

### Validation

The current validation checks for:

* Missing required columns
* Empty worksheets
* Missing or non-numeric quantities
* Missing or non-numeric unit prices
* Negative quantities or prices
* Invalid or missing dates

Invalid input stops the pipeline before the report is generated.

## Example

The sample project contains three monthly workbooks:

data/input/
├── sales_january_2026.xlsx
├── sales_february_2026.xlsx
└── sales_march_2026.xlsx

Running the automation:

```powershell
python -m src.main
```

produces:

data/output/sales_report.xlsx

The sample data contains 24 sales rows and produces total revenue of 4,690.00.

## Report

The generated workbook contains three sheets:

### Combined Sales

Contains all validated sales records, including:

* Date
* Order ID
* Region
* Product
* Category
* Quantity
* Unit Price
* Salesperson
* Source File
* Revenue

### By Category

Summarizes:

* Number of orders
* Units sold
* Revenue

### By Region

Summarizes:

* Number of orders
* Units sold
* Revenue

The workbook uses Excel Tables, filters, frozen headers, appropriate column widths, date formatting, and currency formatting to make the report easy to work with.

## Project Structure

```text
excel-report-automation/
│
├── data/
│   ├── input/              # Monthly source Excel files
│   └── output/             # Generated reports
│
├── docs/
│   └── previews/           # Report preview images
│
├── archive/                # Earlier development/learning scripts
│
├── src/
│   ├── __init__.py
│   ├── main.py             # Application entry point
│   ├── processing.py       # Core data processing and validation
│   └── export_report.py    # Excel report generation
│
├── tests/
│   └── test_processing.py  # Automated tests
│
├── .gitignore
├── requirements.txt
└── README.md
```

## Installation

Create and activate a virtual environment:

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
```

Install the dependencies:

```powershell
pip install -r requirements.txt
```

## Usage

Place compatible Excel workbooks in:

data/input/

Each workbook should contain a worksheet named:

Sales

Then run:

```powershell
python -m src.main
```

The generated report will be saved to:

data/output/sales_report.xlsx

## Testing

Run the automated test suite with:

```powershell
python -m pytest
```

The tests cover the core processing logic, including:

* File ordering
* Data validation
* Invalid numeric values
* Invalid dates
* Revenue calculation
* Summary calculations
* Excel report generation

## Design Approach

The project intentionally keeps the architecture simple.

The main responsibilities are separated into:

* `processing.py` — finding, reading, validating, combining, and summarizing data
* `export_report.py` — creating and formatting the Excel workbook
* `main.py` — coordinating the complete workflow

This makes the processing functions reusable if the same business logic later needs to be connected to another input source or reporting format.

## Possible Business Use

The same pattern can be adapted for practical automation tasks such as:

* Monthly sales reporting
* Inventory consolidation
* Expense reporting
* Multi-file financial summaries
* Regional or departmental reporting
* Recurring Excel-based management reports

The input format and business rules can be adjusted to match a client's existing spreadsheets.

## Sample Previews

Example report previews are available in:

docs/previews/

