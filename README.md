# Excel Sales Report Automation

A small Python automation tool that turns multiple monthly Excel sales files into one consistent management report.

The project is designed around a practical business automation scenario: a client provides several Excel workbooks with the same structure, and the program validates, combines, calculates, summarizes, and exports the data automatically.

## What It Does

The automation pipeline:

1. Finds Excel files in `data/input/`
2. Processes them in chronological filename order
3. Validates the input data
4. Combines the monthly sales records
5. Calculates revenue from quantity × unit price
6. Creates summaries by category and region
7. Exports a formatted Excel workbook
8. Runs automated tests against the core business logic

## Validation

The input validation checks for:

* Missing required columns
* Empty worksheets
* Missing or non-numeric quantities
* Missing or non-numeric unit prices
* Negative quantities or prices
* Invalid or missing dates

Invalid input stops the pipeline before the report is generated.

## Example

The sample project contains three monthly workbooks:

```text
data/input/
├── sales_january_2026.xlsx
├── sales_february_2026.xlsx
└── sales_march_2026.xlsx
```

Run the automation with:

```powershell
python -m src.main
```

The program produces:

```text
data/output/sales_report.xlsx
```

The sample data contains **24 sales rows** and produces total revenue of **4,690.00**.

## Report

The generated workbook contains three sheets.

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

Provides:

* Number of orders
* Units sold
* Revenue

### By Region

Provides:

* Number of orders
* Units sold
* Revenue

The workbook uses Excel Tables, filters, frozen headers, column sizing, date formatting, and currency formatting.

## Project Structure

```text
excel-report-automation/
│
├── data/
│   ├── input/              # Sample monthly Excel files
│   └── output/             # Generated report
│
├── docs/
│   └── previews/           # Report preview images
│
├── archive/                # Earlier development/learning scripts
│
├── src/
│   ├── __init__.py
│   ├── main.py             # Application entry point
│   ├── processing.py       # Core processing and validation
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

```text
data/input/
```

Each workbook should contain a worksheet named:

```text
Sales
```

The workbooks should use the expected sales columns.

Then run:

```powershell
python -m src.main
```

The generated report will be saved to:

```text
data/output/sales_report.xlsx
```

## Testing

Run the automated test suite with:

```powershell
python -m pytest
```

The test suite covers the core business logic, including:

* File ordering
* Data validation
* Invalid numeric values
* Invalid dates
* Revenue calculation
* Summary calculations
* Excel report generation

Current test result:

```text
8 passed
```

## Design Approach

The project intentionally keeps the architecture simple.

The main responsibilities are separated into:

* `processing.py` — finding, reading, validating, combining, calculating, and summarizing data
* `export_report.py` — creating and formatting the Excel workbook
* `main.py` — coordinating the complete workflow

This keeps the business logic reusable if the same type of automation later needs to support another input source or reporting format.

## Possible Business Applications

The same approach can be adapted for practical automation tasks such as:

* Monthly sales reporting
* Inventory consolidation
* Expense reporting
* Multi-file financial summaries
* Regional or departmental reporting
* Recurring Excel-based management reports

The input structure and business rules can be adjusted to match a client's existing spreadsheets.

## Sample Previews

Example report previews are available in:

```text
docs/previews/
```
