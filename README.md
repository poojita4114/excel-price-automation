# Excel Price Automation

A beginner-friendly Python project that reads an Excel spreadsheet, cleans inconsistent price values, formats the results, and adds a bar chart.

## Features

- Reads an Excel workbook.
- Finds a column named `Price` or `Amount`.
- Converts values such as `₹ 1,299.50`, `$25`, and `1,499` into numbers.
- Applies number formatting.
- Adds a product-price bar chart.
- Saves the result as `cleaned_prices.xlsx`.
- Creates sample input data automatically on the first run.

## Project structure

```text
excel-price-automation/
├── main.py
├── requirements.txt
├── README.md
├── .gitignore
└── sample_data.xlsx   # generated on first run
```

## Setup

Python 3.10 or newer is recommended.

Create and activate a virtual environment:

**Windows PowerShell**
```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
```

**macOS / Linux**
```bash
python3 -m venv .venv
source .venv/bin/activate
```

Install the dependency and run:

```bash
pip install -r requirements.txt
python main.py
```

On its first run, the script creates `sample_data.xlsx` and then writes `cleaned_prices.xlsx` with cleaned values and a chart.

## Use your own Excel file

1. Place your workbook in this project folder.
2. Name it `sample_data.xlsx`, or change `INPUT_FILE` in `main.py`.
3. Ensure the first row contains a `Price` or `Amount` column.
4. Run `python main.py`.

The script processes the first worksheet and uses the first column as chart labels. Keep prices in one currency per sheet: this project removes currency symbols but does not convert between currencies.

## Dependency

- [openpyxl](https://openpyxl.readthedocs.io/) — reading, writing, formatting Excel workbooks and creating charts.
