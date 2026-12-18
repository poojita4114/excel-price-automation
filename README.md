# Excel Price Automation

A Python automation project that takes product-price data from an Excel workbook, cleans and standardizes the values, applies spreadsheet formatting, and generates a product-price chart.

## Project preview

### Input workbook

The input workbook contains 25 sample products. The sample prices are illustrative demo values, not live market prices.

![Input workbook with sample product data](screenshots/input-workbook.webp)

### Automated output

The generated workbook contains cleaned numeric prices, INR formatting, a formatted header, filters, frozen headers, and a product-price chart.

![Automated Excel output with chart](screenshots/cleaned-output.webp)

## Features

- Reads product and price data from `sample_data.xlsx`.
- Cleans common currency symbols, commas, and whitespace from price values.
- Adds missing demo products without duplicating existing product names.
- Formats prices in INR.
- Applies header styling, column widths, filters, and frozen panes.
- Generates a bar chart from the product-price data.
- Saves the processed workbook as `cleaned_prices.xlsx`.

## Tech stack

- Python
- openpyxl

## Project structure

```text
excel-price-automation/
├── main.py
├── requirements.txt
├── README.md
├── .gitignore
├── sample_data.xlsx
├── cleaned_prices.xlsx       # generated when the script runs
└── screenshots/
    ├── input-workbook.webp
    └── cleaned-output.webp
```

## Run locally

### 1. Clone the repository

```bash
git clone https://github.com/poojita4114/excel-price-automation.git
cd excel-price-automation
```

### 2. Create and activate a virtual environment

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

### 3. Install dependencies and run

```bash
pip install -r requirements.txt
python main.py
```

The script prepares or updates `sample_data.xlsx`, then generates `cleaned_prices.xlsx`.

## Input and output

- **Input:** `sample_data.xlsx` — product names and prices.
- **Output:** `cleaned_prices.xlsx` — cleaned and formatted data with a chart.

You can replace the sample workbook with your own data. Keep the product names in the first column and prices in the second column. The demo removes currency symbols; it does not perform currency conversion.

## Notes

- The 25 sample prices are illustrative values used to demonstrate spreadsheet automation.
- The project processes the active worksheet and expects the product and price columns in columns A and B.

## License

Add a license file if you intend to distribute or reuse this project publicly.
