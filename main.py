from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Font, PatternFill

INPUT_FILE = Path("sample_data.xlsx")
OUTPUT_FILE = Path("cleaned_prices.xlsx")


def clean_price(value):
    """Convert common formatted prices into numbers."""
    if value is None or str(value).strip() == "":
        return None
    if isinstance(value, (int, float)):
        return float(value)

    cleaned = str(value).strip()
    for symbol in ("₹", "$", "€", "£", ",", " "):
        cleaned = cleaned.replace(symbol, "")
    try:
        return float(cleaned)
    except ValueError:
        return None


def create_sample_excel():
    """Create example data so the project works on its first run."""
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Sales"
    sheet.append(["Product", "Price"])
    rows = [
        ["Notebook", "₹ 120.00"],
        ["Pen", "$2.50"],
        ["Backpack", "1,499"],
        ["Water bottle", "₹ 399"],
        ["Desk lamp", "€ 850.75"],
    ]
    for row in rows:
        sheet.append(row)
    workbook.save(INPUT_FILE)


def automate_spreadsheet(input_file=INPUT_FILE, output_file=OUTPUT_FILE):
    """Clean a price column and add a product-price bar chart."""
    input_path = Path(input_file)
    output_path = Path(output_file)
    if not input_path.exists():
        raise FileNotFoundError(f"Excel file not found: {input_path}")

    workbook = load_workbook(input_path)
    sheet = workbook.active

    headers = {
        str(cell.value).strip().lower(): cell.column
        for cell in sheet[1]
        if cell.value is not None
    }
    price_column = next(
        (column for header, column in headers.items()
         if "price" in header or "amount" in header),
        None,
    )
    if price_column is None:
        raise ValueError("Add a 'Price' or 'Amount' column to the first row.")

    for row_number in range(2, sheet.max_row + 1):
        cell = sheet.cell(row=row_number, column=price_column)
        cell.value = clean_price(cell.value)
        cell.number_format = '#,##0.00'

    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")

    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.title = "Product Prices"
    chart.y_axis.title = "Price"
    chart.x_axis.title = "Product"
    chart.height = 8
    chart.width = 15

    data = Reference(sheet, min_col=price_column, min_row=1, max_row=sheet.max_row)
    categories = Reference(sheet, min_col=1, min_row=2, max_row=sheet.max_row)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(categories)
    sheet.add_chart(chart, "D2")

    workbook.save(output_path)
    print(f"Finished. Output saved to: {output_path}")


if __name__ == "__main__":
    if not INPUT_FILE.exists():
        create_sample_excel()
        print(f"Created sample input: {INPUT_FILE}")
    automate_spreadsheet()
