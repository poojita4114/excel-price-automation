from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Font, PatternFill

INPUT_FILE = Path("sample_data.xlsx")
OUTPUT_FILE = Path("cleaned_prices.xlsx")

# Illustrative demo prices (not live market prices). The first five rows
# preserve the original sample data; the remaining rows expand the dataset.
SAMPLE_PRODUCTS = [
    ["Notebook", "₹ 120.00"],
    ["Pen", "$2.50"],
    ["Backpack", "1,499"],
    ["Water bottle", "₹ 399"],
    ["Desk lamp", "€ 850.75"],
    ["Wireless mouse", "₹ 699"],
    ["Mechanical keyboard", "₹ 2,499"],
    ["24-inch monitor", "₹ 8,999"],
    ["Bluetooth headphones", "₹ 1,799"],
    ["USB-C hub", "₹ 1,299"],
    ["Laptop stand", "₹ 899"],
    ["External SSD 1TB", "₹ 6,499"],
    ["Power bank 20,000mAh", "₹ 1,599"],
    ["Smartwatch", "₹ 3,499"],
    ["Webcam 1080p", "₹ 2,199"],
    ["Laser printer", "₹ 12,499"],
    ["Office chair", "₹ 5,999"],
    ["Study desk", "₹ 4,499"],
    ["Bookshelf", "₹ 3,299"],
    ["Table fan", "₹ 1,499"],
    ["Mixer grinder", "₹ 2,799"],
    ["Microwave oven", "₹ 7,999"],
    ["Electric kettle", "₹ 999"],
    ["LED monitor light", "₹ 1,899"],
    ["Portable speaker", "₹ 2,499"],
]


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
    """Create or expand the sample workbook without duplicating products."""
    if INPUT_FILE.exists():
        workbook = load_workbook(INPUT_FILE)
        sheet = workbook.active
    else:
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Sales"

    # Initialise a new or empty worksheet with the expected headers.
    if sheet.max_row == 1 and all(cell.value is None for cell in sheet[1]):
        sheet.append(["Product", "Price"])
    elif sheet.max_row == 0:
        sheet.append(["Product", "Price"])

    headers = {
        str(cell.value).strip().lower(): cell.column
        for cell in sheet[1]
        if cell.value is not None
    }
    product_column = headers.get("product", 1)
    price_column = next(
        (column for header, column in headers.items()
         if "price" in header or "amount" in header),
        2,
    )

    existing_products = {
        str(sheet.cell(row=row, column=product_column).value).strip().casefold()
        for row in range(2, sheet.max_row + 1)
        if sheet.cell(row=row, column=product_column).value is not None
    }

    added = 0
    for product, price in SAMPLE_PRODUCTS:
        if product.casefold() not in existing_products:
            row = [None] * max(product_column, price_column)
            row[product_column - 1] = product
            row[price_column - 1] = price
            sheet.append(row)
            existing_products.add(product.casefold())
            added += 1

    workbook.save(INPUT_FILE)
    print(f"Sample workbook ready: {INPUT_FILE} ({added} new products added).")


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

    product_column = headers.get("product", 1)

    for row_number in range(2, sheet.max_row + 1):
        price_cell = sheet.cell(row=row_number, column=price_column)
        price_cell.value = clean_price(price_cell.value)
        price_cell.number_format = '₹#,##0.00'

    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")

    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    sheet.column_dimensions["A"].width = 28
    sheet.column_dimensions["B"].width = 16

    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.title = "Product Prices (Illustrative Sample Data)"
    chart.y_axis.title = "Price (INR)"
    chart.x_axis.title = "Product"
    chart.height = 10
    chart.width = 20

    data = Reference(sheet, min_col=price_column, min_row=1, max_row=sheet.max_row)
    categories = Reference(
        sheet, min_col=product_column, min_row=2, max_row=sheet.max_row
    )
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(categories)
    sheet.add_chart(chart, "D2")

    workbook.save(output_path)
    print(f"Finished. Output saved to: {output_path}")
    print(f"Processed {sheet.max_row - 1} product prices.")


if __name__ == "__main__":
    create_sample_excel()
    automate_spreadsheet()
