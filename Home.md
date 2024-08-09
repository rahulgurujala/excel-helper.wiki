# ExcelHelper Documentation

## Table of Contents
1. [Overview](#overview)
2. [Installation](#installation)
3. [Usage](#usage)
4. [Class: ExcelHelper](#class-excelhelper)
5. [Methods](#methods)
   - [Workbook Operations](#workbook-operations)
   - [Sheet Operations](#sheet-operations)
   - [Cell Operations](#cell-operations)
   - [Row and Column Operations](#row-and-column-operations)
   - [Range Operations](#range-operations)
   - [Styling and Formatting](#styling-and-formatting)
   - [Formula Operations](#formula-operations)
   - [Chart Operations](#chart-operations)
   - [Pivot Table Operations](#pivot-table-operations)
   - [Data Validation](#data-validation)
   - [Conditional Formatting](#conditional-formatting)
   - [Macro Operations](#macro-operations)
   - [DataFrame Operations](#dataframe-operations)
   - [Template Operations](#template-operations)
6. [Helper Methods](#helper-methods)
7. [Code Snippets and Examples](#code-snippets-and-examples)

## Overview

ExcelHelper is a Python library that simplifies Excel manipulation using the openpyxl library. It provides an intuitive interface for common Excel operations, including workbook handling, cell manipulation, formula operations, chart creation, pivot tables, and more.

## Installation

To use ExcelHelper, you need to install the following dependencies:

```
pip install openpyxl pandas jinja2
```

If you plan to use macro operations on Windows, you'll also need:

```
pip install pywin32
```

## Usage

To use ExcelHelper in your Python script, import it as follows:

```python
from excel_helper import ExcelHelper

# Create an instance
excel = ExcelHelper("example.xlsx")

# Use various methods
excel.create_new_workbook()
excel.write_cell(1, 1, "Hello, Excel!")
excel.save_workbook()
```

## Class: ExcelHelper

### `__init__(self, filename: str)`

Initializes the ExcelHelper instance.

- `filename`: The name of the Excel file to work with.

## Methods

### Workbook Operations

#### `open_workbook(self)`

Opens the Excel workbook.

#### `save_workbook(self)`

Saves the Excel workbook.

#### `create_new_workbook(self)`

Creates a new Excel workbook.

### Sheet Operations

#### `select_sheet(self, sheet_name: str)`

Selects a sheet by name.

- `sheet_name`: The name of the sheet to select.
- Raises `ValueError` if the sheet is not found.

### Cell Operations

#### `write_cell(self, row: int, col: int, value: Any)`

Writes a value to a specific cell.

- `row`: The row number.
- `col`: The column number.
- `value`: The value to write.

#### `read_cell(self, row: int, col: int) -> Any`

Reads the value from a specific cell.

- `row`: The row number.
- `col`: The column number.
- Returns the cell value.

### Row and Column Operations

#### `write_row(self, row: int, data: List[Any])`

Writes a list of values to a row.

- `row`: The row number.
- `data`: List of values to write.

#### `read_row(self, row: int) -> List[Any]`

Reads all values from a row.

- `row`: The row number.
- Returns a list of values.

#### `write_column(self, col: int, data: List[Any])`

Writes a list of values to a column.

- `col`: The column number.
- `data`: List of values to write.

#### `read_column(self, col: int) -> List[Any]`

Reads all values from a column.

- `col`: The column number.
- Returns a list of values.

### Range Operations

#### `write_range(self, start_row: int, start_col: int, data: List[List[Any]])`

Writes a 2D list of values to a range of cells.

- `start_row`: The starting row number.
- `start_col`: The starting column number.
- `data`: 2D list of values to write.

#### `read_range(self, start_row: int, start_col: int, end_row: int, end_col: int) -> List[List[Any]]`

Reads a range of cells and returns a 2D list of values.

- `start_row`: The starting row number.
- `start_col`: The starting column number.
- `end_row`: The ending row number.
- `end_col`: The ending column number.
- Returns a 2D list of values.

### Styling and Formatting

#### `apply_style(self, row: int, col: int, style: Dict[str, Any])`

Applies a style to a specific cell.

- `row`: The row number.
- `col`: The column number.
- `style`: Dictionary of style attributes to apply.

#### `auto_fit_columns(self)`

Auto-fits all columns in the active sheet.

### Formula Operations

#### `set_formula(self, row: int, col: int, formula: str)`

Sets a formula in a specific cell.

- `row`: The row number.
- `col`: The column number.
- `formula`: The formula string.

#### `get_formula(self, row: int, col: int) -> str`

Gets the formula from a specific cell.

- `row`: The row number.
- `col`: The column number.
- Returns the formula string.

#### `copy_formula(self, from_row: int, from_col: int, to_row: int, to_col: int)`

Copies a formula from one cell to another, adjusting cell references.

- `from_row`: The source row number.
- `from_col`: The source column number.
- `to_row`: The target row number.
- `to_col`: The target column number.

#### `sum_range(self, start_row: int, start_col: int, end_row: int, end_col: int, result_row: int, result_col: int)`

Sums a range of cells and puts the result in another cell.

- `start_row`, `start_col`: The starting cell of the range.
- `end_row`, `end_col`: The ending cell of the range.
- `result_row`, `result_col`: The cell to put the result.

#### `average_range(self, start_row: int, start_col: int, end_row: int, end_col: int, result_row: int, result_col: int)`

Calculates the average of a range of cells and puts the result in another cell.

- Parameters are the same as `sum_range`.

#### `count_range(self, start_row: int, start_col: int, end_row: int, end_col: int, result_row: int, result_col: int)`

Counts non-empty cells in a range and puts the result in another cell.

- Parameters are the same as `sum_range`.

#### `if_formula(self, condition_row: int, condition_col: int, true_value: Any, false_value: Any, result_row: int, result_col: int)`

Sets an IF formula in a specific cell.

- `condition_row`, `condition_col`: The cell containing the condition.
- `true_value`: The value if the condition is true.
- `false_value`: The value if the condition is false.
- `result_row`, `result_col`: The cell to put the result.

#### `vlookup(self, lookup_value_row: int, lookup_value_col: int, table_start_row: int, table_start_col: int, table_end_row: int, table_end_col: int, col_index: int, result_row: int, result_col: int)`

Sets a VLOOKUP formula in a specific cell.

- `lookup_value_row`, `lookup_value_col`: The cell containing the lookup value.
- `table_start_row`, `table_start_col`: The starting cell of the lookup table.
- `table_end_row`, `table_end_col`: The ending cell of the lookup table.
- `col_index`: The column index in the table to return.
- `result_row`, `result_col`: The cell to put the result.

### Chart Operations

#### `create_chart(self, chart_type: str, data_range: Union[List[int], Tuple[int, int, int, int]], title: str, x_axis: str, y_axis: str, location: str) -> None`

Creates a chart in the Excel workbook.

- `chart_type`: The type of chart (currently only "bar" is supported).
- `data_range`: The range of cells containing the chart data.
- `title`: The title of the chart.
- `x_axis`: The label for the x-axis.
- `y_axis`: The label for the y-axis.
- `location`: The cell where the top-left corner of the chart should be placed.

### Pivot Table Operations

#### `create_pivot_table(self, source_data: List[List[Any]], pivot_location: str, rows: List[str], columns: List[str], values: List[str]) -> None`

Creates a pivot table in the Excel workbook.

- `source_data`: The data to be used for the pivot table.
- `pivot_location`: The cell reference where the pivot table should be placed.
- `rows`: The fields to be used as row labels.
- `columns`: The fields to be used as column labels.
- `values`: The fields to be used as values.

### Data Validation

#### `add_data_validation(self, cell_range: str, validation_type: str, validation_criteria: str, validation_value: Union[str, int, float]) -> None`

Adds data validation to a range of cells.

- `cell_range`: The range of cells to apply the data validation to.
- `validation_type`: The type of data validation.
- `validation_criteria`: The criteria for the validation.
- `validation_value`: The value or formula to use for validation.

### Conditional Formatting

#### `apply_conditional_formatting(self, cell_range: str, rule_type: Literal["color_scale"], **kwargs: ColorScaleKwargs) -> None`

Applies conditional formatting to a range of cells.

- `cell_range`: The range of cells to apply the conditional formatting to.
- `rule_type`: The type of conditional formatting rule (currently only "color_scale" is supported).
- `**kwargs`: Additional keyword arguments for the specific rule type.

### Macro Operations

#### `create_macro(self, macro_name: str, macro_code: str) -> None`

Creates a new macro in the Excel workbook.

- `macro_name`: The name of the macro.
- `macro_code`: The VBA code for the macro.

#### `run_macro(self, macro_name: str) -> None`

Runs a macro in the Excel workbook.

- `macro_name`: The name of the macro to run.
- Note: This method only works on Windows with Excel installed.

### DataFrame Operations

#### `to_dataframe(self, sheet_name: Union[str, None] = None, start_row: int = 1, start_col: int = 1)`

Converts Excel data to a Pandas DataFrame.

- `sheet_name`: The name of the sheet to convert (optional).
- `start_row`: The starting row number (default is 1).
- `start_col`: The starting column number (default is 1).
- Returns a Pandas DataFrame.

#### `from_dataframe(self, df: pd.DataFrame, sheet_name: Optional[str] = None, start_row: int = 1, start_col: int = 1) -> None`

Writes a Pandas DataFrame to the Excel workbook.

- `df`: The Pandas DataFrame to write.
- `sheet_name`: The name of the sheet to write to (optional).
- `start_row`: The starting row number (default is 1).
- `start_col`: The starting column number (default is 1).

### Template Operations

#### `use_template(self, template_file: str, output_file: str, context: Dict[str, Any]) -> None`

Uses an Excel template to generate a report with dynamic data.

- `template_file`: The path to the Excel template file.
- `output_file`: The path where the generated report will be saved.
- `context`: A dictionary containing the data to be inserted into the template.

## Helper Methods

#### `_is_windows(self) -> bool`

Checks if the current operating system is Windows.

- Returns `True` if the system is Windows, `False` otherwise.

## Code Snippets and Examples

### Basic Operations

```python
from excel_helper import ExcelHelper

# Initialize ExcelHelper with a filename
excel = ExcelHelper("workbook.xlsx")

# Create a new workbook
excel.create_new_workbook()

# Write to a cell in the active sheet
excel.write_cell(1, 1, "Hello, Excel!")  # Writes to cell A1

# Read from a cell
value = excel.read_cell(1, 1)  # Reads from cell A1
print(f"Cell A1 contains: {value}")

# Write a row of data
excel.write_row(2, ["Name", "Age", "City"])  # Writes to row 2

# Write a column of data
excel.write_column(1, ["John", "Jane", "Bob"])  # Writes to column A

# Save the workbook
excel.save_workbook()
```

### Advanced Features

#### Complex Pivot Table

```python
from excel_helper import ExcelHelper
import random

excel = ExcelHelper("sales_report.xlsx")
excel.create_new_workbook()

# Generate sample sales data
products = ["Laptop", "Phone", "Tablet", "Monitor"]
regions = ["North", "South", "East", "West"]
months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun"]

# Write headers
excel.write_row(1, ["Date", "Product", "Region", "Sales", "Units"])

# Generate and write random sales data
row = 2
for month in months:
    for _ in range(50):  # 50 entries per month
        product = random.choice(products)
        region = random.choice(regions)
        sales = random.randint(500, 5000)
        units = random.randint(1, 10)
        excel.write_row(row, [month, product, region, sales, units])
        row += 1

# Create a complex pivot table
excel.create_pivot_table(
    source_data=excel.read_range(1, 1, row-1, 5),
    pivot_location="H2",
    rows=["Product", "Region"],  # Nested rows
    columns=["Date"],  # Dates as columns
    values=["Sales", "Units"]  # Multiple value fields
)

# Add summary formulas
excel.sum_range(2, 4, row-1, 4, row, 4)  # Total Sales
excel.average_range(2, 4, row-1, 4, row+1, 4)  # Average Sales

excel.save_workbook()
print("Complex sales report with pivot table created.")
```

### Combined Operations: Sales Dashboard

This example demonstrates how to combine multiple ExcelHelper operations to create a sales dashboard.

```python
from excel_helper import ExcelHelper
import random

excel = ExcelHelper("sales_dashboard.xlsx")
excel.create_new_workbook()

# 1. Generate and write sample data
headers = ["Date", "Product", "Sales", "Units"]
excel.write_row(1, headers)

products = ["Laptop", "Phone", "Tablet", "Monitor"]
for row in range(2, 102):  # 100 rows of data
    date = f"2023-{random.randint(1,12):02d}-{random.randint(1,28):02d}"
    product = random.choice(products)
    sales = random.randint(500, 5000)
    units = random.randint(1, 10)
    excel.write_row(row, [date, product, sales, units])

# 2. Create a summary table
excel.write_range(1, 6, [["Product", "Total Sales", "Total Units"]])
for i, product in enumerate(products, start=2):
    excel.write_cell(i, 6, product)
    excel.set_formula(i, 7, f'=SUMIF(B:B,F{i},C:C)')
    excel.set_formula(i, 8, f'=SUMIF(B:B,F{i},D:D)')

# 3. Apply styling
header_style = {
    "font": {"bold": True, "color": "FFFFFF"},
    "fill": {"fill_type": "solid", "fgColor": "4472C4"}
}
for col in range(1, 9):
    excel.apply_style(1, col, header_style)
    excel.apply_style(1, col+5, header_style)

# 4. Add conditional formatting
excel.apply_conditional_formatting("C2:C101", "color_scale", 
                                   start_color="FFFFFF", end_color="FF0000")

# 5. Create a chart
excel.create_chart("bar", [6, 1, 8, 5], "Product Sales and Units", 
                   "Products", "Amount", "K1")

# 6. Add data validation for the product column
excel.add_data_validation("B2:B101", "list", "Product", ",".join(products))

# 7. Create a pivot table
excel.create_pivot_table(
    source_data=excel.read_range(1, 1, 101, 4),
    pivot_location="A104",
    rows=["Product"],
    columns=["Date"],
    values=["Sales"]
)

# 8. Auto-fit columns for better readability
excel.auto_fit_columns()

excel.save_workbook()
print("Sales dashboard created successfully!")
```

This combined example demonstrates:

1. Data generation and writing
2. Creating a summary table with formulas
3. Applying styles to headers
4. Using conditional formatting
5. Creating a chart
6. Adding data validation
7. Creating a pivot table
8. Auto-fitting columns

This script creates a comprehensive sales dashboard in a single Excel file, showcasing many of ExcelHelper's capabilities in a practical, real-world scenario.

This documentation provides a comprehensive overview of the ExcelHelper class and its methods. Each method is described with its parameters, return values, and any notable behaviors or exceptions. Users can refer to this documentation to understand how to use the various features of the ExcelHelper library in their projects.