# ExcelHelper Library Documentation

## Table of Contents
1. [Introduction](#introduction)
2. [Installation](#installation)
3. [Getting Started](#getting-started)
4. [Core Functionality](#core-functionality)
   - [Workbook Operations](#workbook-operations)
   - [Sheet Operations](#sheet-operations)
   - [Cell Operations](#cell-operations)
   - [Row and Column Operations](#row-and-column-operations)
   - [Range Operations](#range-operations)
   - [Formula Operations](#formula-operations)
   - [Styling and Formatting](#styling-and-formatting)
5. [Advanced Features](#advanced-features)
6. [Use Cases](#use-cases)
7. [API Reference](#api-reference)

## Introduction

ExcelHelper is a Python library designed to simplify Excel manipulation using the openpyxl library. It provides an intuitive interface for common Excel operations, making it easier to work with spreadsheets programmatically.

## Installation

To install ExcelHelper, use pip:

```
pip install excel-helper
```

## Getting Started

To use ExcelHelper in your Python script, import it as follows:

```python
from excel_helper import ExcelHelper
```

Create an instance of ExcelHelper by specifying the Excel file name:

```python
excel = ExcelHelper("example.xlsx")
```

## Core Functionality

### Workbook Operations

#### Create a new workbook
```python
excel.create_new_workbook()
```

#### Open an existing workbook
```python
excel.open_workbook()
```

#### Save the workbook
```python
excel.save_workbook()
```

### Sheet Operations

#### Select a sheet
```python
excel.select_sheet("Sheet1")
```

#### Create a new sheet
```python
excel.create_sheet("NewSheet")
```

### Cell Operations

#### Write to a cell
```python
excel.write_cell(row=1, col=1, value="Hello")
```

#### Read from a cell
```python
value = excel.read_cell(row=1, col=1)
```

### Row and Column Operations

#### Write a row
```python
excel.write_row(row=1, data=["Name", "Age", "City"])
```

#### Read a row
```python
row_data = excel.read_row(row=1)
```

#### Write a column
```python
excel.write_column(col=1, data=["John", "Jane", "Bob"])
```

#### Read a column
```python
col_data = excel.read_column(col=1)
```

### Range Operations

#### Write to a range
```python
data = [
    ["Name", "Age", "City"],
    ["John", 30, "New York"],
    ["Jane", 25, "London"]
]
excel.write_range(start_row=1, start_col=1, data=data)
```

#### Read from a range
```python
range_data = excel.read_range(start_row=1, start_col=1, end_row=3, end_col=3)
```

### Formula Operations

#### Set a formula
```python
excel.set_formula(row=4, col=2, formula="=SUM(B1:B3)")
```

#### Get a formula
```python
formula = excel.get_formula(row=4, col=2)
```

#### Copy a formula
```python
excel.copy_formula(from_row=4, from_col=2, to_row=5, to_col=2)
```

#### Apply SUM function
```python
excel.sum_range(start_row=1, start_col=1, end_row=3, end_col=1, result_row=4, result_col=1)
```

#### Apply AVERAGE function
```python
excel.average_range(start_row=1, start_col=1, end_row=3, end_col=1, result_row=4, result_col=1)
```

#### Apply COUNT function
```python
excel.count_range(start_row=1, start_col=1, end_row=3, end_col=1, result_row=4, result_col=1)
```

#### Apply IF function
```python
excel.if_formula(condition_row=1, condition_col=1, true_value="Yes", false_value="No", result_row=1, result_col=2)
```

#### Apply VLOOKUP function
```python
excel.vlookup(lookup_value_row=1, lookup_value_col=1, table_start_row=1, table_start_col=2, 
              table_end_row=3, table_end_col=3, col_index=2, result_row=1, result_col=4)
```

### Styling and Formatting

#### Apply style to a cell
```python
style = {
    "font": {"bold": True, "color": "FF0000"},
    "fill": {"fill_type": "solid", "fgColor": "FFFF00"},
    "alignment": {"horizontal": "center"}
}
excel.apply_style(row=1, col=1, style=style)
```

#### Auto-fit columns
```python
excel.auto_fit_columns()
```

## Advanced Features

### Merging Cells
```python
excel.merge_cells(start_row=1, start_col=1, end_row=1, end_col=3)
```

### Inserting Images
```python
excel.insert_image(row=1, col=1, image_path="logo.png")
```

### Adding Comments
```python
excel.add_comment(row=1, col=1, text="This is a comment")
```

## Use Cases

### 1. Creating a Sales Report

```python
excel = ExcelHelper("sales_report.xlsx")
excel.create_new_workbook()

# Write headers
excel.write_row(1, ["Product", "Quantity", "Price", "Total"])

# Write data
products = [("Apples", 100, 0.5), ("Bananas", 150, 0.3), ("Cherries", 75, 0.8)]
for idx, (product, quantity, price) in enumerate(products, start=2):
    excel.write_row(idx, [product, quantity, price])
    excel.set_formula(idx, 4, f"=B{idx}*C{idx}")

# Calculate total
excel.sum_range(2, 4, len(products)+1, 4, len(products)+2, 4)

# Apply styling
header_style = {
    "font": {"bold": True, "color": "FFFFFF"},
    "fill": {"fill_type": "solid", "fgColor": "4472C4"}
}
excel.apply_style_range(1, 1, 1, 4, header_style)

excel.auto_fit_columns()
excel.save_workbook()
```

### 2. Analyzing Student Grades

```python
excel = ExcelHelper("student_grades.xlsx")
excel.create_new_workbook()

# Write headers
excel.write_row(1, ["Student", "Math", "Science", "English", "Average"])

# Write data
students = [
    ("Alice", 85, 92, 78),
    ("Bob", 91, 86, 88),
    ("Charlie", 76, 83, 89)
]

for idx, (student, math, science, english) in enumerate(students, start=2):
    excel.write_row(idx, [student, math, science, english])
    excel.average_range(idx, 2, idx, 4, idx, 5)

# Calculate subject averages
for col in range(2, 5):
    excel.average_range(2, col, len(students)+1, col, len(students)+2, col)

excel.auto_fit_columns()
excel.save_workbook()
```

## API Reference

### ```ExcelHelper(filename: str)```
Constructor for the ExcelHelper class.

#### Parameters:
- `filename` (str): The name of the Excel file to work with.

### Methods

#### ```create_new_workbook()```
Creates a new Excel workbook.

#### ```open_workbook()```
Opens an existing Excel workbook.

#### ```save_workbook()```
Saves the current workbook.

#### ```select_sheet(sheet_name: str)```
Selects a sheet in the workbook.

#### ```create_sheet(sheet_name: str)```
Creates a new sheet in the workbook.

#### ```write_cell(row: int, col: int, value: Any)```
Writes a value to a specific cell.

#### ```read_cell(row: int, col: int) -> Any```
Reads the value from a specific cell.

#### ```write_row(row: int, data: List[Any])```
Writes a list of values to a row.

#### ```read_row(row: int) -> List[Any]```
Reads all values from a row.

#### ```write_column(col: int, data: List[Any])```
Writes a list of values to a column.

#### ```read_column(col: int) -> List[Any]```
Reads all values from a column.

#### ```write_range(start_row: int, start_col: int, data: List[List[Any]])```
Writes a 2D list of values to a range of cells.

#### ```read_range(start_row: int, start_col: int, end_row: int, end_col: int) -> List[List[Any]]```
Reads a range of cells and returns a 2D list of values.

#### ```set_formula(row: int, col: int, formula: str)```
Sets a formula in a specific cell.

#### ```get_formula(row: int, col: int) -> str```
Gets the formula from a specific cell.

#### ```copy_formula(from_row: int, from_col: int, to_row: int, to_col: int)```
Copies a formula from one cell to another, adjusting cell references.

#### ```sum_range(start_row: int, start_col: int, end_row: int, end_col: int, result_row: int, result_col: int)```
Sums a range of cells and puts the result in another cell.

#### ```average_range(start_row: int, start_col: int, end_row: int, end_col: int, result_row: int, result_col: int)```
Calculates the average of a range of cells and puts the result in another cell.

#### ```count_range(start_row: int, start_col: int, end_row: int, end_col: int, result_row: int, result_col: int)```
Counts non-empty cells in a range and puts the result in another cell.

#### ```if_formula(condition_row: int, condition_col: int, true_value: Any, false_value: Any, result_row: int, result_col: int)```
Sets an IF formula in a specific cell.

#### ```vlookup(lookup_value_row: int, lookup_value_col: int, table_start_row: int, table_start_col: int, table_end_row: int, table_end_col: int, col_index: int, result_row: int, result_col: int)```
Sets a VLOOKUP formula in a specific cell.

#### ```apply_style(row: int, col: int, style: Dict[str, Any])```
Applies a style to a specific cell.

#### ```apply_style_range(start_row: int, start_col: int, end_row: int, end_col: int, style: Dict[str, Any])```
Applies a style to a range of cells.

#### ```auto_fit_columns()```
Auto-fits all columns in the active sheet.

#### ```merge_cells(start_row: int, start_col: int, end_row: int, end_col: ```int)
Merges a range of cells.

#### ```insert_image(row: int, col: int, image_path: str)```
Inserts an image into the worksheet.

#### ```add_comment(row: int, col: int, text: str)```
Adds a comment to a cell.

This documentation provides a comprehensive guide to using the ExcelHelper library. It covers all the main functionalities, provides examples, and includes an API reference for quick lookup of method signatures and parameters.