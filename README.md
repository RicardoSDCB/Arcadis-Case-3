# Environmental Measurement Data Processor

This project is a Python application that reads environmental measurement data from an Excel file, restructures the dataset using Pandas, and generates a standardized output Excel file.

The script also includes a graphical file selector for easier execution.

---

## Purpose

The system performs the following tasks:

- Reads measurement data from an Excel worksheet
- Combines separate date and time columns into a single datetime field
- Normalizes measurement parameters (unpivot process)
- Sorts data by date (ignoring time) and location
- Adds parameter units
- Adds task code information from a reference worksheet
- Exports a structured Excel file ready for reporting

---

## Technologies Used

- Python
- pandas
- openpyxl
- tkinter

---

## Functions Overview

### `table(ws)`

Extracts raw measurement data from the worksheet and builds a structured dictionary.

**Responsibilities:**
- Dynamically reads column headers
- Identifies the measurement date column
- Combines date and time into a single datetime value
- Stores all extracted values into a dictionary

Returns:
- Dictionary ready to be converted into a DataFrame

---

### `new_table(table)`

Transforms and normalizes the extracted data using Pandas.

**Responsibilities:**
- Converts the dictionary into a DataFrame
- Unpivots parameter columns into rows (melt operation)
- Reorders columns for final structure
- Sorts records by date only (ignores time)
- Returns a cleaned and structured DataFrame

Returns:
- Sorted Pandas DataFrame

---

### `create_xslx_table(table, path)`

Creates and enriches the final Excel output file.

**Responsibilities:**
- Exports the DataFrame to Excel (`teste.xlsx`)
- Inserts a new column for parameter units
- Assigns units based on parameter type
- Adds a task code from the `Cadastro` worksheet
- Saves the final Excel file

Returns:
- Workbook
- Worksheet
- Output file name

---

### `formating_table(tuple)`

Applies automatic formatting adjustments to the generated Excel file.

**Responsibilities:**
- Automatically adjusts column widths
- Saves the formatted Excel file

---

### `select_excel_file()`

Opens a file selection dialog window.

**Responsibilities:**
- Opens system file explorer
- Filters for Excel files (.xlsx, .xls)
- Returns selected file path

---

## Required Excel Structure

The selected Excel file must contain the following worksheets:

- `EZMtp` (measurement data)
- `Cadastro` (reference data)

The script depends on these exact worksheet names.

---

## How to Run the Script

### Requirements

- Python 3.8 or higher
- Required libraries:
  - pandas
  - openpyxl
  - tkinter (usually included with Python)

Install dependencies if needed:

```bash
pip install pandas openpyxl
```

---

## Execution

Run the script:

```bash
python your_script_name.py
```

A file selection window will open.

1. Select your Excel input file.
2. The script will process the data automatically.
3. A file named `teste.xlsx` will be generated.

---

## Output

The generated Excel file contains:

- Location code
- Parameter code
- Parameter value
- Parameter unit
- Measurement method
- Measurement date
- Remark
- Task code

The file is structured and sorted for analysis or reporting.

---

## Notes

- The script overwrites `teste.xlsx` if it already exists.
- Worksheet names must match exactly (`EZMtp`, `Cadastro`).
- Date and time values must be valid for proper processing.
