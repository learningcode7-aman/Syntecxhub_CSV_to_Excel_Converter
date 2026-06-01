# CSV to Excel Converter

A simple Python utility that converts CSV files into Excel (`.xlsx`) format with basic data cleaning and formatting features.

## Features

* Convert CSV files to Excel format
* Handle missing values automatically
* Parse date columns
* Rename column headers
* Strip extra whitespace from text fields
* Logging for better tracking and debugging
* Automatic Excel column width adjustment
* Command-line interface using `argparse`
* Error handling for invalid or missing files

---

## Technologies Used

* Python
* Pandas
* OpenPyXL

---

## Project Structure

```text
csv_to_excel.py   # Main Python script
Sample_data.csv       # Sample CSV file
Sample_output.xlsx      # Generated Excel file
```

---

## Installation

Install required libraries:

```bash
pip install pandas openpyxl
```

---

## Usage

Basic usage:

```bash
python csv_to_excel.py -i Sample_data.csv
```

Custom output file:

```bash
python csv_to_excel.py -i Sample_data.csv -o report.xlsx
```

Fill missing values:

```bash
python csv_to_excel.py -i Sample_data.csv --fill-missing N/A
```

Parse date columns:

```bash
python csv_to_excel.py -i Sample_data.csv --date-columns doj
```

---

## Example Output

```text
2026-06-02 00:47:15,711 [INFO] Reading CSV: Sample_data.csv
2026-06-02 00:47:15,734 [INFO] Loaded 15 rows * 6 columns
2026-06-02 00:47:15,742 [INFO] Filling 5 missing value(s) with 'N/A'
2026-06-02 00:47:15,750 [INFO] Renamed columns: {'emp_id': 'Employee ID', 'dept': 'Department', 'doj': 'Date of Joining', 'sal': 'Salary'}
2026-06-02 00:47:15,764 [INFO] Exporting to: Sample_output.xlsx
2026-06-02 00:47:16,254 [INFO] Done
2026-06-02 00:47:16,254 [INFO] Saved -> Sample_output.xlsx
```

---

## Learning Outcomes

This project helped in understanding:

* File handling in Python
* Data cleaning with Pandas
* Excel file generation
* Command-line arguments
* Logging and debugging
* Exception handling
* Data formatting using OpenPyXL

---

## Author

Aman Shaik
