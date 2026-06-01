import argparse
import logging
import sys
from pathlib import Path

import pandas as pd

logging.basicConfig(level = logging.INFO, format = "%(asctime)s [%(levelname)s] %(message)s",
                    handlers = [logging.StreamHandler(sys.stdout)],)
log = logging.getLogger(__name__)

COLUMN_RENAMES = {
    "emp_id" : "Employee ID",
    "dept" : "Department",
    "doj" : "Date of Joining", 
    "sal" : "Salary",
}

def parse_args():
    parser = argparse.ArgumentParser(description = "CSV -> Excel Converter")
    parser.add_argument("-i","--input", required=True, help = "Path to input CSV file")
    parser.add_argument("-o","--output", default=None, help = "Path for output .xlsx file")
    parser.add_argument("--fill-missing", default="N/A", help = "Value to fill missing cells with (default: empty string)",)
    parser.add_argument("--date-columns", nargs="*", default = [], help = "Column names to parse as dates (e.g. --date-columns order_date ship_date)",)
    return parser.parse_args()

def read_csv(path: str, date_cols: list) -> pd.DataFrame:
    log.info(f"Reading CSV: {path}")
    if Path(path).suffix.lower() != ".csv":
        log.error("Input file must be a CSV")
        sys.exit(1)
    try:
        df = pd.read_csv(path, parse_dates=date_cols if date_cols else False,)
        if df.empty:
            log.warning("CSV file is empty")
        log.info(f"Loaded {len(df)} rows * {len(df.columns)} columns")
        return df
    except FileNotFoundError:
        log.error(f"File not found: {path}")
        sys.exit(1)
    except Exception as e:
        log.error(f"Failed to read CSV: {e}")
        sys.exit(1)

def clean(df: pd.DataFrame, fill_value, date_cols: list) -> pd.DataFrame:
    missing = df.isnull().sum().sum()
    if missing:
        log.info(f"Filling {missing} missing value(s) with {fill_value!r}")
    df = df.fillna(fill_value)

    if COLUMN_RENAMES:
        df = df.rename(columns = COLUMN_RENAMES)
        log.info(f"Renamed columns: {COLUMN_RENAMES}")
    
    for col in date_cols:
        if col in df.columns:
            df[col] = pd.to_datetime(df[col], errors= "coerce").dt.date
            log.info(f"Parsed date column: {col}")
        else:
            log.warning(f"Date column not found in CSV: {col}")
                        
    str_cols = df.select_dtypes(include=["object", "string"]).columns
    df[str_cols] = df[str_cols].apply(lambda s: s.astype(str).str.strip())
    return df

def export(df: pd.DataFrame, output_path: str):
    log.info(f"Exporting to: {output_path}")
    try:
        with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
            df.to_excel(writer, index=False, sheet_name="Sheet1")
            worksheet = writer.sheets["Sheet1"]
            for column in worksheet.columns:
                max_length = 0
                column_letter = column[0].column_letter
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = max_length + 2
                worksheet.column_dimensions[column_letter].width = adjusted_width
        log.info("Done")
    except Exception as e:
        log.error(f"Failed to write Excel file: {e}")
        sys.exit(1)

def main():
    args = parse_args()
    input_path = args.input
    output_path = args.output or str(Path(input_path).with_suffix(".xlsx"))

    df = read_csv(input_path, args.date_columns)
    df = clean(df, args.fill_missing, args.date_columns)
    export(df, output_path)
    log.info(f"Saved -> {output_path}")

if __name__ == "__main__":
    main()   