#!/usr/bin/env python3
import openpyxl
import pandas as pd

def read_xlsx_file(filename):
    """Read and display Excel file contents using openpyxl and pandas."""
    
    # Method 1: Using openpyxl directly
    print(f"=== Reading {filename} with openpyxl ===")
    workbook = openpyxl.load_workbook(filename)
    
    print(f"Worksheets: {workbook.sheetnames}")
    
    for sheet_name in workbook.sheetnames:
        sheet = workbook[sheet_name]
        print(f"\n--- Sheet: {sheet_name} ---")
        print(f"Dimensions: {sheet.max_row} rows x {sheet.max_column} columns")
        
        # Display first few rows
        for i, row in enumerate(sheet.iter_rows(values_only=True), 1):
            if i <= 5:  # Show first 5 rows
                print(f"Row {i}: {row}")
            else:
                break
    
    # Method 2: Using pandas for easier data manipulation
    print(f"\n=== Reading {filename} with pandas ===")
    df = pd.read_excel(filename)
    print(f"Shape: {df.shape}")
    print("\nFirst 5 rows:")
    print(df.head())
    
    print("\nColumn info:")
    print(df.info())
    
    return df

if __name__ == "__main__":
    filename = "Rdam (1).xlsx"
    df = read_xlsx_file(filename)