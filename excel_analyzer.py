#!/usr/bin/env python3
import openpyxl
import pandas as pd
from openpyxl.utils import get_column_letter
import json

class ExcelAnalyzer:
    def __init__(self, filename):
        self.filename = filename
        self.workbook = openpyxl.load_workbook(filename, data_only=False)
        self.workbook_values = openpyxl.load_workbook(filename, data_only=True)
    
    def get_all_sheets_info(self):
        """Get comprehensive information about all sheets."""
        sheets_info = {}
        
        for sheet_name in self.workbook.sheetnames:
            sheet = self.workbook[sheet_name]
            sheet_values = self.workbook_values[sheet_name]
            
            # Get sheet dimensions
            max_row = sheet.max_row
            max_col = sheet.max_column
            
            # Extract data with formulas and calculated values
            data = []
            formulas = []
            values = []
            
            for row in range(1, min(max_row + 1, 51)):  # Limit to first 50 rows for display
                row_data = []
                row_formulas = []
                row_values = []
                
                for col in range(1, max_col + 1):
                    cell = sheet.cell(row=row, column=col)
                    cell_value = sheet_values.cell(row=row, column=col)
                    
                    # Get raw value, formula, and calculated value
                    raw_value = cell.value
                    calculated_value = cell_value.value
                    
                    row_data.append(raw_value)
                    row_values.append(calculated_value)
                    
                    # Check if cell contains formula
                    if raw_value and isinstance(raw_value, str) and raw_value.startswith('='):
                        row_formulas.append({
                            'cell': f"{get_column_letter(col)}{row}",
                            'formula': raw_value,
                            'calculated': calculated_value
                        })
                
                data.append(row_data)
                values.append(row_values)
                if row_formulas:
                    formulas.extend(row_formulas)
            
            sheets_info[sheet_name] = {
                'dimensions': f"{max_row} rows x {max_col} columns",
                'data': data,
                'calculated_values': values,
                'formulas': formulas
            }
        
        return sheets_info
    
    def get_key_metrics(self):
        """Extract key business metrics from the optimization results."""
        try:
            sheet = self.workbook_values['Resultaat optim.']
            metrics = {}
            
            # Try to find key metrics (adjust based on actual structure)
            for row in range(1, min(sheet.max_row + 1, 30)):
                for col in range(1, min(sheet.max_column + 1, 7)):
                    cell_value = sheet.cell(row=row, column=col).value
                    if cell_value and isinstance(cell_value, str):
                        # Look for key metrics
                        if 'yield' in cell_value.lower():
                            # Get values from adjacent columns
                            for i in range(2, 7):
                                val = sheet.cell(row=row, column=col+i).value
                                if val is not None:
                                    metrics[f"Yield_{get_column_letter(col+i)}"] = val
                        elif 'stichtingskosten' in cell_value.lower():
                            for i in range(2, 7):
                                val = sheet.cell(row=row, column=col+i).value
                                if val is not None:
                                    metrics[f"Stichtingskosten_{get_column_letter(col+i)}"] = val
            
            return metrics
        except Exception as e:
            return {"error": str(e)}

def main():
    analyzer = ExcelAnalyzer("Rdam (1).xlsx")
    
    print("=== COMPREHENSIVE EXCEL ANALYSIS ===\n")
    
    # Get all sheets info
    sheets_info = analyzer.get_all_sheets_info()
    
    for sheet_name, info in sheets_info.items():
        print(f"📊 SHEET: {sheet_name}")
        print(f"   Dimensions: {info['dimensions']}")
        print(f"   Formulas found: {len(info['formulas'])}")
        
        if info['formulas']:
            print("   📈 Key Formulas:")
            for formula in info['formulas'][:5]:  # Show first 5 formulas
                print(f"      {formula['cell']}: {formula['formula']}")
                if formula['calculated'] is not None:
                    print(f"         → Calculated: {formula['calculated']}")
        
        print("   📋 Data Preview (first 5 rows):")
        for i, (raw_row, calc_row) in enumerate(zip(info['data'][:5], info['calculated_values'][:5])):
            print(f"      Row {i+1} (Raw): {raw_row[:6]}...")  # First 6 columns
            if raw_row != calc_row:
                print(f"      Row {i+1} (Calc): {calc_row[:6]}...")
        print()
    
    # Extract key metrics
    print("🔍 KEY METRICS:")
    metrics = analyzer.get_key_metrics()
    for key, value in metrics.items():
        print(f"   {key}: {value}")
    
    # Save detailed analysis to JSON
    with open('excel_analysis.json', 'w', encoding='utf-8') as f:
        json.dump(sheets_info, f, indent=2, default=str)
    print("\n💾 Detailed analysis saved to 'excel_analysis.json'")

if __name__ == "__main__":
    main()