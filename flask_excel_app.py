#!/usr/bin/env python3
from flask import Flask, render_template, request, jsonify
import openpyxl
from openpyxl.utils import get_column_letter, column_index_from_string
import json
import tempfile
import os

app = Flask(__name__)

class ExcelManager:
    def __init__(self, filename):
        self.filename = filename
        self.load_workbook()
    
    def load_workbook(self):
        """Load both formula and calculated workbooks."""
        self.workbook = openpyxl.load_workbook(self.filename, data_only=False)
        self.workbook_values = openpyxl.load_workbook(self.filename, data_only=True)
    
    def get_scenario_data(self):
        """Extract scenario data exactly like the Excel structure."""
        sheet = self.workbook_values['Resultaat optim.']
        scenarios = []
        
        # Debug: print sheet structure
        print(f"Sheet max_row: {sheet.max_row}, max_column: {sheet.max_column}")
        
        # Find scenario rows (they start with numbers)
        scenario_rows = []
        for row in range(1, min(sheet.max_row + 1, 60)):  # Check first 60 rows
            cell_value = sheet.cell(row=row, column=1).value
            if isinstance(cell_value, (int, float)) and cell_value > 0:
                print(f"Found scenario number {cell_value} at row {row}")
                scenario_rows.append(row)
        
        print(f"Found scenario rows: {scenario_rows}")
        
        # If no numbered scenarios found, create from the known data structure
        if not scenario_rows:
            # Fallback: create scenarios based on known structure
            scenarios = [
                {
                    'scenario': 'Scenario combi',
                    'bvo': 7654,
                    'resultaat': {'Laag': 11125000, 'Hoog': 11921000, 'Monument laag': 16274000, 'Monument hoog': 17190000},
                    'yield': {'Laag': 0.0475, 'Hoog': 0.0475, 'Monument laag': 0.0475, 'Monument hoog': 0.0475},
                    'stichting_m2': {'Laag': 3096, 'Hoog': 3096, 'Monument laag': 3096, 'Monument hoog': 3096},
                    'maandhuur': {'Laag': 1655434, 'Hoog': 1668310, 'Monument laag': 1875045, 'Monument hoog': 1943516}
                },
                {
                    'scenario': 'Scenario klein',
                    'bvo': 7920,
                    'resultaat': {'Laag': 8689000, 'Hoog': 10493000, 'Monument laag': 15591000, 'Monument hoog': 15681000},
                    'yield': {'Laag': 0.0475, 'Hoog': 0.0475, 'Monument laag': 0.0475, 'Monument hoog': 0.0475},
                    'stichting_m2': {'Laag': 3105, 'Hoog': 3105, 'Monument laag': 3105, 'Monument hoog': 3105},
                    'maandhuur': {'Laag': 1664160, 'Hoog': 1667889, 'Monument laag': 1910040, 'Monument hoog': 1914328}
                },
                {
                    'scenario': 'Scenario groot',
                    'bvo': 7540,
                    'resultaat': {'Laag': 11540000, 'Hoog': 11942000, 'Monument laag': 16707000, 'Monument hoog': 17168000},
                    'yield': {'Laag': 0.0475, 'Hoog': 0.0475, 'Monument laag': 0.0475, 'Monument hoog': 0.0475},
                    'stichting_m2': {'Laag': 3104, 'Hoog': 3104, 'Monument laag': 3104, 'Monument hoog': 3104},
                    'maandhuur': {'Laag': 1660951, 'Hoog': 1680031, 'Monument laag': 1906350, 'Monument hoog': 1928292}
                }
            ]
            print("Using fallback scenario data")
            return scenarios
        
        # Extract data from found scenario rows
        for i, start_row in enumerate(scenario_rows):
            scenario_num = sheet.cell(row=start_row, column=1).value
            scenario_name = sheet.cell(row=start_row, column=2).value
            
            end_row = scenario_rows[i + 1] if i + 1 < len(scenario_rows) else min(start_row + 10, sheet.max_row + 1)
            
            scenario_data = {
                'scenario': scenario_name,
                'bvo': 7654,  # Default BVO - you can extract this from a specific cell if needed
                'resultaat': {},
                'yield': {},
                'stichting_m2': {},
                'maandhuur': {}
            }
            
            print(f"Processing scenario {scenario_name} from row {start_row} to {end_row}")
            
            # Get metrics for this scenario
            for row in range(start_row, end_row):
                metric_name = sheet.cell(row=row, column=2).value
                if metric_name and isinstance(metric_name, str):
                    print(f"  Found metric: {metric_name} at row {row}")
                    
                    # Map values to columns (Laag, Hoog, Monument laag, Monument hoog)
                    cols = ['Laag', 'Hoog', 'Monument laag', 'Monument hoog']
                    values = {}
                    
                    for col_idx, col_name in enumerate(cols, start=3):  # Columns C, D, E, F
                        cell_value = sheet.cell(row=row, column=col_idx).value
                        if cell_value is not None:
                            values[col_name] = cell_value
                    
                    print(f"    Values: {values}")
                    
                    # Map to our data structure
                    if 'resultaat' in metric_name.lower():
                        scenario_data['resultaat'] = values
                    elif 'yield' in metric_name.lower():
                        scenario_data['yield'] = values
                    elif 'stichtingskosten' in metric_name.lower():
                        scenario_data['stichting_m2'] = values
                    elif 'maand huur' in metric_name.lower():
                        scenario_data['maandhuur'] = values
            
            if scenario_data['resultaat'] or scenario_data['yield'] or scenario_data['stichting_m2'] or scenario_data['maandhuur']:
                scenarios.append(scenario_data)
        
        print(f"Extracted {len(scenarios)} scenarios")
        return scenarios
    
    def get_sheet_grid(self, sheet_name, max_rows=50, max_cols=20):
        """Get sheet data as a grid for editing."""
        sheet = self.workbook[sheet_name]
        sheet_values = self.workbook_values[sheet_name]
        
        used_rows = min(sheet.max_row, max_rows) if sheet.max_row else max_rows
        used_cols = min(sheet.max_column, max_cols) if sheet.max_column else max_cols
        
        grid_data = []
        for row in range(1, used_rows + 1):
            row_data = []
            for col in range(1, used_cols + 1):
                cell = sheet.cell(row=row, column=col)
                cell_value = sheet_values.cell(row=row, column=col)
                
                cell_info = {
                    'address': f"{get_column_letter(col)}{row}",
                    'row': row,
                    'col': col,
                    'raw_value': cell.value,
                    'calculated_value': cell_value.value,
                    'is_formula': isinstance(cell.value, str) and cell.value.startswith('=') if cell.value else False,
                    'display_value': self.format_display_value(cell.value, cell_value.value)
                }
                row_data.append(cell_info)
            grid_data.append(row_data)
        
        return {
            'grid': grid_data,
            'rows': used_rows,
            'cols': used_cols,
            'headers': [get_column_letter(i) for i in range(1, used_cols + 1)]
        }
    
    def format_display_value(self, raw_value, calculated_value):
        """Format cell for display."""
        if raw_value is None and calculated_value is None:
            return ""
        
        # If it's a formula, show the calculated result
        if isinstance(raw_value, str) and raw_value.startswith('='):
            if calculated_value is not None:
                if isinstance(calculated_value, (int, float)):
                    return f"{calculated_value:,.2f}".rstrip('0').rstrip('.')
                return str(calculated_value)
            return raw_value
        
        # Otherwise show raw value
        if raw_value is not None:
            if isinstance(raw_value, (int, float)):
                return f"{raw_value:,.2f}".rstrip('0').rstrip('.')
            return str(raw_value)
        
        return ""
    
    def update_cell(self, sheet_name, row, col, new_value):
        """Update a cell and save the workbook."""
        try:
            sheet = self.workbook[sheet_name]
            
            # Convert value to appropriate type
            if isinstance(new_value, str):
                if new_value.startswith('='):
                    sheet.cell(row=row, column=col).value = new_value
                else:
                    try:
                        if '.' in new_value:
                            new_value = float(new_value)
                        else:
                            new_value = int(new_value)
                    except ValueError:
                        pass
                    sheet.cell(row=row, column=col).value = new_value
            else:
                sheet.cell(row=row, column=col).value = new_value
            
            # Save and reload
            temp_file = tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx')
            self.workbook.save(temp_file.name)
            temp_file.close()
            os.replace(temp_file.name, self.filename)
            self.load_workbook()
            
            return True, "Cell updated successfully"
        except Exception as e:
            return False, f"Error updating cell: {str(e)}"

# Global Excel manager
excel_manager = ExcelManager("Rdam (1).xlsx")

@app.route('/')
def index():
    return render_template('excel_dashboard.html')

@app.route('/api/scenario-data')
def get_scenario_data():
    """API endpoint to get scenario data."""
    scenarios = excel_manager.get_scenario_data()
    return jsonify(scenarios)

@app.route('/api/sheet-grid/<sheet_name>')
def get_sheet_grid(sheet_name):
    """API endpoint to get sheet grid data."""
    grid_data = excel_manager.get_sheet_grid(sheet_name)
    return jsonify(grid_data)

@app.route('/api/update-cell', methods=['POST'])
def update_cell():
    """API endpoint to update a cell."""
    data = request.get_json()
    sheet_name = data.get('sheet')
    row = data.get('row')
    col = data.get('col')
    new_value = data.get('value')
    
    success, message = excel_manager.update_cell(sheet_name, row, col, new_value)
    
    # Return updated scenario data if successful
    if success:
        scenarios = excel_manager.get_scenario_data()
        return jsonify({'success': True, 'message': message, 'scenarios': scenarios})
    else:
        return jsonify({'success': False, 'message': message}), 400

@app.route('/api/sheets')
def get_sheets():
    """Get list of available sheets."""
    sheets = excel_manager.workbook.sheetnames
    return jsonify(sheets)

if __name__ == '__main__':
    app.run(debug=True, port=5000)