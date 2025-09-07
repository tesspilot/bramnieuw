#!/usr/bin/env python3
import openpyxl
import pandas as pd
import streamlit as st
from openpyxl.utils import get_column_letter
import numpy as np
from copy import deepcopy

class ExcelEditor:
    def __init__(self, filename):
        self.filename = filename
        self.workbook = openpyxl.load_workbook(filename, data_only=False)
        self.workbook_values = openpyxl.load_workbook(filename, data_only=True)
        
    def get_resultaat_optim_data(self):
        """Extract structured scenario data from Resultaat optim sheet."""
        sheet = self.workbook_values['Resultaat optim.']
        
        # Define the structure based on the data layout
        scenarios = []
        
        # Headers are in row 1: None, None, 'Laag', 'Hoog', 'Monument laag', 'Monument hoog'
        headers = ['Scenario Type', 'Metric', 'Laag', 'Hoog', 'Monument laag', 'Monument hoog']
        
        # Find scenario sections (they start with numbers like 1, 2, 3)
        scenario_rows = []
        for row in range(1, sheet.max_row + 1):
            cell_value = sheet.cell(row=row, column=1).value
            if isinstance(cell_value, (int, float)) and cell_value > 0:
                scenario_rows.append(row)
        
        # Extract data for each scenario
        for i, start_row in enumerate(scenario_rows):
            scenario_num = sheet.cell(row=start_row, column=1).value
            scenario_name = sheet.cell(row=start_row, column=2).value
            
            # Get the next few rows for this scenario
            end_row = scenario_rows[i + 1] if i + 1 < len(scenario_rows) else min(start_row + 10, sheet.max_row + 1)
            
            scenario_data = {
                'scenario_number': int(scenario_num),
                'scenario_name': scenario_name,
                'metrics': {}
            }
            
            # Extract metrics for this scenario
            for row in range(start_row, end_row):
                metric_name = sheet.cell(row=row, column=2).value
                if metric_name and isinstance(metric_name, str) and metric_name not in ['Scenario combi', 'Scenario klein', 'Scenario groot']:
                    # Get values for each column (Laag, Hoog, Monument laag, Monument hoog)
                    values = {}
                    for col in range(3, 7):  # Columns C to F
                        cell_value = sheet.cell(row=row, column=col).value
                        col_header = ['Laag', 'Hoog', 'Monument laag', 'Monument hoog'][col-3]
                        values[col_header] = cell_value
                    
                    scenario_data['metrics'][metric_name] = values
            
            if scenario_data['metrics']:  # Only add if we found metrics
                scenarios.append(scenario_data)
        
        return scenarios
    
    def format_value(self, value, metric_name):
        """Format values based on metric type."""
        if value is None:
            return "-"
        
        if isinstance(value, (int, float)):
            if 'yield' in metric_name.lower():
                return f"{value:.2%}"
            elif 'huur' in metric_name.lower() and 'investering' in metric_name.lower():
                return f"{value:.1%}"
            elif any(keyword in metric_name.lower() for keyword in ['huur', 'resultaat', 'kosten']):
                return f"€{value:,.0f}"
            else:
                return f"{value:,.0f}"
        return str(value)
    
    def create_scenario_dataframe(self, scenarios):
        """Create a structured DataFrame for display."""
        rows = []
        
        for scenario in scenarios:
            # Add scenario header
            scenario_row = {
                'Scenario': f"{scenario['scenario_number']} - {scenario['scenario_name']}",
                'Metric': '',
                'Laag': '',
                'Hoog': '',
                'Monument laag': '',
                'Monument hoog': ''
            }
            rows.append(scenario_row)
            
            # Add metrics for this scenario
            for metric_name, values in scenario['metrics'].items():
                metric_row = {
                    'Scenario': '',
                    'Metric': metric_name,
                    'Laag': self.format_value(values.get('Laag'), metric_name),
                    'Hoog': self.format_value(values.get('Hoog'), metric_name),
                    'Monument laag': self.format_value(values.get('Monument laag'), metric_name),
                    'Monument hoog': self.format_value(values.get('Monument hoog'), metric_name)
                }
                rows.append(metric_row)
            
            # Add empty row for spacing
            rows.append({col: '' for col in scenario_row.keys()})
        
        return pd.DataFrame(rows)
    
    def get_editable_cells(self, sheet_name):
        """Get list of cells that can be edited (non-formula cells)."""
        sheet = self.workbook[sheet_name]
        editable_cells = []
        
        for row in range(1, min(sheet.max_row + 1, 51)):  # First 50 rows
            for col in range(1, sheet.max_column + 1):
                cell = sheet.cell(row=row, column=col)
                if cell.value is not None and not (isinstance(cell.value, str) and cell.value.startswith('=')):
                    editable_cells.append({
                        'cell': f"{get_column_letter(col)}{row}",
                        'row': row,
                        'col': col,
                        'value': cell.value,
                        'formatted': self.format_value(cell.value, 'general')
                    })
        
        return editable_cells
    
    def update_cell_value(self, sheet_name, row, col, new_value):
        """Update a cell value and recalculate."""
        try:
            # Update the cell
            sheet = self.workbook[sheet_name]
            
            # Convert string to appropriate type
            if isinstance(new_value, str):
                try:
                    if '.' in new_value or 'e' in new_value.lower():
                        new_value = float(new_value)
                    else:
                        new_value = int(new_value)
                except ValueError:
                    pass  # Keep as string
            
            sheet.cell(row=row, column=col).value = new_value
            
            # Save and reload to get recalculated values
            temp_filename = "temp_" + self.filename
            self.workbook.save(temp_filename)
            
            # Reload with calculated values
            self.workbook_values = openpyxl.load_workbook(temp_filename, data_only=True)
            
            return True, "Cell updated successfully"
        except Exception as e:
            return False, f"Error updating cell: {str(e)}"
    
    def get_formula_dependencies(self, sheet_name, target_cell):
        """Find formulas that reference the target cell."""
        sheet = self.workbook[sheet_name]
        dependencies = []
        
        for row in range(1, sheet.max_row + 1):
            for col in range(1, sheet.max_column + 1):
                cell = sheet.cell(row=row, column=col)
                if cell.value and isinstance(cell.value, str) and cell.value.startswith('='):
                    if target_cell in cell.value:
                        dependencies.append({
                            'cell': f"{get_column_letter(col)}{row}",
                            'formula': cell.value,
                            'calculated': self.workbook_values[sheet_name].cell(row=row, column=col).value
                        })
        
        return dependencies

# Streamlit session state management
if 'excel_editor' not in st.session_state:
    st.session_state.excel_editor = None