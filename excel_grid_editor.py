#!/usr/bin/env python3
import streamlit as st
import pandas as pd
import openpyxl
from openpyxl.utils import get_column_letter, column_index_from_string
import numpy as np
from io import BytesIO
import tempfile
import os

class ExcelGridEditor:
    def __init__(self, filename):
        self.filename = filename
        self.load_workbook()
    
    def load_workbook(self):
        """Load both formula and calculated workbooks."""
        self.workbook = openpyxl.load_workbook(self.filename, data_only=False)
        self.workbook_values = openpyxl.load_workbook(self.filename, data_only=True)
    
    def get_sheet_as_grid(self, sheet_name, max_rows=50, max_cols=20):
        """Get sheet data as a grid exactly like Excel."""
        sheet = self.workbook[sheet_name]
        sheet_values = self.workbook_values[sheet_name]
        
        # Create grid data
        grid_data = []
        
        # Get actual used range
        used_rows = min(sheet.max_row, max_rows) if sheet.max_row else max_rows
        used_cols = min(sheet.max_column, max_cols) if sheet.max_column else max_cols
        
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
                    'display_value': self.format_cell_display(cell.value, cell_value.value)
                }
                row_data.append(cell_info)
            grid_data.append(row_data)
        
        return grid_data, used_rows, used_cols
    
    def format_cell_display(self, raw_value, calculated_value):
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
                    # It's a formula
                    sheet.cell(row=row, column=col).value = new_value
                else:
                    # Try to convert to number
                    try:
                        if '.' in new_value:
                            new_value = float(new_value)
                        else:
                            new_value = int(new_value)
                    except ValueError:
                        pass  # Keep as string
                    sheet.cell(row=row, column=col).value = new_value
            else:
                sheet.cell(row=row, column=col).value = new_value
            
            # Save to temporary file and reload
            temp_file = tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx')
            self.workbook.save(temp_file.name)
            temp_file.close()
            
            # Replace original file
            os.replace(temp_file.name, self.filename)
            
            # Reload workbooks
            self.load_workbook()
            
            return True, "Cell updated successfully"
        except Exception as e:
            return False, f"Error updating cell: {str(e)}"
    
    def create_editable_dataframe(self, grid_data, used_rows, used_cols):
        """Create a pandas DataFrame for display with proper indexing."""
        # Create column headers (A, B, C, etc.)
        columns = [get_column_letter(col) for col in range(1, used_cols + 1)]
        
        # Create data matrix
        data_matrix = []
        for row_data in grid_data:
            row_values = [cell['display_value'] for cell in row_data]
            data_matrix.append(row_values)
        
        # Create DataFrame
        df = pd.DataFrame(data_matrix, columns=columns)
        df.index = range(1, used_rows + 1)  # 1-based row indexing like Excel
        df.index.name = "Row"
        
        return df
    
    def get_cell_info(self, sheet_name, row, col):
        """Get detailed information about a specific cell."""
        sheet = self.workbook[sheet_name]
        sheet_values = self.workbook_values[sheet_name]
        
        cell = sheet.cell(row=row, column=col)
        cell_value = sheet_values.cell(row=row, column=col)
        
        return {
            'address': f"{get_column_letter(col)}{row}",
            'raw_value': cell.value,
            'calculated_value': cell_value.value,
            'is_formula': isinstance(cell.value, str) and cell.value.startswith('=') if cell.value else False,
            'formula': cell.value if isinstance(cell.value, str) and cell.value.startswith('=') else None
        }

def render_excel_grid(editor, sheet_name):
    """Render an Excel-like grid interface."""
    st.subheader(f"📊 {sheet_name} - Excel Grid View")
    
    # Get grid data
    grid_data, used_rows, used_cols = editor.get_sheet_as_grid(sheet_name)
    
    # Create editable DataFrame
    df = editor.create_editable_dataframe(grid_data, used_rows, used_cols)
    
    # Display the grid
    st.markdown("**Excel-like Grid (Click on any cell to edit):**")
    
    # Use data_editor for inline editing
    edited_df = st.data_editor(
        df,
        use_container_width=True,
        hide_index=False,
        num_rows="fixed",
        height=min(600, (used_rows + 2) * 35),  # Dynamic height
        key=f"excel_grid_{sheet_name}"
    )
    
    # Check for changes and update Excel
    if not edited_df.equals(df):
        st.write("🔄 **Changes detected - updating Excel file...**")
        
        # Find changed cells
        changes_made = False
        for row_idx, row in edited_df.iterrows():
            excel_row = int(row_idx)  # Convert back to Excel row number
            for col_name, new_value in row.items():
                excel_col = column_index_from_string(col_name)
                old_value = df.loc[row_idx, col_name]
                
                if str(new_value) != str(old_value):
                    success, message = editor.update_cell(sheet_name, excel_row, excel_col, new_value)
                    if success:
                        st.success(f"✅ Updated {col_name}{excel_row}: {old_value} → {new_value}")
                        changes_made = True
                    else:
                        st.error(f"❌ Failed to update {col_name}{excel_row}: {message}")
        
        if changes_made:
            st.info("🔄 Excel file updated! Refreshing data...")
            st.rerun()
    
    # Cell inspector
    st.markdown("---")
    st.subheader("🔍 Cell Inspector")
    
    col1, col2 = st.columns(2)
    with col1:
        inspect_col = st.selectbox("Column:", [get_column_letter(i) for i in range(1, used_cols + 1)])
    with col2:
        inspect_row = st.number_input("Row:", min_value=1, max_value=used_rows, value=1)
    
    if st.button("Inspect Cell"):
        cell_info = editor.get_cell_info(sheet_name, inspect_row, column_index_from_string(inspect_col))
        
        st.write(f"**Cell {cell_info['address']}:**")
        if cell_info['is_formula']:
            st.code(f"Formula: {cell_info['formula']}", language="excel")
            st.write(f"**Calculated Result:** {cell_info['calculated_value']}")
        else:
            st.write(f"**Value:** {cell_info['raw_value']}")
            st.write(f"**Type:** {type(cell_info['raw_value']).__name__}")

# Initialize session state
if 'excel_grid_editor' not in st.session_state:
    st.session_state.excel_grid_editor = None