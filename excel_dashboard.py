#!/usr/bin/env python3
import streamlit as st
import pandas as pd
import plotly.graph_objects as go
import plotly.express as px
from excel_analyzer import ExcelAnalyzer
from excel_editor import ExcelEditor
from excel_grid_editor import ExcelGridEditor, render_excel_grid
import json

# Page config
st.set_page_config(
    page_title="Rotterdam Europoint - Excel Dashboard",
    page_icon="🏢",
    layout="wide",
    initial_sidebar_state="expanded"
)

@st.cache_data
def load_excel_data():
    """Load and cache Excel data."""
    analyzer = ExcelAnalyzer("Rdam (1).xlsx")
    sheets_info = analyzer.get_all_sheets_info()
    key_metrics = analyzer.get_key_metrics()
    return sheets_info, key_metrics

def load_excel_editor():
    """Load Excel editor (not cached to allow real-time updates)."""
    return ExcelEditor("Rdam (1).xlsx")

def create_metrics_chart(metrics):
    """Create visualization for key metrics."""
    # Extract yield and cost data
    yield_data = {k.replace('Yield_', ''): v for k, v in metrics.items() if 'Yield' in k}
    cost_data = {k.replace('Stichtingskosten_', ''): v for k, v in metrics.items() if 'Stichtingskosten' in k}
    
    col1, col2 = st.columns(2)
    
    with col1:
        if yield_data:
            fig_yield = go.Figure(data=[
                go.Bar(x=list(yield_data.keys()), y=list(yield_data.values()),
                       text=[f"{v:.1%}" for v in yield_data.values()],
                       textposition='auto')
            ])
            fig_yield.update_layout(title="Yield per Scenario", yaxis_title="Yield (%)")
            fig_yield.update_traces(marker_color='lightgreen')
            st.plotly_chart(fig_yield, use_container_width=True)
    
    with col2:
        if cost_data:
            fig_cost = go.Figure(data=[
                go.Bar(x=list(cost_data.keys()), y=list(cost_data.values()),
                       text=[f"€{v:,.0f}" for v in cost_data.values()],
                       textposition='auto')
            ])
            fig_cost.update_layout(title="Stichtingskosten per m² BVO", yaxis_title="Cost (€)")
            fig_cost.update_traces(marker_color='lightcoral')
            st.plotly_chart(fig_cost, use_container_width=True)

def display_sheet_analysis(sheet_name, sheet_info):
    """Display detailed analysis for a specific sheet."""
    st.subheader(f"📊 {sheet_name}")
    
    col1, col2, col3 = st.columns(3)
    with col1:
        st.metric("Dimensions", sheet_info['dimensions'])
    with col2:
        st.metric("Formulas Found", len(sheet_info['formulas']))
    with col3:
        non_empty_cells = sum(1 for row in sheet_info['calculated_values'] 
                             for cell in row if cell is not None)
        st.metric("Non-empty Cells", non_empty_cells)
    
    # Show formulas if any
    if sheet_info['formulas']:
        st.write("### 📈 Key Formulas & Calculations")
        
        # Create expandable sections for formulas
        with st.expander(f"View all {len(sheet_info['formulas'])} formulas", expanded=False):
            for i, formula in enumerate(sheet_info['formulas']):
                col1, col2, col3 = st.columns([1, 2, 1])
                with col1:
                    st.code(formula['cell'], language=None)
                with col2:
                    st.code(formula['formula'], language=None)
                with col3:
                    if formula['calculated'] is not None:
                        if isinstance(formula['calculated'], (int, float)):
                            st.write(f"**{formula['calculated']:,.2f}**")
                        else:
                            st.write(f"**{formula['calculated']}**")
                    else:
                        st.write("*No value*")
                
                if i < len(sheet_info['formulas']) - 1:
                    st.divider()
    
    # Show data preview
    st.write("### 📋 Data Preview")
    
    # Convert to DataFrame for better display
    df_raw = pd.DataFrame(sheet_info['data'][:20])  # First 20 rows
    df_calc = pd.DataFrame(sheet_info['calculated_values'][:20])
    
    tab1, tab2 = st.tabs(["Raw Data (with formulas)", "Calculated Values"])
    
    with tab1:
        st.dataframe(df_raw, use_container_width=True, height=400)
    
    with tab2:
        st.dataframe(df_calc, use_container_width=True, height=400)

def main():
    st.title("🏢 Rotterdam Europoint - Excel Analysis Dashboard")
    st.markdown("---")
    
    # Load data
    try:
        sheets_info, key_metrics = load_excel_data()
    except Exception as e:
        st.error(f"Error loading Excel file: {e}")
        return
    
    # Sidebar
    st.sidebar.header("📑 Navigation")
    
    # Sheet selection
    sheet_options = ["Overview", "Scenario Analysis", "Excel Grid Editor"] + list(sheets_info.keys())
    selected_sheet = st.sidebar.selectbox("Select Sheet", sheet_options)
    
    if selected_sheet == "Overview":
        # Overview Dashboard
        st.header("📈 Project Overview")
        
        # Key metrics
        if key_metrics:
            st.subheader("Key Performance Indicators")
            create_metrics_chart(key_metrics)
            
            # Metrics table
            st.subheader("📊 Detailed Metrics")
            metrics_df = pd.DataFrame(list(key_metrics.items()), 
                                    columns=['Metric', 'Value'])
            metrics_df['Formatted Value'] = metrics_df.apply(
                lambda row: f"{row['Value']:.1%}" if 'Yield' in row['Metric'] 
                           else f"€{row['Value']:,.2f}" if isinstance(row['Value'], (int, float))
                           else str(row['Value']), axis=1
            )
            st.dataframe(metrics_df[['Metric', 'Formatted Value']], 
                        use_container_width=True, hide_index=True)
        
        # Sheets summary
        st.subheader("📋 Sheets Summary")
        summary_data = []
        for name, info in sheets_info.items():
            summary_data.append({
                'Sheet Name': name,
                'Dimensions': info['dimensions'],
                'Formulas': len(info['formulas']),
                'Has Data': 'Yes' if any(any(row) for row in info['data'][:5]) else 'No'
            })
        
        summary_df = pd.DataFrame(summary_data)
        st.dataframe(summary_df, use_container_width=True, hide_index=True)
        
        # Project info
        st.subheader("ℹ️ Project Information")
        st.info("**Project:** 25000 - ROTTERDAM - EUROPOINT  \n**Analysis Date:** June 12, 2025")
    
    elif selected_sheet == "Scenario Analysis":
        # Scenario Analysis Page
        st.header("🏗️ Scenario Analysis - Resultaat Optim")
        
        editor = load_excel_editor()
        scenarios = editor.get_resultaat_optim_data()
        
        if scenarios:
            # Create the structured dataframe
            df_scenarios = editor.create_scenario_dataframe(scenarios)
            
            st.subheader("📊 Scenario Comparison Table")
            st.markdown("*This table shows the key metrics for all scenarios from the Resultaat optim sheet*")
            
            # Display the dataframe with custom styling
            st.dataframe(
                df_scenarios,
                use_container_width=True,
                height=600,
                hide_index=True
            )
            
            # Create visualizations
            st.subheader("📈 Scenario Comparisons")
            
            # Extract numeric data for charts
            chart_data = []
            for scenario in scenarios:
                for metric, values in scenario['metrics'].items():
                    for col_name, value in values.items():
                        if isinstance(value, (int, float)) and value is not None:
                            chart_data.append({
                                'Scenario': f"{scenario['scenario_number']} - {scenario['scenario_name']}",
                                'Metric': metric,
                                'Column': col_name,
                                'Value': value
                            })
            
            if chart_data:
                chart_df = pd.DataFrame(chart_data)
                
                # Filter for specific metrics to chart
                key_metrics = ['resultaat', 'Yield', 'Maand huur']
                
                for metric in key_metrics:
                    if metric in chart_df['Metric'].values:
                        metric_data = chart_df[chart_df['Metric'] == metric]
                        
                        fig = go.Figure()
                        scenarios_list = metric_data['Scenario'].unique()
                        
                        for scenario in scenarios_list:
                            scenario_data = metric_data[metric_data['Scenario'] == scenario]
                            fig.add_trace(go.Bar(
                                name=scenario,
                                x=scenario_data['Column'],
                                y=scenario_data['Value'],
                                text=[f"{v:,.0f}" if 'resultaat' in metric or 'huur' in metric else f"{v:.2%}" 
                                     for v in scenario_data['Value']],
                                textposition='auto'
                            ))
                        
                        fig.update_layout(
                            title=f"{metric} Comparison",
                            xaxis_title="Scenario Type",
                            yaxis_title=metric,
                            barmode='group'
                        )
                        
                        st.plotly_chart(fig, use_container_width=True)
        else:
            st.error("Could not load scenario data from Resultaat optim sheet")
    
    elif selected_sheet == "Excel Grid Editor":
        # Excel Grid Editor Page
        st.header("📋 Excel Grid Editor")
        st.markdown("*Edit Excel data exactly as it appears in the spreadsheet*")
        
        # Initialize grid editor
        if 'grid_editor' not in st.session_state:
            st.session_state.grid_editor = ExcelGridEditor("Rdam (1).xlsx")
        
        # Sheet selection for grid editing
        grid_sheet = st.selectbox("Select sheet to edit in grid view:", list(sheets_info.keys()), key="grid_sheet_selector")
        
        if grid_sheet:
            # Render the Excel-like grid
            render_excel_grid(st.session_state.grid_editor, grid_sheet)
    
    elif selected_sheet == "Data Editor":
        # Data Editor Page
        st.header("✏️ Excel Data Editor")
        st.markdown("*Edit Excel values and see live calculations*")
        
        editor = load_excel_editor()
        
        # Sheet selection for editing
        edit_sheet = st.selectbox("Select sheet to edit:", list(sheets_info.keys()))
        
        if edit_sheet:
            st.subheader(f"📝 Editing: {edit_sheet}")
            
            # Get editable cells
            editable_cells = editor.get_editable_cells(edit_sheet)
            
            if editable_cells:
                # Create columns for the editor
                col1, col2 = st.columns([2, 3])
                
                with col1:
                    st.write("**Editable Cells:**")
                    
                    # Select cell to edit
                    cell_options = [f"{cell['cell']}: {cell['formatted']}" for cell in editable_cells]
                    selected_cell_idx = st.selectbox("Select cell to edit:", range(len(cell_options)), 
                                                    format_func=lambda x: cell_options[x])
                    
                    if selected_cell_idx is not None:
                        selected_cell = editable_cells[selected_cell_idx]
                        
                        st.write(f"**Current value:** {selected_cell['formatted']}")
                        
                        # Input for new value
                        new_value = st.text_input("New value:", value=str(selected_cell['value']))
                        
                        if st.button("Update Cell", type="primary"):
                            success, message = editor.update_cell_value(
                                edit_sheet, 
                                selected_cell['row'], 
                                selected_cell['col'], 
                                new_value
                            )
                            
                            if success:
                                st.success(message)
                                st.rerun()  # Refresh the page
                            else:
                                st.error(message)
                
                with col2:
                    st.write("**Formula Dependencies:**")
                    
                    # Show formulas that depend on the selected cell
                    if selected_cell_idx is not None:
                        selected_cell = editable_cells[selected_cell_idx]
                        dependencies = editor.get_formula_dependencies(edit_sheet, selected_cell['cell'])
                        
                        if dependencies:
                            for dep in dependencies[:10]:  # Show first 10
                                st.code(f"{dep['cell']}: {dep['formula']}")
                                st.write(f"→ Result: {dep['calculated']}")
                                st.divider()
                        else:
                            st.info("No formulas depend on this cell")
            else:
                st.info("No editable cells found in this sheet")
        
    else:
        # Individual sheet analysis
        if selected_sheet in sheets_info:
            display_sheet_analysis(selected_sheet, sheets_info[selected_sheet])
    
    # Footer
    st.markdown("---")
    st.markdown(
        "<div style='text-align: center; color: gray;'>"
        "Excel Analysis Dashboard | Rotterdam Europoint Project"
        "</div>", 
        unsafe_allow_html=True
    )

if __name__ == "__main__":
    main()