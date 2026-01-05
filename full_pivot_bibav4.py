import xlwings as xw
import pandas as pd
import numpy as np
import os
from pathlib import Path
import json
import subprocess
import time
from datetime import datetime

class MappingTableManager:
    """
    Manager class for handling remote mapping table storage and retrieval.
    """
    
    DEFAULT_MAPPING_PATH = r"C:\Users\ayaobama\Documents\AnthonySalesOps\Codebase\biba_analyzer\mapping\mapping.xlsx"
    
    def __init__(self, custom_path=None):
        self.mapping_path = custom_path if custom_path else self.DEFAULT_MAPPING_PATH
    
    def get_mapping_path(self):
        return self.mapping_path
    
    def load_mapping_data(self):
        if not os.path.exists(self.mapping_path):
            return self.create_default_mapping()
        
        try:
            mapping_df = pd.read_excel(self.mapping_path)
            return self.validate_mapping_structure(mapping_df)
        except Exception as e:
            print(f"Error loading mapping: {e}")
            return self.create_default_mapping()
    
    def validate_mapping_structure(self, df):
        expected_columns = ['COMPANY', 'SALES_MAP', 'DIST_SUB_VAR', 'INTERNAL_NOTES', 'Mapping']
        
        missing_columns = [col for col in expected_columns if col not in df.columns]
        if missing_columns:
            if len(df.columns) >= len(expected_columns):
                df.columns = expected_columns[:len(df.columns)]
        
        df['COMPANY'] = df['COMPANY'].astype(str).str.strip()
        df['Mapping'] = df['Mapping'].astype(str).str.strip()
        df = df.dropna(subset=['COMPANY', 'Mapping'])
        
        return df
    
    def create_default_mapping(self):
        default_mappings = [
            ('CISCO', 'John Smith', 'Direct', 'Major Account', 'NORAM'),
            ('DIGI INTERNATIONAL Inc.', 'Richard', 'Direct', 'Key Customer', 'NORAM'),
            ('INELTEK', 'Marie Dubois', 'Distributor', 'EMEA Dist', 'EMEA'),
        ]
        
        return pd.DataFrame(default_mappings, columns=[
            'COMPANY', 'SALES_MAP', 'DIST_SUB_VAR', 'INTERNAL_NOTES', 'Mapping'
        ])

def print_mapping_table(workbook=None, show_stats=True):
    """Print the current mapping table to console for review and control."""
    manager = MappingTableManager()
    mapping_df = manager.load_mapping_data()
    
    print(f"\nMAPPING TABLE")
    print("=" * 80)
    print(f"Source: {manager.get_mapping_path()}")
    print(f"Records: {len(mapping_df)}")
    print("-" * 80)
    
    pd.set_option('display.max_columns', None)
    pd.set_option('display.width', None)
    pd.set_option('display.max_colwidth', 30)
    
    print(mapping_df.to_string(index=True))
    print("=" * 80)
    
    return mapping_df

def execute_jupyter_helper(notebook_path="biba_helper_creator.ipynb", timeout=300):
    """
    Execute Jupyter notebook to create ALLDATAHELPERS sheet.
    
    Parameters:
    -----------
    notebook_path : str
        Path to the Jupyter notebook
    timeout : int
        Maximum time to wait for execution (seconds)
        
    Returns:
    --------
    bool
        True if successful, False otherwise
    """
    print(f"Executing Jupyter notebook: {notebook_path}")
    
    try:
        # Remove old status file
        status_file = Path("alldatahelpers_status.json")
        if status_file.exists():
            status_file.unlink()
        
        # Execute notebook using nbconvert
        cmd = [
            "jupyter", "nbconvert", 
            "--to", "notebook", 
            "--execute", 
            notebook_path,
            "--output", "executed_helper.ipynb"
        ]
        
        print("Starting Jupyter execution...")
        result = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout)
        
        if result.returncode == 0:
            print("Jupyter notebook executed successfully")
            
            # Wait for status file
            max_wait = 10
            for i in range(max_wait):
                if status_file.exists():
                    break
                time.sleep(1)
            
            # Check status
            if status_file.exists():
                with open(status_file, 'r') as f:
                    status = json.load(f)
                
                if status.get('created', False):
                    print(f"ALLDATAHELPERS created with {status.get('rows', 0)} rows")
                    return True
                else:
                    print(f"Error in notebook: {status.get('error', 'Unknown error')}")
                    return False
            else:
                print("Status file not found after execution")
                return False
        else:
            print(f"Jupyter execution failed: {result.stderr}")
            return False
            
    except subprocess.TimeoutExpired:
        print(f"Jupyter execution timed out after {timeout} seconds")
        return False
    except Exception as e:
        print(f"Error executing Jupyter notebook: {e}")
        return False

def execute_python_helper_fallback(workbook=None):
    """
    Fallback: Execute helper creation directly in Python if Jupyter fails.
    """
    print("Using Python fallback for helper creation...")
    
    try:
        if workbook is None:
            wb = xw.books.active
            print("Using active workbook")
        else:
            wb = workbook
            print(f"Using provided workbook: {wb.name}")
        
        # Get source data
        print("Reading source data from NEW_BIBA sheet...")
        source_data = wb.sheets['NEW_BIBA'].range('A1').expand('table').options(pd.DataFrame, header=1, index=False).value
        source_data.columns = source_data.columns.fillna('Unknown')
        print(f"Source data columns: {source_data.columns.tolist()}")
        
        # Load mapping table
        print("Loading mapping table...")
        manager = MappingTableManager()
        mapping_df = manager.load_mapping_data()
        print(f"Mapping table loaded with {len(mapping_df)} entries")
        
        # Basic processing
        processed_data = source_data.copy()
        
        # Apply region standardization
        print("Applying region standardization...")
        if 'Sales Office description' in processed_data.columns:
            processed_data['Region'] = processed_data['Sales Office description'].fillna('Unknown').apply(standardize_region_names)
        else:
            print("Warning: 'Sales Office description' column not found, using default region")
            processed_data['Region'] = 'Unknown'
        
        # Apply mappings from mapping table
        print("Applying customer mappings...")
        mapping_dict = dict(zip(mapping_df['COMPANY'], mapping_df['Mapping']))
        if 'Customer group' in processed_data.columns:
            processed_data['Region'] = processed_data['Customer group'].map(mapping_dict).fillna(processed_data['Region'])
        else:
            print("Warning: 'Customer group' column not found")
        
        # Load and apply ad-hoc mappings if they exist
        print("Checking for ad-hoc mappings...")
        try:
            adhoc_df = pd.read_csv('adhoc_mappings.csv')
            print(f"Found {len(adhoc_df)} ad-hoc mappings")
            if 'Customer group' in processed_data.columns:
                adhoc_dict = dict(zip(adhoc_df['Customer group'], adhoc_df['Region']))
                processed_data['Region'] = processed_data['Customer group'].map(adhoc_dict).fillna(processed_data['Region'])
        except FileNotFoundError:
            print("No ad-hoc mappings found, continuing with standard mappings")
        except Exception as e:
            print(f"Error applying ad-hoc mappings: {e}")
        
        # Replace TBD with Internal
        processed_data['Region'] = processed_data['Region'].replace('TBD', 'Internal')
        
        # Create billing columns
        print("Creating billing columns...")
        processed_data['NewBilled VS Backlog'] = processed_data.apply(
            lambda row: 'Billed' if (pd.notna(row.get('Billing Document')) and 
                                    str(row.get('Billing Document', '')) not in ['', 'N/A']) else 'Backlog', axis=1
        )
        
        processed_data['Billed Value'] = processed_data.apply(
            lambda row: row.get('Net Value in USD', 0) if row['NewBilled VS Backlog'] == 'Billed' else 0, axis=1
        )
        
        processed_data['NewBacklog Value'] = processed_data.apply(
            lambda row: row.get('Net Value in USD', 0) if row['NewBilled VS Backlog'] == 'Backlog' else 0, axis=1
        )
        
        processed_data['Total Value'] = processed_data['Billed Value'] + processed_data['NewBacklog Value']
        
        # Save current mappings to preserve ad-hoc changes
        current_mappings = processed_data[['Customer group', 'Region']].drop_duplicates()
        current_mappings['LastUpdated'] = pd.Timestamp.now()
        current_mappings.to_csv('adhoc_mappings.csv', index=False)
        
        # Write to sheet
        if 'ALLDATAHELPERS' in [sheet.name for sheet in wb.sheets]:
            wb.sheets['ALLDATAHELPERS'].clear()
        else:
            wb.sheets.add('ALLDATAHELPERS')
        
        wb.sheets['ALLDATAHELPERS'].range('A1').value = processed_data
        wb.sheets['ALLDATAHELPERS'].range('A:Z').autofit()
        
        print(f"Python fallback completed: {len(processed_data)} rows")
        return True
        
    except Exception as e:
        print(f"Python fallback failed: {e}")
        return False

def standardize_region_names(region):
    """Standardize region names according to business rules."""
    mapping = {
        'LATAM': 'NORAM',
        'ASIA': 'APAC',
        'TAIWAN': 'TAIWAN'  # Preserve TAIWAN as its own region
    }
    return mapping.get(region, region)


def check_mapping_values(mapping_df):
    """Validate mapping values meet business constraints.

    Rules:
    - Mapping column must not contain the tokens '#Value!' or '#N/A'
    - Mapping values must be one of the allowed set: EMEA, NORAM, TAIWAN, APAC, CORP

    Returns: (is_valid: bool, details: dict)
    """
    details = {
        'bad_tokens_found': [],
        'invalid_mappings': []
    }

    if 'Mapping' not in mapping_df.columns:
        details['error'] = 'Mapping column missing'
        return False, details

    # Normalize and dropna
    mappings = mapping_df['Mapping'].astype(str).str.strip()

    # Check for tokens
    tokens = ['#Value!', '#N/A']
    bad_tokens = sorted(set([v for v in mappings if any(t in v for t in tokens)]))
    if bad_tokens:
        details['bad_tokens_found'] = bad_tokens

    # Allowed set
    allowed = {'EMEA', 'NORAM', 'TAIWAN', 'APAC', 'CORP'}
    invalid = sorted(set([v for v in mappings if v and v.upper() not in allowed]))
    if invalid:
        details['invalid_mappings'] = invalid

    is_valid = not details['bad_tokens_found'] and not details['invalid_mappings'] and 'error' not in details
    return is_valid, details

def create_monthly_pivot_simple(workbook, top_n=5):
    """
    Create pivot table analyzing data with automatic time granularity detection.
    
    Parameters:
    -----------
    workbook : xw.Book
        Excel workbook containing the ALLDATAHELPERS sheet
    top_n : int, optional
        Number of top customers to show per region (default: 3)
        
    The function automatically detects and uses the most appropriate time granularity:
    1. Monthly if 'Blog scheduled month' exists
    2. Quarterly if 'Blog scheduled quarter' exists
    3. Yearly as fallback using 'Blog scheduled year'
    """
    try:
        # Load from ALLDATAHELPERS
        print("Loading data from ALLDATAHELPERS...")
        df = workbook.sheets['ALLDATAHELPERS'].range('A1').expand('table').options(pd.DataFrame, header=1, index=False).value
        df.columns = df.columns.fillna('Unknown')
        
        # Check for required base columns
        base_cols = ['Region', 'Customer group', 'Net Value in USD', 'Blog scheduled year']
        if not all(col in df.columns for col in base_cols):
            print(f"Missing required columns: {[col for col in base_cols if col not in df.columns]}")
            return None
            
        # Detect time granularity
        print("Detecting time granularity...")
        
        # Check for various month indicators
        month_columns = [
            'Blog scheduled month',
            'Month',
            'blog_month',
            'Scheduled Month',
            'Schedule Month'
        ]
        
        quarter_columns = [
            'Blog scheduled quarter',
            'Quarter',
            'blog_quarter',
            'Scheduled Quarter',
            'Schedule Quarter'
        ]
        
        # Try to find a month column first
        found_month_col = next((col for col in month_columns if col in df.columns), None)
        found_quarter_col = next((col for col in quarter_columns if col in df.columns), None)
        
        if found_month_col:
            time_grain = 'monthly'
            time_cols = ['Blog scheduled year', found_month_col]
            print(f"Using monthly granularity (using column: {found_month_col})")
        elif found_quarter_col:
            time_grain = 'quarterly'
            time_cols = ['Blog scheduled year', found_quarter_col]
            print(f"Using quarterly granularity (using column: {found_quarter_col})")
        else:
            time_grain = 'yearly'
            time_cols = ['Blog scheduled year']
            print("Using yearly granularity (fallback)")
            
        print(f"Creating {time_grain} pivot table...")
        
        # Create pivot table based on time granularity
        time_pivot = pd.pivot_table(
            df,
            index=['Region', 'Customer group'],
            columns=time_cols,  # Use detected time columns
            values='Net Value in USD',
            aggfunc='sum',
            fill_value=0
        )
        
        # Calculate totals by year/period based on granularity
        years = sorted(df['Blog scheduled year'].unique())
        for year in years:
            period_columns = [col for col in time_pivot.columns if col[0] == year]
            if period_columns:
                time_pivot[(year, 'Total')] = time_pivot[period_columns].sum(axis=1)
        
        # Reset index for easier manipulation
        result_df = time_pivot.reset_index()
        
        # Add Grand Total column
        result_df['Grand Total'] = result_df.filter(like='Total').sum(axis=1)
        
        # Calculate region totals and percentages
        result_df['Region Total'] = result_df.groupby('Region')['Grand Total'].transform('sum')
        result_df['% of Region'] = (result_df['Grand Total'] / result_df['Region Total'] * 100).round(2)
        
        # Sort within each region by Grand Total
        result_df = result_df.sort_values(['Region', 'Grand Total'], ascending=[True, False])
        
        # Process regions and add subtotals
        final_results = []
        
        for region in result_df['Region'].unique():
            # Get region data and sort by total
            region_data = result_df[result_df['Region'] == region].copy()
            region_data = region_data.sort_values('Grand Total', ascending=False)
            
            # Take top N customers
            top_customers = region_data.head(top_n)
            
            # Add others row if needed
            if len(region_data) > top_n:
                others_data = region_data.iloc[top_n:]
                others_row = others_data.sum(numeric_only=True).to_frame().T
                others_row['Region'] = region
                others_row['Customer group'] = 'Others'
                top_customers = pd.concat([top_customers, others_row])
            
            # Add region subtotal
            subtotal_row = region_data.sum(numeric_only=True).to_frame().T
            subtotal_row['Region'] = f"{region} Subtotal"
            subtotal_row['Customer group'] = ''
            
            # Combine and add blank row
            region_final = pd.concat([top_customers, subtotal_row])
            blank_row = pd.DataFrame([{col: '' for col in region_final.columns}])
            region_final = pd.concat([region_final, blank_row])
            
            final_results.append(region_final)
        
        # Combine all regions
        final_df = pd.concat(final_results, ignore_index=True)
        
        # Add grand total
        grand_total = final_df.sum(numeric_only=True).to_frame().T
        grand_total['Region'] = 'GRAND TOTAL'
        grand_total['Customer group'] = ''
        final_df = pd.concat([final_df, grand_total])
        
        # Write to Excel
        print("Writing to Excel...")
        result_sheet = workbook.sheets.add('Monthly Analysis') if 'Monthly Analysis' not in [sheet.name for sheet in workbook.sheets] else workbook.sheets['Monthly Analysis']
        result_sheet.clear()
        
        result_sheet.range('A1').value = f"{time_grain.capitalize()} Analysis by Region - Top {top_n} Customers"
        result_sheet.range('A3').value = final_df
        
        # Create time-based summary showing totals by region
        print(f"Creating {time_grain} summary...")
        monthly_summary = pd.pivot_table(
            df,
            index=['Region'],
            columns=time_cols,  # Use detected time columns
            values='Net Value in USD',
            aggfunc='sum',
            fill_value=0,
            margins=True,
            margins_name='Total'
        )
        
        # Calculate % of Total
        monthly_summary['% of Total'] = (monthly_summary['Total'] / monthly_summary.loc['Total', 'Total'] * 100).round(2)
        
        # Write monthly summary
        summary_row = len(final_df) + 7
        result_sheet.range(f'A{summary_row}').value = "Monthly Summary by Region"
        result_sheet.range(f'A{summary_row + 2}').value = monthly_summary
        
        # Auto-fit columns
        result_sheet.range('A:Z').autofit()
        
        print(f"Monthly analysis created: {len(final_df)} rows")
        return final_df, monthly_summary

    except Exception as e:
        print(f"Error in monthly pivot: {e}")
        return None

def create_material_group_analysis(workbook):
    """Aggregate by material group at year level and write to a separate sheet.

    This function looks for common variants of the material group column name,
    aggregates Net Value in USD by Blog scheduled year and material group,
    adds totals and % of total, and writes the result to 'Material Group Analysis'.
    """
    try:
        print("Creating Material Group analysis...")
        df = workbook.sheets['ALLDATAHELPERS'].range('A1').expand('table').options(pd.DataFrame, header=1, index=False).value
        df.columns = df.columns.fillna('Unknown')

        # Find material group column (case-insensitive common variants)
        mg_columns = ['material group', 'Material Group', 'MaterialGroup', 'material_group']
        found_mg = next((c for c in mg_columns if c in df.columns), None)

        if not found_mg:
            print("No material group column found; skipping Material Group analysis")
            return None

        # Ensure year column exists
        if 'Blog scheduled year' not in df.columns:
            print("No 'Blog scheduled year' column found; skipping Material Group analysis")
            return None

        mg_summary = pd.pivot_table(
            df,
            index=[found_mg],
            columns=['Blog scheduled year'],
            values='Net Value in USD',
            aggfunc='sum',
            fill_value=0,
            margins=True,
            margins_name='Total'
        )

        # Add % of Total column (using the Total column)
        if 'Total' in mg_summary.columns:
            try:
                total_col = pd.to_numeric(mg_summary['Total'], errors='coerce')
                overall_total = pd.to_numeric(mg_summary.loc['Total', 'Total'], errors='coerce')
                if pd.notna(overall_total) and overall_total != 0:
                    mg_summary['% of Total'] = (total_col / overall_total * 100).round(2)
                else:
                    mg_summary['% of Total'] = 0
            except Exception:
                mg_summary['% of Total'] = 0

        # Write to sheet
        sheet_name = 'Material Group Analysis'
        if sheet_name in [s.name for s in workbook.sheets]:
            ws = workbook.sheets[sheet_name]
            ws.clear()
        else:
            ws = workbook.sheets.add(sheet_name)

        ws.range('A1').value = f"Material Group Analysis (by Blog scheduled year)"
        ws.range('A3').value = mg_summary
        ws.range('A:Z').autofit()

        print(f"Material Group analysis created: {mg_summary.shape[0]} rows")
        return mg_summary

    except Exception as e:
        print(f"Error creating Material Group analysis: {e}")
        return None

def create_top_customers_simple(workbook, top_n=5):
    """Simplified top customers analysis."""
    try:
        # Load from ALLDATAHELPERS
        df = workbook.sheets['ALLDATAHELPERS'].range('A1').expand('table').options(pd.DataFrame, header=1, index=False).value
        df.columns = df.columns.fillna('Unknown')
        
        # Use available value columns
        value_cols = ['Billed Value', 'NewBacklog Value', 'Total Value']
        available_value_cols = [col for col in value_cols if col in df.columns]
        
        if not available_value_cols:
            # Fallback to Net Value
            if 'Net Value in USD' in df.columns:
                df['Total Value'] = df['Net Value in USD']
                available_value_cols = ['Total Value']
            else:
                print("No value columns found for top customers analysis")
                return None
        
        # Aggregate by region and customer
        agg_dict = {col: 'sum' for col in available_value_cols}
        summary = df.groupby(['Region', 'Customer group']).agg(agg_dict).reset_index()
        
        if 'Total Value' in summary.columns:
            summary = summary.sort_values('Total Value', ascending=False)
            sort_col = 'Total Value'
        else:
            sort_col = available_value_cols[0]
            summary = summary.sort_values(sort_col, ascending=False)
        
        # Process top N per region with subtotals
        output_data = []
        
        for region in summary['Region'].unique():
            region_data = summary[summary['Region'] == region]
            top_customers = region_data.head(top_n)
            
            # Add top customers
            output_data.extend(top_customers.to_dict('records'))
            
            # Add others if needed
            if len(region_data) > top_n:
                others_data = region_data.iloc[top_n:]
                others_row = {'Region': region, 'Customer group': 'Others'}
                for col in available_value_cols:
                    others_row[col] = others_data[col].sum()
                output_data.append(others_row)
            
            # Add region subtotal
            region_subtotal = {'Region': f"{region} Subtotal", 'Customer group': ''}
            for col in available_value_cols:
                region_subtotal[col] = region_data[col].sum()
            output_data.append(region_subtotal)
            
            # Add blank row
            output_data.append({col: '' for col in ['Region', 'Customer group'] + available_value_cols})
        
        # Add grand total
        grand_total = {'Region': 'GRAND TOTAL', 'Customer group': ''}
        for col in available_value_cols:
            grand_total[col] = summary[col].sum()
        output_data.append(grand_total)
        
        output_df = pd.DataFrame(output_data)
        
        # Write to Excel
        if 'Top Customers' in [sheet.name for sheet in workbook.sheets]:
            workbook.sheets['Top Customers'].clear()
        else:
            workbook.sheets.add('Top Customers')
        
        workbook.sheets['Top Customers'].range('A1').value = f"Top {top_n} Customers with Subtotals"
        workbook.sheets['Top Customers'].range('A3').value = output_df
        workbook.sheets['Top Customers'].range('A:Z').autofit()
        
        print(f"Top customers analysis created: {len(output_df)} rows")
        return output_df
        
    except Exception as e:
        print(f"Error in top customers analysis: {e}")
        return None

def run_biba_workflow_with_jupyter(current_workbook=None, top_n=5, notebook_path="biba_helper_creator.ipynb"):
    """
    Main workflow that uses Jupyter notebook for helper creation.
    """
    print("Starting BIBA workflow with Jupyter integration...")
    
    # Get workbook
    if current_workbook is None:
        wb = xw.books.active
    elif isinstance(current_workbook, str):
        wb = xw.Book(current_workbook)
    else:
        wb = current_workbook
    
    print(f"Using workbook: {wb.name}")
    
    try:
        # Step 1: Execute Jupyter notebook to create ALLDATAHELPERS
        print("Step 1: Creating ALLDATAHELPERS via Jupyter...")
        
        jupyter_success = execute_jupyter_helper(notebook_path)
        
        if not jupyter_success:
            print("Jupyter execution failed, using Python fallback...")
            fallback_success = execute_python_helper_fallback(wb)
            
            if not fallback_success:
                raise Exception("Both Jupyter and Python fallback failed")
        
        # Verify ALLDATAHELPERS exists
        if 'ALLDATAHELPERS' not in [sheet.name for sheet in wb.sheets]:
            raise Exception("ALLDATAHELPERS sheet not found after creation")
        
        print("ALLDATAHELPERS sheet verified")
        
        # Step 2: Create analyses
        print("Step 2: Creating monthly analysis...")
        monthly_result = create_monthly_pivot_simple(wb, top_n=top_n)

        print("Step 3: Creating top customers analysis...")
        top_customers_result = create_top_customers_simple(wb, top_n=top_n)

        # Step 4: Create material group analysis (separate sheet)
        print("Step 4: Creating Material Group analysis...")
        mg_result = create_material_group_analysis(wb)

        print("BIBA workflow with Jupyter completed successfully!")
        return monthly_result, top_customers_result
        
    except Exception as e:
        print(f"Error in BIBA workflow: {str(e)}")
        raise

if __name__ == "__main__":
    try:
        # Print mapping table first
        print_mapping_table()
        
        # Run workflow with Jupyter integration
        monthly_data, top_customers_data = run_biba_workflow_with_jupyter(top_n=5)
        
        if monthly_data is not None and top_customers_data is not None:
            print("\n" + "="*60)
            print("WORKFLOW COMPLETED SUCCESSFULLY!")
            print("="*60)
            print(f"Monthly Analysis: {len(monthly_data)} rows")
            print(f"Top Customers Analysis: {len(top_customers_data)} rows")
            print("\nResults written to respective Excel sheets.")
        else:
            print("Workflow completed but some analyses failed")
            
    except Exception as e:
        print(f"Error running workflow: {e}")

# Additional utility functions

def check_alldatahelpers_status():
    """Check the status of ALLDATAHELPERS creation."""
    status_file = Path("alldatahelpers_status.json")
    
    if status_file.exists():
        with open(status_file, 'r') as f:
            status = json.load(f)
        
        print(f"ALLDATAHELPERS Status:")
        print(f"  Created: {status.get('created', False)}")
        print(f"  Timestamp: {status.get('timestamp', 'Unknown')}")
        
        if status.get('created'):
            print(f"  Rows: {status.get('rows', 0)}")
            print(f"  Workbook: {status.get('workbook', 'Unknown')}")
        else:
            print(f"  Error: {status.get('error', 'Unknown error')}")
        
        return status
    else:
        print("No ALLDATAHELPERS status file found")
        return None

def create_notebook_template(output_path="biba_helper_creator.ipynb"):
    """Create the Jupyter notebook template file."""
    notebook_content = {
        "cells": [
            {
                "cell_type": "markdown",
                "metadata": {},
                "source": ["# BIBA Helper Creator\n", "This notebook creates the ALLDATAHELPERS sheet for BIBA analysis."]
            },
            {
                "cell_type": "code",
                "execution_count": None,
                "metadata": {},
                "source": [
                    "# Imports and Setup\n",
                    "import xlwings as xw\n",
                    "import pandas as pd\n",
                    "import numpy as np\n",
                    "import os\n",
                    "from pathlib import Path\n",
                    "import json\n",
                    "from datetime import datetime\n"
                ]
            },
            {
                "cell_type": "code",
                "execution_count": None,
                "metadata": {},
                "source": ["# Copy the MappingTableManager class from the main artifact here"]
            },
            {
                "cell_type": "code", 
                "execution_count": None,
                "metadata": {},
                "source": ["# Copy the create_alldatahelpers_notebook function from the main artifact here"]
            },
            {
                "cell_type": "code",
                "execution_count": None,
                "metadata": {},
                "source": [
                    "# Execute the helper creation\n",
                    "try:\n",
                    "    result = create_alldatahelpers_notebook()\n",
                    "    print('ALLDATAHELPERS creation completed successfully!')\n",
                    "except Exception as e:\n",
                    "    print(f'Error: {e}')\n",
                    "    raise"
                ]
            }
        ],
        "metadata": {
            "kernelspec": {
                "display_name": "Python 3",
                "language": "python", 
                "name": "python3"
            },
            "language_info": {
                "name": "python",
                "version": "3.8.0"
            }
        },
        "nbformat": 4,
        "nbformat_minor": 4
    }
    
    with open(output_path, 'w') as f:
        json.dump(notebook_content, f, indent=2)
    
    print(f"Notebook template created: {output_path}")
    print("Please copy the classes and functions from the Jupyter artifact into this notebook.")

def run_direct_analysis_only(current_workbook=None, top_n=3):
    """
    Run only the analysis parts, assuming ALLDATAHELPERS already exists.
    """
    print("Running analysis only (assuming ALLDATAHELPERS exists)...")
    
    if current_workbook is None:
        wb = xw.books.active
    elif isinstance(current_workbook, str):
        wb = xw.Book(current_workbook)
    else:
        wb = current_workbook
    
    # Check if ALLDATAHELPERS exists
    if 'ALLDATAHELPERS' not in [sheet.name for sheet in wb.sheets]:
        print("ERROR: ALLDATAHELPERS sheet not found!")
        print("Please run the Jupyter notebook first or use the full workflow.")
        return None, None
    
    try:
        print("Creating monthly analysis...")
        monthly_result = create_monthly_pivot_simple(wb, top_n=top_n)

        print("Creating top customers analysis...")
        top_customers_result = create_top_customers_simple(wb, top_n=top_n)

        # Also create material group analysis
        print("Creating Material Group analysis...")
        mg_result = create_material_group_analysis(wb)

        print("Analysis-only workflow completed!")
        return monthly_result, top_customers_result

    except Exception as e:
        print(f"Error in analysis: {e}")
        return None, None