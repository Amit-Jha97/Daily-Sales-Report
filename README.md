# Daily-Sales-Report
This project is a Streamlit-based Reporting Application connected with SQL Server (DATASIR). It generates daily, monthly, and last-month reports for business monitoring.


Key Features:
SQL Server Integration – Reads live data from the DATASIR table.
ASM Mapping – Uses asm.xlsx for mapping ASM, Head, and Targets.

Reports Generated:
GTV Report (ASM-wise, Head-wise performance)
DMT Report (ASM-wise, City-wise performance)
Date Filters – FTD (today), MTD (current month), LMTD (last month).
KPIs – Targets, Achievement %, LMTD %, Subtotals & Grand Totals.
Custom Excel Export – Auto-formatted Excel file with multiple sheets, borders, titles, subtotals, and grand totals.
Streamlit UI – Simple dashboard with date selection and one-click report generation.

Tech Stack:
Python (Pandas, SQLAlchemy, OpenPyXL, Streamlit)
SQL Server (for data storage)
Excel (for ASM mapping & styled output)


Here code 

import os
import math
from datetime import datetime, date, timedelta
import pandas as pd
import numpy as np
import streamlit as st
from PIL import Image
from sqlalchemy import create_engine, text
import pyodbc
import openpyxl
import sys
import urllib
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
import openpyxl.utils


# --- Configuration ---
if getattr(sys, 'frozen', False):
    base_path = os.path.dirname(sys.executable)
else:
    base_path = os.path.dirname(os.path.abspath(__file__))

folder_path = base_path

asm_file_path = r"D:\Daily_Report\asm\asm.xlsx" 


logo_path = os.path.join(base_path, "spay.png")

# --- MODIFIED CODE START: Use IP address, port, UID, and PWD consistently ---
server = '192.XXX.X.XXX,XXXX'
database = 'master'
table_name = 'DATASIR'
driver = 'ODBC Driver 17 for SQL Server'

sql_user = 'sa' 
sql_password = 'XXX'




st.set_page_config(page_title="Report Generator", layout="wide", initial_sidebar_state="expanded")

# --- Database Connection ---
engine = None
try:
    
    pyodbc_conn_str = f"DRIVER={driver};SERVER={server};DATABASE={database};UID={sql_user};PWD={sql_password};timeout=5"
    
   
    conn_direct = pyodbc.connect(pyodbc_conn_str)
    conn_direct.close()
    
   
    params = urllib.parse.quote_plus(pyodbc_conn_str)
    engine_conn_str = f"mssql+pyodbc:///?odbc_connect={params}"

    engine = create_engine(engine_conn_str)
    with engine.connect() as connection:
        connection.execute(text("SELECT 1"))

except pyodbc.Error as ex:
    st.error(f"❌ Database connection failed: {ex}. Please check your connection details or SQL Server configuration.")
    st.stop()
except Exception as e:
    st.error(f"❌ SQLAlchemy engine or connection test failed: {e}. This might be a library or driver compatibility issue.")
    st.stop()




@st.cache_data(ttl=30)
def get_asm_data():
    try:
        df = pd.read_excel(asm_file_path)
        df.columns = df.columns.str.lower().str.strip()
        df['code'] = df['code'].fillna('').astype(str).str.strip()
        df['asmname'] = df['asmname'].fillna('').astype(str).str.strip().str.title()
        
        df['head'] = df['head'].astype(str).str.strip()
        df['head'] = df['head'].replace({'0': '', 'None': '', 'nan': ''})
        df['head'] = df['head'].apply(lambda x: x.title() if x else '')

        df['city'] = df['city'].astype(str).str.strip()
        df['city'] = df['city'].replace({'0': '', 'None': '', 'nan': ''})
        df['city'] = df['city'].apply(lambda x: x.title() if x else '')
        

        df_targets = df.drop_duplicates(subset=['asmname'])[['asmname', 'target dmt', 'target gtv', 'head', 'city']]
        df_targets.rename(columns={'asmname': 'ASM', 'target dmt': 'Target_DMT', 'target gtv': 'Target_GTV', 'head': 'Head', 'city': 'City'}, inplace=True)
        df_codes = df[['code', 'asmname', 'city']].drop_duplicates(subset=['code'])
        return df_targets, df_codes
    except FileNotFoundError:
        st.error(f"ASM Excel file not found. Ensure '{os.path.basename(asm_file_path)}' is in the `{os.path.dirname(asm_file_path)}` folder.")
        return pd.DataFrame(), pd.DataFrame()
    except Exception as e:
        st.error(f"Error processing ASM data: {e}")
        return pd.DataFrame(), pd.DataFrame()


@st.cache_data(ttl=30)
def get_sql_data(start_date, end_date):
    try:
        query = text(f"SELECT code, amount, date, transaction_no FROM {table_name} WHERE date >= :start AND date <= :end")
        with engine.connect() as conn:
            df = pd.read_sql(query, conn, params={'start': start_date, 'end': end_date})

        df['amount'] = df['amount'].fillna('').astype(str).str.replace(r'[^\d.]', '', regex=True)
        df['amount'] = pd.to_numeric(df['amount'], errors='coerce').fillna(0)

        df['date'] = pd.to_datetime(df['date'], errors='coerce').dt.date
        df['code'] = df['code'].fillna('').astype(str).str.strip()
        df['transaction_no'] = df['transaction_no'].fillna('').astype(str).str.strip()

        return df
    except Exception as e:
        st.error(f"Error fetching GTV data: {e}. This likely means the database connection failed earlier or the query has issues.")
        return pd.DataFrame()


@st.cache_data(ttl=30)
def get_filtered_data(start_date, end_date, tx_type):
    """
    Fetches transaction data from SQL, filtered by `business_type`.
    `tx_type` will be passed as 'DMT' for DMT reports.
    """
    try:
        query = text(f"SELECT code, amount, date, transaction_no, business_type FROM {table_name} WHERE date >= :start AND date <= :end AND business_type = :tx_type")
        with engine.connect() as conn:
            df = pd.read_sql(query, conn, params={'start': start_date, 'end': end_date, 'tx_type': tx_type.lower()})

        df['amount'] = df['amount'].fillna('').astype(str).str.replace(r'[^\d.]', '', regex=True)
        df['amount'] = pd.to_numeric(df['amount'], errors='coerce').fillna(0)

        df['date'] = pd.to_datetime(df['date'], errors='coerce').dt.date
        df['code'] = df['code'].fillna('').astype(str).str.strip()
        df['transaction_no'] = df['transaction_no'].fillna('').astype(str).str.strip()

        return df
    except Exception as e:
        st.error(f"{tx_type.upper()} data fetching error: {e}. This likely means the database connection failed earlier or the query has issues.")
        return pd.DataFrame()


# --- Reusable Functions ---
def custom_count(amount):
    """Performs a custom count based on amount threshold.
    It divides the 'amount' by 100000 and then rounds the value to the nearest whole number.
    Returns an integer.
    """
    calculated_value = amount / 100000
    return int(round(calculated_value, 0))

def process_period_data(df_raw, asm_codes_df, label):
    count_col = f'Count_{label}'
    used_code_col = f'Used_Code_Count_{label}'

    if asm_codes_df.empty:
        return pd.DataFrame(columns=['ASM', count_col, 'amount']), pd.DataFrame(columns=['ASM', used_code_col])

    if 'code' not in df_raw.columns:
        df_raw['code'] = ''
    if 'amount' not in df_raw.columns:
        df_raw['amount'] = 0

    grouped_db_data = df_raw.groupby('code').agg(
        db_amount=('amount', 'sum'),
        db_unique_codes=('code', 'nunique')
    ).reset_index()

    merged_df = pd.merge(asm_codes_df, grouped_db_data, on='code', how='left')

    merged_df['db_amount'] = merged_df['db_amount'].fillna(0)
    merged_df['db_unique_codes'] = merged_df['db_unique_codes'].fillna(0)

    summary = merged_df.groupby('asmname', as_index=False)['db_amount'].sum()
    summary.rename(columns={'asmname': 'ASM', 'db_amount': 'amount'}, inplace=True)
    summary[count_col] = summary['amount'].apply(custom_count)

    active_transaction_codes = df_raw[df_raw['amount'] > 0][['code', 'amount']].drop_duplicates(subset=['code'])
    active_merged = pd.merge(asm_codes_df, active_transaction_codes, on='code', how='inner')
    active_codes_count = active_merged.groupby('asmname')['code'].nunique().reset_index()
    active_codes_count.rename(columns={'asmname': 'ASM', 'code': used_code_col}, inplace=True)

    return summary, active_codes_count


def add_subtotals_and_total(df, group_col='Head', include_asm_name=True, include_subtotals=True):
    if df.empty:
        return pd.DataFrame(columns=df.columns) 
        
    df = df.copy()

    for col in ['ACH%', 'LMTD %']:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0.0)

    if 'Target_GTV' in df.columns: df['Target_GTV'] = df['Target_GTV'].fillna(0)
    if 'Target_DMT' in df.columns: df['Target_DMT'] = df['Target_DMT'].fillna(0)

    sum_numeric_cols = [col for col in df.columns if pd.api.types.is_numeric_dtype(df[col]) and col not in ['ACH%', 'LMTD %']]
    sum_numeric_cols = [col for col in sum_numeric_cols if col not in [group_col, 'ASM Name', 'City']]

    df_list = []
    df[group_col] = df[group_col].astype(str).str.strip().replace({'0': '', 'nan': 'N/A'})
    df[group_col] = df[group_col].replace({'': 'N/A'})

    df_sorted = df.sort_values(by=group_col, ascending=True)

    if include_subtotals:
        for head_value, group in df_sorted.groupby(group_col):
            df_list.append(group)
            subtotal_row_data = group[sum_numeric_cols].sum(skipna=True).to_dict()
            
            for col in df.columns:
                if col not in sum_numeric_cols and col not in [group_col]:
                    if col not in subtotal_row_data:
                        subtotal_row_data[col] = ''
            
            if 'ACH%' in df.columns and 'ACH%' not in subtotal_row_data: subtotal_row_data['ACH%'] = 0.0
            if 'LMTD %' in df.columns and 'LMTD %' not in subtotal_row_data: subtotal_row_data['LMTD %'] = 0.0

            if include_asm_name:
                subtotal_row_data['ASM Name'] = 'Subtotal'
            else:
                subtotal_row_data[group_col] = 'Subtotal'
            
            df_list.append(pd.DataFrame([subtotal_row_data]))
    else:
        df_list.append(df_sorted)


    grand_total_row_data = df_sorted[sum_numeric_cols].sum(skipna=True).to_dict()
    
    for col in df_sorted.columns:
        if col not in sum_numeric_cols and col not in [group_col]:
            if col not in grand_total_row_data:
                grand_total_row_data[col] = ''

    if 'ACH%' in df.columns and 'ACH%' not in grand_total_row_data: grand_total_row_data['ACH%'] = 0.0
    if 'LMTD %' in df.columns and 'LMTD %' not in grand_total_row_data: grand_total_row_data['LMTD %'] = 0.0

    if include_asm_name:
        grand_total_row_data['ASM Name'] = 'Grand Total'
    else:
        grand_total_row_data[group_col] = 'Grand Total'
    
    df_list.append(pd.DataFrame([grand_total_row_data]))

    result_df = pd.concat(df_list, ignore_index=True)

    mtd_col_name = 'GTV MTD' if 'GTV MTD' in result_df.columns else ('DMT MTD' if 'DMT MTD' in result_df.columns else None)
    target_col_name = 'Target_GTV' if 'Target_GTV' in result_df.columns else ('Target_DMT' if 'Target_DMT' in result_df.columns else None)
    lmtd_col_name = 'GTV LMTD' if 'GTV LMTD' in result_df.columns else ('DMT LMTD' if 'DMT LMTD' in result_df.columns else None)

    for i in result_df.index:
        current_target = result_df.at[i, target_col_name] if target_col_name and target_col_name in result_df.columns else 0
        current_mtd = result_df.at[i, mtd_col_name] if mtd_col_name and mtd_col_name in result_df.columns else 0
        current_lmtd = result_df.at[i, lmtd_col_name] if lmtd_col_name and lmtd_col_name in result_df.columns else 0
        
        if 'ACH%' in result_df.columns:
            result_df.at[i, 'ACH%'] = (current_mtd / current_target) * 100 if pd.notna(current_target) and current_target > 0 else 0
        
        if 'LMTD %' in result_df.columns:
            result_df.at[i, 'LMTD %'] = (current_mtd / current_lmtd) * 100 if pd.notna(current_lmtd) and current_lmtd > 0 else 0

    cols_to_convert_to_int = [
        'FTD', 'GTV MTD', 'GTV LMTD',
        'DMT MTD', 'DMT LMTD',
        'FTD ID', 'MTD ID', 'LMTD ID',
        'Target_GTV', 'Target_DMT'
    ]

    for col in cols_to_convert_to_int:
        if col in result_df.columns:
            result_df[col] = result_df[col].fillna(0).apply(lambda x: int(round(x)) if pd.notna(x) else 0)

    return result_df

# --- Custom Excel Formatting Function ---
def apply_excel_formatting(df_to_write, worksheet, sheet_title_text, report_date):
    # Define styles
    title_font = Font(size=14, bold=True, color="FFFFFF")
    title_fill = PatternFill(start_color="7B3F00", end_color="7B3F00", fill_type="solid")
    
    header_font_style = Font(color="FFFFFF", bold=True)
    header_fill_style = PatternFill(start_color="00008B", end_color="00008B", fill_type="solid")
    
    subtotal_font_style = Font(color="FFFFFF", bold=True)
    subtotal_fill_style = PatternFill(start_color="444444", end_color="444444", fill_type="solid")

    grand_total_font_style = Font(color="FFFFFF", bold=True)
    grand_total_fill_style = PatternFill(start_color="7B3F00", end_color="7B3F00", fill_type="solid")

    center_align = Alignment(horizontal='center', vertical='center')
    data_border_style = Border(left=Side(style='thin'),
                               right=Side(style='thin'),
                               top=Side(style='thin'),
                               bottom=Side(style='thin'))

    # Add report title
    report_title_cell = worksheet['A1']
    report_title_cell.value = f"{sheet_title_text} - {report_date.strftime('%d %b %Y')}"
    report_title_cell.font = title_font
    report_title_cell.fill = title_fill
    
    max_col_letter = openpyxl.utils.get_column_letter(df_to_write.shape[1])
    worksheet.merge_cells(f'A1:{max_col_letter}1')
    report_title_cell.alignment = center_align
    
    # Apply header styling to row 2 
    for col_idx in range(1, len(df_to_write.columns) + 1):
        cell = worksheet.cell(row=2, column=col_idx)
        cell.font = header_font_style
        cell.fill = header_fill_style
        cell.alignment = center_align
        cell.border = data_border_style

    
    cols_to_format_commas_excel = [col for col in df_to_write.columns if
                                   df_to_write[col].dtype in ['int64', 'float64'] and
                                   not any(id_col in col for id_col in ['ID', 'Target'])]

   
    for r_idx, row_data in df_to_write.iterrows():
        excel_row_num = r_idx + 3

        is_subtotal = False
        is_grand_total = False
        
       
        if 'ASM Name' in row_data.index:
            if str(row_data['ASM Name']).strip().lower() == 'subtotal':
                is_subtotal = True
            elif str(row_data['ASM Name']).strip().lower() == 'grand total':
                is_grand_total = True
        elif 'Head' in row_data.index:
            if str(row_data['Head']).strip().lower() == 'subtotal':
                is_subtotal = True
            elif str(row_data['Head']).strip().lower() == 'grand total':
                is_grand_total = True
        elif 'City' in row_data.index:
            if str(row_data['City']).strip().lower() == 'subtotal':
                is_subtotal = True
            elif str(row_data['City']).strip().lower() == 'grand total':
                is_grand_total = True

        for c_idx, value in enumerate(row_data):
            cell = worksheet.cell(row=excel_row_num, column=c_idx + 1)
            
            current_col_name_excel = df_to_write.columns[c_idx]
            if current_col_name_excel in ['Head', 'City']:
                if str(value).strip().lower() == 'n/a' or str(value).strip() == '':
                    cell.value = ''
                else:
                    cell.value = value
            else:
                cell.value = value

            if current_col_name_excel in cols_to_format_commas_excel:
                if isinstance(value, (int, float, np.integer, np.floating)):
                    cell.number_format = '#,##0'
            elif current_col_name_excel in ['ACH%', 'LMTD %']:
                if isinstance(value, (int, float, np.integer, np.floating)):
                    cell.number_format = '0"%"'
            
            if is_subtotal:
                cell.font = subtotal_font_style
                cell.fill = subtotal_fill_style
            elif is_grand_total:
                cell.font = grand_total_font_style
                cell.fill = grand_total_fill_style
            
            cell.border = data_border_style

    # Auto-size columns and set max width
    for i, col_tuple in enumerate(worksheet.columns):
        max_length = 0
        column_letter = openpyxl.utils.get_column_letter(i + 1)
        
        current_col_name_excel = df_to_write.columns[i]
        if current_col_name_excel in ['Head', 'ASM Name', 'City']:
            max_col_width_cap = 30
        else:
            max_col_width_cap = 15 

        start_index_for_content = 0
        relevant_cells = col_tuple[start_index_for_content:]
        
        if relevant_cells:
            for cell in relevant_cells:
                try:
                    if cell.value is not None:
                        cell_value_str = str(cell.value)
                        if current_col_name_excel in ['Head', 'ASM Name', 'City']:
                            if cell_value_str.strip().lower() == 'n/a' or cell_value_str.strip() == '0':
                                cell_value_str = ''
                        if len(cell_value_str) > max_length:
                            max_length = len(cell_value_str)
                except Exception:
                    pass
        
        adjusted_width = (max_length + 2) * 1.05
        worksheet.column_dimensions[column_letter].width = min(adjusted_width, max_col_width_cap)


# --- NEW: Function to create a multi-sheet Excel file with specific formatting ---
def create_multi_sheet_excel_report(sheets_data_dict, output_path, report_date):
    try:
        writer = pd.ExcelWriter(output_path, engine='openpyxl')
        
        for sheet_name, df_sheet in sheets_data_dict.items():
            if df_sheet.empty:
                df_empty_message = pd.DataFrame([["No data available for this report type."]])
                df_empty_message.to_excel(writer, index=False, header=False, sheet_name=sheet_name)
                worksheet = writer.sheets[sheet_name]
                worksheet.column_dimensions[openpyxl.utils.get_column_letter(1)].width = 50
                cell = worksheet.cell(row=1, column=1)
                cell.font = Font(italic=True, color="FF0000")
                cell.alignment = Alignment(horizontal='center', vertical='center')
                continue
            
            df_sheet.to_excel(writer, sheet_name=sheet_name, index=False, startrow=1)
            
            workbook = writer.book
            worksheet = writer.sheets[sheet_name]
            
            actual_sheet_title = sheet_name
          
            if "GTV Report (ASM)" == sheet_name:
                actual_sheet_title = "GTV Report"
            elif "DMT Report (ASM)" == sheet_name:
                actual_sheet_title = "DMT Report"
            elif "GTV Report (Head-wise)" == sheet_name:
                actual_sheet_title = "GTV Report (Head-wise)"
            elif "DMT Report (City-wise)" == sheet_name: 
                actual_sheet_title = "DMT Report (City-wise)"
            
            
            apply_excel_formatting(df_sheet, worksheet, actual_sheet_title, report_date)
                
        writer.close()
        return True
    except Exception as e:
        st.error(f"**Failed to create consolidated Excel report:** {e}")
        print(f"DEBUG: Error creating consolidated Excel file: {e}")
        return False


# --- Custom CSS ---
st.markdown("""
<style>
    section[data-testid="stSidebar"] { background: linear-gradient(to bottom right, #00008B, #228B22, #FFD700); }
    .custom-sidebar-title { color: white !important; font-weight: 600 !important; font-size: 1.5rem !important; margin-bottom: 1rem !important; padding-left: 1rem; }
    section[data-testid="stSidebar"] label { color: white !important; font-weight: 500 !important; }
</style>
""", unsafe_allow_html=True)

# --- Sidebar UI Elements ---
st.sidebar.markdown('<h3 class="custom-sidebar-title">Select Report Dates</h3>', unsafe_allow_html=True)

today = date.today()
first_day_cm = today.replace(day=1)
last_day_lm = first_day_cm - timedelta(days=1)
first_day_lm = last_day_lm.replace(day=1)

single_date = st.sidebar.date_input("🗓️ Select Date (for FTD)", today)
cur_month_start = st.sidebar.date_input("🗓️ Current Month Start Date", first_day_cm)
cur_month_end = st.sidebar.date_input("🗓️ Current Month End Date", today)
last_month_start = st.sidebar.date_input("🗓️ Last Month Start Date", first_day_lm)
last_month_end = st.sidebar.date_input("🗓️ Last Month End Date", last_day_lm)

# Define generate_button at the module level
generate_button = st.sidebar.button("🚀 Generate & Save Reports to Excel")

# --- Main App Display ---
col1, col2 = st.columns([1, 6])
try:
    with col1: st.image(Image.open(logo_path), width=130)
except FileNotFoundError:
    with col1: st.warning(f"Logo not found. Ensure 'spay.png' is in `{base_path}` folder.")
with col2:
    st.markdown(f"""
    <h1 style="font-weight: 900 !important; font-size: 2.8rem !important; color: #003366; margin-bottom: 0.2rem !important; margin-top: 0 !important;">Spay Daily Report</h1>
    <div style="color: black !important; font-weight: 800 !important; margin-top: 0rem !important; margin-bottom: 1rem !important; font-size: 1.1rem !important;">Date - {single_date.strftime("%d %b %Y")}</div>
    """, unsafe_allow_html=True)

st.write("Use the sidebar to select date ranges and click the 'Generate & Save Reports to Excel' button.")
st.write(f"Generated reports will be saved in: `{folder_path}`")
st.write("---")


if generate_button:
    st.info("Generating reports... Please wait.")

    asm_targets_df, asm_codes_df = get_asm_data()

    if not asm_targets_df.empty:
        # --- GTV Report Generation ---
        gtv_single = get_sql_data(single_date, single_date)
        gtv_cur = get_sql_data(cur_month_start, cur_month_end)
        gtv_last = get_sql_data(last_month_start, last_month_end)

        summary_single, used_code_single = process_period_data(gtv_single, asm_codes_df, 'Single')
        summary_cur, used_code_cur = process_period_data(gtv_cur, asm_codes_df, 'Cur')
        summary_last, used_code_last = process_period_data(gtv_last, asm_codes_df, 'Last')

        total_raw_gtv_single = summary_single['amount'].sum() if not summary_single.empty else 0
        total_raw_gtv_cur = summary_cur['amount'].sum() if not summary_cur.empty else 0
        total_raw_gtv_last = summary_last['amount'].sum() if not summary_last.empty else 0

        accurate_grand_total_ftd_gtv = custom_count(total_raw_gtv_single)
        accurate_grand_total_gtv_mtd = custom_count(total_raw_gtv_cur)
        accurate_grand_total_gtv_lmtd = custom_count(total_raw_gtv_last)

        try:
            gtv_df = asm_targets_df[['ASM', 'Head', 'City', 'Target_GTV']].copy()
            
            gtv_df = gtv_df.merge(summary_single[['ASM', 'Count_Single']], on='ASM', how='left')
            gtv_df = gtv_df.merge(summary_cur[['ASM', 'Count_Cur']], on='ASM', how='left')
            gtv_df = gtv_df.merge(summary_last[['ASM', 'Count_Last']], on='ASM', how='left')
            gtv_df['Count_Last'] = gtv_df['Count_Last'].fillna(0)

            gtv_df = gtv_df.merge(used_code_single, on='ASM', how='left')
            gtv_df = gtv_df.merge(used_code_cur, on='ASM', how='left')
            gtv_df = gtv_df.merge(used_code_last, on='ASM', how='left')

            gtv_df.dropna(subset=['ASM'], inplace=True)
            gtv_df = gtv_df[~gtv_df['ASM'].str.strip().str.lower().isin(['', 'none', 'unknown'])]

            expected_cols = ['Count_Single', 'Count_Cur', 'Count_Last', 'Used_Code_Count_Single', 'Used_Code_Count_Cur', 'Used_Code_Count_Last']
            for col in expected_cols:
                if col not in gtv_df.columns: gtv_df[col] = 0

            gtv_df['Target_GTV'] = pd.to_numeric(gtv_df['Target_GTV'], errors='coerce').fillna(0)

            gtv_df['ACH%'] = np.where(
                gtv_df['Target_GTV'] > 0,
                (gtv_df['Count_Cur'] / gtv_df['Target_GTV']) * 100,
                0
            )
            gtv_df['LMTD %'] = np.where(gtv_df['Count_Last'] == 0, 0, (gtv_df['Count_Cur'] / gtv_df['Count_Last']) * 100)

            gtv_display = gtv_df.rename(columns={
                'ASM': 'ASM Name', 'Count_Single': 'FTD', 'Used_Code_Count_Single': 'FTD ID',
                'Count_Cur': 'GTV MTD', 'Used_Code_Count_Cur': 'MTD ID',
                'Count_Last': 'GTV LMTD', 'Used_Code_Count_Last': 'LMTD ID'
            })
            # MODIFICATION START: Full set of columns for GTV Report (ASM)
            final_gtv_cols = ['Head', 'ASM Name', 'City', 'Target_GTV', 'FTD', 'GTV MTD', 'ACH%', 'GTV LMTD', 'LMTD %', 'FTD ID', 'MTD ID', 'LMTD ID']
            gtv_display = gtv_display.reindex(columns=final_gtv_cols)
            # MODIFICATION END

            # --- Sorting Logic for GTV Report ---
            def get_gtv_head_sort_priority(head_value):
                head_str = str(head_value).strip().lower()
                if head_str == '':
                    return 2
                elif head_str == '0' or pd.isna(head_value):
                    return 2
                elif '(tba)' in head_str:
                    return 1
                else:
                    return 0

            gtv_display['sort_head_priority'] = gtv_display['Head'].apply(get_gtv_head_sort_priority)
            gtv_display.sort_values(by=['sort_head_priority', 'Head', 'ASM Name'], ascending=[True, True, True], inplace=True)
            gtv_display.drop(columns=['sort_head_priority'], inplace=True)
            # --- End Sorting Logic ---

            gtv_totalled = add_subtotals_and_total(gtv_display, group_col='Head', include_asm_name=True, include_subtotals=True)

            grand_total_row_idx = gtv_totalled[gtv_totalled['ASM Name'] == 'Grand Total'].index
            if not grand_total_row_idx.empty:
                idx = grand_total_row_idx[0]
                gtv_totalled.at[idx, 'FTD'] = accurate_grand_total_ftd_gtv
                gtv_totalled.at[idx, 'GTV MTD'] = accurate_grand_total_gtv_mtd
                gtv_totalled.at[idx, 'GTV LMTD'] = accurate_grand_total_gtv_lmtd

                total_target_gtv = gtv_totalled.at[idx, 'Target_GTV']
                gtv_totalled.at[idx, 'ACH%'] = (gtv_totalled.at[idx, 'GTV MTD'] / total_target_gtv) * 100 if pd.notna(total_target_gtv) and total_target_gtv > 0 else 0

                total_gtv_lmtd_val = gtv_totalled.at[idx, 'GTV LMTD']
                gtv_totalled.at[idx, 'LMTD %'] = (gtv_totalled.at[idx, 'GTV MTD'] / total_gtv_lmtd_val) * 100 if pd.notna(total_gtv_lmtd_val) and total_gtv_lmtd_val > 0 else 0
                
        except Exception as e:
            st.error(f"❌ Error processing GTV report data: {e}")
            gtv_totalled = pd.DataFrame()

        # --- DMT Report Section ---
        dmt_single = get_filtered_data(single_date, single_date, 'DMT')
        dmt_cur = get_filtered_data(cur_month_start, cur_month_end, 'DMT')
        dmt_last = get_filtered_data(last_month_start, last_month_end, 'DMT')

        dmt_summary_single, dmt_used_single = process_period_data(dmt_single, asm_codes_df, 'Single_DMT')
        dmt_summary_cur, dmt_used_cur = process_period_data(dmt_cur, asm_codes_df, 'Cur_DMT')
        dmt_summary_last, dmt_used_last = process_period_data(dmt_last, asm_codes_df, 'Last_DMT')

        total_raw_dmt_single = dmt_summary_single['amount'].sum() if not dmt_summary_single.empty else 0
        total_raw_dmt_cur = dmt_summary_cur['amount'].sum() if not dmt_summary_cur.empty else 0
        total_raw_dmt_last = dmt_summary_last['amount'].sum() if not dmt_summary_last.empty else 0

        accurate_grand_total_ftd_dmt = custom_count(total_raw_dmt_single)
        accurate_grand_total_dmt_mtd = custom_count(total_raw_dmt_cur)
        accurate_grand_total_dmt_lmtd = custom_count(total_raw_dmt_last)

        try:
            # MODIFICATION START: Include 'City' for DMT Report (ASM)
            dmt_df = asm_targets_df[['ASM', 'Head', 'City', 'Target_DMT']].copy()
           
            dmt_df = dmt_df.merge(dmt_summary_single[['ASM', 'Count_Single_DMT']], on='ASM', how='left')
            dmt_df = dmt_df.merge(dmt_summary_cur[['ASM', 'Count_Cur_DMT']], on='ASM', how='left')
            dmt_df = dmt_df.merge(dmt_summary_last[['ASM', 'Count_Last_DMT']], on='ASM', how='left')
            dmt_df['Count_Last_DMT'] = dmt_df['Count_Last_DMT'].fillna(0)

            dmt_df = dmt_df.merge(dmt_used_single, on='ASM', how='left')
            dmt_df = dmt_df.merge(dmt_used_cur, on='ASM', how='left')
            dmt_df = dmt_df.merge(dmt_used_last, on='ASM', how='left')

            dmt_df.dropna(subset=['ASM'], inplace=True)
            dmt_df = dmt_df[~dmt_df['ASM'].str.strip().str.lower().isin(['', 'none', 'unknown'])]

            expected_dmt_cols = ['Count_Single_DMT', 'Count_Cur_DMT', 'Count_Last_DMT', 'Used_Code_Count_Cur_DMT', 'Used_Code_Count_Last_DMT']
            for col in expected_dmt_cols:
                if col not in dmt_df.columns: dmt_df[col] = 0
            if 'Used_Code_Count_Single_DMT' not in dmt_df.columns: dmt_df['Used_Code_Count_Single_DMT'] = 0


            dmt_df['Target_DMT'] = pd.to_numeric(dmt_df['Target_DMT'], errors='coerce').fillna(0)
            dmt_df['Count_Cur_DMT'] = dmt_df['Count_Cur_DMT'].astype(float).fillna(0)
            dmt_df['Count_Last_DMT'] = dmt_df['Count_Last_DMT'].astype(float).fillna(0)

            dmt_df['ACH%'] = np.where(
                dmt_df['Target_DMT'] > 0,
                (dmt_df['Count_Cur_DMT'] / dmt_df['Target_DMT']) * 100,
                0
            )
            dmt_df['LMTD %'] = np.where(dmt_df['Count_Last_DMT'] == 0, 0, (dmt_df['Count_Cur_DMT'] / dmt_df['Count_Last_DMT']) * 100)

            dmt_display = dmt_df.rename(columns={
                'ASM': 'ASM Name', 'Count_Single_DMT': 'FTD', 'Used_Code_Count_Single_DMT': 'FTD ID',
                'Count_Cur_DMT': 'DMT MTD', 'Used_Code_Count_Cur_DMT': 'MTD ID',
                'Count_Last_DMT': 'DMT LMTD', 'Used_Code_Count_Last_DMT': 'LMTD ID'
            })
            # MODIFICATION START: Full set of columns for DMT Report (ASM), now including City
            final_dmt_cols = ['Head', 'ASM Name', 'City', 'Target_DMT', 'FTD', 'DMT MTD', 'ACH%', 'DMT LMTD', 'LMTD %', 'FTD ID', 'MTD ID', 'LMTD ID']
            dmt_display = dmt_display.reindex(columns=final_dmt_cols)
            # MODIFICATION END

            # --- Sorting Logic for DMT Report ---
            def get_dmt_head_sort_priority(head_value):
                head_str = str(head_value).strip().lower()
                if head_str == '':
                    return 2
                elif head_str == '0' or pd.isna(head_value):
                    return 2
                elif '(tba)' in head_str:
                    return 1
                else:
                    return 0

            dmt_display['sort_head_priority'] = dmt_display['Head'].apply(get_dmt_head_sort_priority)
            dmt_display.sort_values(by=['sort_head_priority', 'Head', 'ASM Name'], ascending=[True, True, True], inplace=True)
            dmt_display.drop(columns=['sort_head_priority'], inplace=True)
            # --- End Sorting Logic ---

            dmt_totalled = add_subtotals_and_total(dmt_display, group_col='Head', include_asm_name=True, include_subtotals=True)

            grand_total_row_idx_dmt = dmt_totalled[dmt_totalled['ASM Name'] == 'Grand Total'].index
            if not grand_total_row_idx_dmt.empty:
                idx_dmt = grand_total_row_idx_dmt[0]
                dmt_totalled.at[idx_dmt, 'FTD'] = accurate_grand_total_ftd_dmt
                dmt_totalled.at[idx_dmt, 'DMT MTD'] = accurate_grand_total_dmt_mtd
                dmt_totalled.at[idx_dmt, 'DMT LMTD'] = accurate_grand_total_dmt_lmtd

                total_target_dmt = dmt_totalled.at[idx_dmt, 'Target_DMT']
                dmt_totalled.at[idx_dmt, 'ACH%'] = (dmt_totalled.at[idx_dmt, 'DMT MTD'] / total_target_dmt) * 100 if pd.notna(total_target_dmt) and total_target_dmt > 0 else 0

                total_dmt_lmtd_val = dmt_totalled.at[idx_dmt, 'DMT LMTD']
                dmt_totalled.at[idx_dmt, 'LMTD %'] = (dmt_totalled.at[idx_dmt, 'DMT MTD'] / total_dmt_lmtd_val) * 100 if pd.notna(total_dmt_lmtd_val) and total_dmt_lmtd_val > 0 else 0

        except Exception as e:
            st.error(f"❌ Error processing DMT report data: {e}")
            dmt_totalled = pd.DataFrame()

        # --- Head-wise GTV Report Generation (unchanged) ---
        gtv_display_for_grouping = gtv_df.rename(columns={
                'ASM': 'ASM Name', 'Count_Single': 'FTD', 'Used_Code_Count_Single': 'FTD ID',
                'Count_Cur': 'GTV MTD', 'Used_Code_Count_Cur': 'MTD ID',
                'Count_Last': 'GTV LMTD', 'Used_Code_Count_Last': 'LMTD ID'
            }).reindex(columns=['Head', 'ASM Name', 'City', 'Target_GTV', 'FTD', 'GTV MTD', 'ACH%', 'GTV LMTD', 'LMTD %', 'FTD ID', 'MTD ID', 'LMTD ID'])
        
        head_wise_gtv_base_df = gtv_display_for_grouping.copy() 
        
        head_wise_gtv_numeric_cols = [
            'Target_GTV', 'FTD', 'GTV MTD', 'GTV LMTD', 
            'FTD ID', 'MTD ID', 'LMTD ID' 
        ]
        
        head_wise_summary_raw = head_wise_gtv_base_df.groupby('Head', as_index=False)[head_wise_gtv_numeric_cols].sum()
        
        if 'ACH%' not in head_wise_summary_raw.columns:
            head_wise_summary_raw['ACH%'] = 0.0
        if 'LMTD %' not in head_wise_summary_raw.columns:
            head_wise_summary_raw['LMTD %'] = 0.0

        head_wise_totalled = add_subtotals_and_total(head_wise_summary_raw, group_col='Head', include_asm_name=False, include_subtotals=False)
        
        final_head_wise_cols = ['Head', 'Target_GTV', 'FTD', 'GTV MTD', 'ACH%', 'GTV LMTD', 'LMTD %', 'FTD ID', 'MTD ID', 'LMTD ID']
        head_wise_totalled = head_wise_totalled.reindex(columns=final_head_wise_cols)

        # --- MODIFICATION START: NEW DMT City-wise Report Generation ---
     
        dmt_display_for_grouping = dmt_df.rename(columns={
                'ASM': 'ASM Name', 'Count_Single_DMT': 'FTD', 'Used_Code_Count_Single_DMT': 'FTD ID',
                'Count_Cur_DMT': 'DMT MTD', 'Used_Code_Count_Cur_DMT': 'MTD ID',
                'Count_Last_DMT': 'DMT LMTD', 'Used_Code_Count_Last_DMT': 'LMTD ID'
            }).reindex(columns=['Head', 'ASM Name', 'City', 'Target_DMT', 'FTD', 'DMT MTD', 'ACH%', 'DMT LMTD', 'LMTD %', 'FTD ID', 'MTD ID', 'LMTD ID'])

        city_wise_dmt_base_df = dmt_display_for_grouping.copy()

     
        city_wise_dmt_numeric_cols = [
            'Target_DMT', 'FTD', 'DMT MTD', 'DMT LMTD',
            'FTD ID', 'MTD ID', 'LMTD ID'
        ]

        city_wise_summary_raw_dmt = city_wise_dmt_base_df.groupby('City', as_index=False)[city_wise_dmt_numeric_cols].sum()

        if 'ACH%' not in city_wise_summary_raw_dmt.columns:
            city_wise_summary_raw_dmt['ACH%'] = 0.0
        if 'LMTD %' not in city_wise_summary_raw_dmt.columns:
            city_wise_summary_raw_dmt['LMTD %'] = 0.0

        
        city_wise_dmt_totalled = add_subtotals_and_total(city_wise_summary_raw_dmt, group_col='City', include_asm_name=False, include_subtotals=False)

      
        final_city_wise_dmt_cols = ['City', 'Target_DMT', 'FTD', 'DMT MTD', 'ACH%', 'DMT LMTD', 'LMTD %', 'FTD ID', 'MTD ID', 'LMTD ID']
        city_wise_dmt_totalled = city_wise_dmt_totalled.reindex(columns=final_city_wise_dmt_cols)
       
        consolidated_excel_filename = os.path.join(folder_path, f"Daily_Reports_{single_date.strftime('%Y-%m-%d')}.xlsx")

        sheets_to_write = {
            'GTV Report': gtv_totalled,
            'DMT Report': dmt_totalled,
            'GTV Report (Head-wise)': head_wise_totalled,
            'DMT Report (City-wise)': city_wise_dmt_totalled 
        }

        if create_multi_sheet_excel_report(sheets_to_write, consolidated_excel_filename, single_date):
            st.success(f"✅ All reports consolidated and saved to: {consolidated_excel_filename}")
        else:
            st.error(f"❌ Failed to save consolidated reports to Excel.")

    else:
        st.warning("Report could not be generated. Please ensure the ASM file exists and there is data in the database for the selected period.")

    st.success("All requested reports have been processed and saved.")
