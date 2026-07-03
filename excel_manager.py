# excel_manager.py

import os
import shutil
from datetime import datetime
import openpyxl
import streamlit as st
from tournament import MATCHES_DATA

TEMPLATE_FILE = "Predict the Winner_FIFA World Cup 2026.xlsx"
MASTER_FILE = "master.xlsx"

# Determine if Google Sheets backend is configured in Streamlit secrets
def is_gsheets_enabled():
    return "gspread_credentials" in st.secrets and "spreadsheet_id" in st.secrets

def get_gsheets_client():
    import gspread
    from google.oauth2.service_account import Credentials
    scope = [
        "https://spreadsheets.google.com/feeds",
        "https://www.googleapis.com/auth/drive"
    ]
    creds_dict = st.secrets["gspread_credentials"]
    creds = Credentials.from_service_account_info(creds_dict, scopes=scope)
    return gspread.authorize(creds)

def get_gsheets_spreadsheet():
    client = get_gspread_client()
    return client.open_by_key(st.secrets["spreadsheet_id"])

def get_safe_sheet_name(employee_id, name):
    """
    Creates a safe sheet name for Excel/Google Sheets (max 31 chars, no special characters).
    """
    clean_name = "".join([c for c in name if c.isalnum() or c in " _-"])
    sheet_name = f"{employee_id}_{clean_name}"
    for char in r"\/?*:[ ]":
        sheet_name = sheet_name.replace(char, "_")
    return sheet_name[:31]

# -------------------------------------------------------------
# GOOGLE SHEETS IMPLEMENTATION
# -------------------------------------------------------------

def initialize_master_gsheets():
    sh = get_gsheets_spreadsheet()
    all_sheets = [ws.title for ws in sh.worksheets()]
    if "Master" not in all_sheets:
        # Create master sheet as the first sheet
        ws = sh.add_worksheet(title="Master", rows=1000, cols=5)
        ws.append_row(["Name", "Employee ID", "Department", "Total Score", "Submission Time"])
    
    if "Matches" not in all_sheets:
        raise ValueError(
            "Google Sheet is missing the 'Matches' template worksheet. "
            "Please import 'Predict the Winner_FIFA World Cup 2026.xlsx' "
            "as a sheet named 'Matches' in your Google Sheet first."
        )

def employee_id_exists_gsheets(employee_id):
    sh = get_gsheets_spreadsheet()
    ws = sh.worksheet("Master")
    rows = ws.get_all_values()
    if len(rows) <= 1:
        return False
    for r in rows[1:]:
        if len(r) > 1 and str(r[1]).strip() == str(employee_id).strip():
            return True
    return False

def submit_predictions_gsheets(employee_id, name, department, predictions):
    sh = get_gsheets_spreadsheet()
    if employee_id_exists_gsheets(employee_id):
        raise ValueError(f"Employee ID '{employee_id}' has already submitted predictions.")
        
    safe_name = get_safe_sheet_name(employee_id, name)
    all_sheets = [ws.title for ws in sh.worksheets()]
    if safe_name in all_sheets:
        raise ValueError(f"A submission sheet with name '{safe_name}' already exists.")
        
    template_ws = sh.worksheet("Matches")
    # Clone template matches sheet
    new_ws = sh.duplicate_worksheet(source_sheet_id=template_ws.id, new_sheet_name=safe_name, insert_sheet_index=1)
    
    rows = new_ws.get_all_values()
    matches_rows = template_ws.get_all_values()
    
    # Write predictions into cloned sheet grid in memory
    for match_no, pred in predictions.items():
        if match_no not in MATCHES_DATA:
            continue
        row = MATCHES_DATA[match_no]["excel_row"]
        r_idx = row - 1
        
        winner = pred.get("winner") or ""
        margin = pred.get("margin")
        
        rows[r_idx][5] = winner # Column F
        rows[r_idx][8] = str(margin) if margin is not None else "1"
        
    # Copy current actual results from the main Matches template sheet
    for match_no in MATCHES_DATA:
        row = MATCHES_DATA[match_no]["excel_row"]
        r_idx = row - 1
        rows[r_idx][12] = matches_rows[r_idx][12] # Column M
        rows[r_idx][13] = matches_rows[r_idx][13] # Column N
        
    # Update grid back to Google Sheet in a single request
    new_ws.update('A1', rows)
    
    # Append registration details to Master sheet
    master_ws = sh.worksheet("Master")
    score_formula = f"='{safe_name}'!N1"
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    master_ws.append_row([name, str(employee_id), department, score_formula, timestamp], value_input_option='USER_ENTERED')

def get_actual_results_gsheets():
    sh = get_gsheets_spreadsheet()
    ws = sh.worksheet("Matches")
    rows = ws.get_all_values()
    
    actuals = {}
    for match_no, m_info in MATCHES_DATA.items():
        row = m_info["excel_row"]
        r_idx = row - 1
        
        winner = None
        margin = None
        if r_idx < len(rows):
            row_cells = rows[r_idx]
            if len(row_cells) > 12 and row_cells[12]:
                winner = str(row_cells[12]).strip()
            if len(row_cells) > 13 and row_cells[13]:
                try:
                    margin = int(row_cells[13])
                except ValueError:
                    pass
                    
        actuals[match_no] = {
            "winner": winner,
            "margin": margin
        }
    return actuals

def update_actuals_gsheets(actual_results):
    sh = get_gsheets_spreadsheet()
    exclude_sheets = {"Matches", "Master"}
    all_sheets = [ws.title for ws in sh.worksheets()]
    
    data = []
    
    # Update Matches sheet
    for match_no, act in actual_results.items():
        row = MATCHES_DATA[match_no]["excel_row"]
        winner = act.get("winner") or ""
        margin = act.get("margin")
        margin_str = str(margin) if margin is not None else ""
        
        data.append({
            'range': f"'Matches'!M{row}:N{row}",
            'values': [[winner, margin_str]]
        })
        
    # Update all employee sheets
    for sheet_name in all_sheets:
        if sheet_name in exclude_sheets:
            continue
        for match_no, act in actual_results.items():
            row = MATCHES_DATA[match_no]["excel_row"]
            winner = act.get("winner") or ""
            margin = act.get("margin")
            margin_str = str(margin) if margin is not None else ""
            
            data.append({
                'range': f"'{sheet_name}'!M{row}:N{row}",
                'values': [[winner, margin_str]]
            })
            
    # Batch update ranges in single call
    sh.batch_update(data)

def read_all_submissions_gsheets():
    sh = get_gsheets_spreadsheet()
    master_ws = sh.worksheet("Master")
    master_rows = master_ws.get_all_values()
    if len(master_rows) <= 1:
        return []
        
    submissions = []
    safe_names = []
    
    for r in master_rows[1:]:
        if not r or len(r) < 5:
            continue
        name, emp_id, dept, _, sub_time = r[:5]
        if not emp_id:
            continue
        emp_id = str(emp_id).strip()
        name = str(name).strip()
        dept = str(dept).strip()
        
        safe_name = get_safe_sheet_name(emp_id, name)
        safe_names.append(safe_name)
        
        submissions.append({
            "employee_id": emp_id,
            "name": name,
            "department": dept,
            "submission_time": sub_time,
            "predictions": {}
        })
        
    if safe_names:
        # Batch load A1:T32 grid for all employee sheets to minimize API overhead
        ranges = [f"'{name}'!A1:T32" for name in safe_names]
        batch_data = sh.batch_get(ranges)
        
        for idx, sheet_grid in enumerate(batch_data):
            predictions = {}
            for match_no, m_info in MATCHES_DATA.items():
                row = m_info["excel_row"]
                r_idx = row - 1
                
                winner = None
                margin = None
                if r_idx < len(sheet_grid):
                    row_cells = sheet_grid[r_idx]
                    if len(row_cells) > 5 and row_cells[5]:
                        winner = str(row_cells[5]).strip()
                    if len(row_cells) > 8 and row_cells[8]:
                        try:
                            margin = int(row_cells[8])
                        except ValueError:
                            pass
                            
                predictions[match_no] = {
                    "winner": winner,
                    "margin": margin if margin is not None else 1
                }
            submissions[idx]["predictions"] = predictions
            
    return submissions

def load_default_predictions_gsheets():
    sh = get_gsheets_spreadsheet()
    ws = sh.worksheet("Matches")
    rows = ws.get_all_values()
    
    predictions = {}
    for match_no, m_info in MATCHES_DATA.items():
        row = m_info["excel_row"]
        r_idx = row - 1
        
        winner = None
        margin = None
        if r_idx < len(rows):
            row_cells = rows[r_idx]
            if len(row_cells) > 5 and row_cells[5]:
                winner = str(row_cells[5]).strip()
            if len(row_cells) > 8 and row_cells[8]:
                try:
                    margin = int(row_cells[8])
                except ValueError:
                    pass
                    
        predictions[match_no] = {
            "winner": winner,
            "margin": margin if margin is not None else 1
        }
    return predictions

# -------------------------------------------------------------
# LOCAL EXCEL IMPLEMENTATION (FALLBACK)
# -------------------------------------------------------------

def initialize_master_local():
    if not os.path.exists(MASTER_FILE):
        if not os.path.exists(TEMPLATE_FILE):
            raise FileNotFoundError(f"Template file '{TEMPLATE_FILE}' not found.")
        shutil.copy(TEMPLATE_FILE, MASTER_FILE)
        
    wb = openpyxl.load_workbook(MASTER_FILE)
    if "Master" not in wb.sheetnames:
        ws = wb.create_sheet("Master", 0)
        ws.append(["Name", "Employee ID", "Department", "Total Score", "Submission Time"])
        wb.save(MASTER_FILE)
    wb.close()

def employee_id_exists_local(employee_id):
    initialize_master_local()
    wb = openpyxl.load_workbook(MASTER_FILE, data_only=True)
    ws = wb["Master"]
    
    exists = False
    for r in range(2, ws.max_row + 1):
        cell_val = ws.cell(row=r, column=2).value
        if cell_val is not None and str(cell_val).strip() == str(employee_id).strip():
            exists = True
            break
            
    wb.close()
    return exists

def submit_predictions_local(employee_id, name, department, predictions):
    initialize_master_local()
    if employee_id_exists_local(employee_id):
        raise ValueError(f"Employee ID '{employee_id}' has already submitted predictions.")
        
    wb = openpyxl.load_workbook(MASTER_FILE)
    safe_name = get_safe_sheet_name(employee_id, name)
    if safe_name in wb.sheetnames:
        raise ValueError(f"A submission sheet with name '{safe_name}' already exists.")
        
    source_sheet = wb["Matches"]
    new_sheet = wb.copy_worksheet(source_sheet)
    new_sheet.title = safe_name
    
    for match_no, pred in predictions.items():
        if match_no not in MATCHES_DATA:
            continue
        row = MATCHES_DATA[match_no]["excel_row"]
        winner = pred.get("winner")
        margin = pred.get("margin")
        
        new_sheet[f"F{row}"] = winner if winner else ""
        new_sheet[f"I{row}"] = int(margin) if margin is not None else 1
            
    for match_no, m_info in MATCHES_DATA.items():
        row = m_info["excel_row"]
        act_winner = source_sheet[f"M{row}"].value
        act_margin = source_sheet[f"N{row}"].value
        new_sheet[f"M{row}"] = act_winner if act_winner is not None else ""
        new_sheet[f"N{row}"] = act_margin if act_margin is not None else ""

    master_sheet = wb["Master"]
    score_formula = f"='{safe_name}'!N1"
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    master_sheet.append([name, str(employee_id), department, score_formula, timestamp])
    
    wb.save(MASTER_FILE)
    wb.close()

def get_actual_results_local():
    initialize_master_local()
    wb = openpyxl.load_workbook(MASTER_FILE, data_only=True)
    ws = wb["Matches"]
    
    actuals = {}
    for match_no, m_info in MATCHES_DATA.items():
        row = m_info["excel_row"]
        winner = ws[f"M{row}"].value
        margin = ws[f"N{row}"].value
        
        actuals[match_no] = {
            "winner": str(winner) if winner is not None else None,
            "margin": int(margin) if margin is not None else None
        }
    wb.close()
    return actuals

def update_actuals_local(actual_results):
    initialize_master_local()
    wb = openpyxl.load_workbook(MASTER_FILE)
    
    matches_sheet = wb["Matches"]
    for match_no, act in actual_results.items():
        if match_no not in MATCHES_DATA:
            continue
        row = MATCHES_DATA[match_no]["excel_row"]
        winner = act.get("winner")
        margin = act.get("margin")
        
        matches_sheet[f"M{row}"] = winner if winner else ""
        matches_sheet[f"N{row}"] = int(margin) if margin is not None else ""
            
    exclude_sheets = {"Matches", "Master"}
    for sheet_name in wb.sheetnames:
        if sheet_name in exclude_sheets:
            continue
            
        ws = wb[sheet_name]
        for match_no, act in actual_results.items():
            if match_no not in MATCHES_DATA:
                continue
            row = MATCHES_DATA[match_no]["excel_row"]
            winner = act.get("winner")
            margin = act.get("margin")
            
            ws[f"M{row}"] = winner if winner else ""
            ws[f"N{row}"] = int(margin) if margin is not None else ""
                
    wb.save(MASTER_FILE)
    wb.close()

def read_all_submissions_local():
    initialize_master_local()
    wb = openpyxl.load_workbook(MASTER_FILE, data_only=True)
    master_sheet = wb["Master"]
    submissions = []
    
    for r in range(2, master_sheet.max_row + 1):
        name = master_sheet.cell(row=r, column=1).value
        emp_id = master_sheet.cell(row=r, column=2).value
        dept = master_sheet.cell(row=r, column=3).value
        sub_time = master_sheet.cell(row=r, column=5).value
        
        if not emp_id:
            continue
            
        emp_id = str(emp_id).strip()
        name = str(name).strip() if name else ""
        dept = str(dept).strip() if dept else ""
        
        safe_name = get_safe_sheet_name(emp_id, name)
        predictions = {}
        
        if safe_name in wb.sheetnames:
            ws = wb[safe_name]
            for match_no, m_info in MATCHES_DATA.items():
                row = m_info["excel_row"]
                winner = ws[f"F{row}"].value
                margin = ws[f"I{row}"].value
                
                predictions[match_no] = {
                    "winner": str(winner).strip() if winner is not None else None,
                    "margin": int(margin) if margin is not None else 1
                }
        else:
            for match_no in MATCHES_DATA:
                predictions[match_no] = {"winner": None, "margin": 1}
                
        submissions.append({
            "employee_id": emp_id,
            "name": name,
            "department": dept,
            "submission_time": sub_time,
            "predictions": predictions
        })
        
    wb.close()
    return submissions

def load_default_predictions_local():
    wb = openpyxl.load_workbook(TEMPLATE_FILE, data_only=True)
    ws = wb["Matches"]
    
    predictions = {}
    for match_no, m_info in MATCHES_DATA.items():
        row = m_info["excel_row"]
        winner = ws[f"F{row}"].value
        margin = ws[f"I{row}"].value
        
        predictions[match_no] = {
            "winner": str(winner).strip() if winner is not None else None,
            "margin": int(margin) if margin is not None else 1
        }
    wb.close()
    return predictions


# -------------------------------------------------------------
# UNIFIED PUBLIC API INTERFACE
# -------------------------------------------------------------

def initialize_master_if_needed():
    if is_gsheets_enabled():
        initialize_master_gsheets()
    else:
        initialize_master_local()

def employee_id_exists(employee_id):
    if is_gsheets_enabled():
        return employee_id_exists_gsheets(employee_id)
    else:
        return employee_id_exists_local(employee_id)

def submit_predictions(employee_id, name, department, predictions):
    if is_gsheets_enabled():
        submit_predictions_gsheets(employee_id, name, department, predictions)
    else:
        submit_predictions_local(employee_id, name, department, predictions)

def get_actual_results():
    if is_gsheets_enabled():
        return get_actual_results_gsheets()
    else:
        return get_actual_results_local()

def update_actuals(actual_results):
    if is_gsheets_enabled():
        update_actuals_gsheets(actual_results)
    else:
        update_actuals_local(actual_results)

def read_all_submissions():
    if is_gsheets_enabled():
        return read_all_submissions_gsheets()
    else:
        return read_all_submissions_local()

def load_default_predictions():
    if is_gsheets_enabled():
        return load_default_predictions_gsheets()
    else:
        return load_default_predictions_local()
