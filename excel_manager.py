# excel_manager.py

import os
import shutil
from datetime import datetime
import openpyxl
from tournament import MATCHES_DATA

TEMPLATE_FILE = "Predict the Winner_FIFA World Cup 2026.xlsx"
MASTER_FILE = "master.xlsx"

def initialize_master_if_needed():
    """
    Ensures master.xlsx exists and has the Master sheet.
    If it doesn't exist, copies the template and adds the Master sheet.
    """
    if not os.path.exists(MASTER_FILE):
        if not os.path.exists(TEMPLATE_FILE):
            raise FileNotFoundError(f"Template file '{TEMPLATE_FILE}' not found. Cannot initialize '{MASTER_FILE}'.")
        # Copy template to master
        shutil.copy(TEMPLATE_FILE, MASTER_FILE)
        
    # Verify/create the 'Master' sheet
    wb = openpyxl.load_workbook(MASTER_FILE)
    if "Master" not in wb.sheetnames:
        # Create as the first sheet
        ws = wb.create_sheet("Master", 0)
        ws.append(["Name", "Employee ID", "Department", "Total Score", "Submission Time"])
        wb.save(MASTER_FILE)
    wb.close()

def get_safe_sheet_name(employee_id, name):
    """
    Creates a safe sheet name for Excel (max 31 chars, no special characters).
    """
    # Remove invalid sheet name chars: \ / ? * : [ ]
    clean_name = "".join([c for c in name if c.isalnum() or c in " _-"])
    sheet_name = f"{employee_id}_{clean_name}"
    for char in r"\/?*:[ ]":
        sheet_name = sheet_name.replace(char, "_")
    return sheet_name[:31]

def employee_id_exists(employee_id):
    """
    Checks if the employee ID has already submitted predictions.
    """
    initialize_master_if_needed()
    wb = openpyxl.load_workbook(MASTER_FILE, data_only=True)
    ws = wb["Master"]
    
    # Check rows in Master sheet (skip header row)
    exists = False
    for r in range(2, ws.max_row + 1):
        cell_val = ws.cell(row=r, column=2).value
        if cell_val is not None and str(cell_val).strip() == str(employee_id).strip():
            exists = True
            break
            
    wb.close()
    return exists

def submit_predictions(employee_id, name, department, predictions):
    """
    Clones the Matches sheet, writes user predictions, and updates the Master sheet.
    """
    initialize_master_if_needed()
    
    # Check for duplicate Employee ID
    if employee_id_exists(employee_id):
        raise ValueError(f"Employee ID '{employee_id}' has already submitted predictions.")
        
    wb = openpyxl.load_workbook(MASTER_FILE)
    
    # Generate safe sheet name
    safe_name = get_safe_sheet_name(employee_id, name)
    if safe_name in wb.sheetnames:
        # In case the sanitized name already exists in workbook
        raise ValueError(f"A submission sheet with name '{safe_name}' already exists.")
        
    # Copy Matches sheet to create employee's sheet
    source_sheet = wb["Matches"]
    new_sheet = wb.copy_worksheet(source_sheet)
    new_sheet.title = safe_name
    
    # Write predictions into the new sheet
    for match_no, pred in predictions.items():
        if match_no not in MATCHES_DATA:
            continue
        row = MATCHES_DATA[match_no]["excel_row"]
        winner = pred.get("winner")
        margin = pred.get("margin")
        
        # Write Winner to Column F
        new_sheet[f"F{row}"] = winner if winner else ""
        
        # Write Victory Margin to Column I
        if margin is not None:
            try:
                new_sheet[f"I{row}"] = int(margin)
            except (ValueError, TypeError):
                new_sheet[f"I{row}"] = ""
        else:
            new_sheet[f"I{row}"] = ""
            
    # Read current actual results from the main Matches sheet to sync columns M and N
    for match_no, m_info in MATCHES_DATA.items():
        row = m_info["excel_row"]
        act_winner = source_sheet[f"M{row}"].value
        act_margin = source_sheet[f"N{row}"].value
        
        new_sheet[f"M{row}"] = act_winner if act_winner is not None else ""
        new_sheet[f"N{row}"] = act_margin if act_margin is not None else ""

    # Append to Master summary sheet
    # N1 cell contains the formula SUM(Q5:Q32) which computes the employee's total score
    score_formula = f"='{safe_name}'!N1"
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    
    master_sheet = wb["Master"]
    master_sheet.append([name, str(employee_id), department, score_formula, timestamp])
    
    wb.save(MASTER_FILE)
    wb.close()

def get_actual_results():
    """
    Reads actual winners and margins from the template Matches sheet.
    """
    initialize_master_if_needed()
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

def update_actuals(actual_results):
    """
    Updates the actual winner and margin in the Matches template sheet,
    updates columns M and N in all employee sheets, and saves.
    """
    initialize_master_if_needed()
    wb = openpyxl.load_workbook(MASTER_FILE)
    
    # 1. Update the 'Matches' sheet
    matches_sheet = wb["Matches"]
    for match_no, act in actual_results.items():
        if match_no not in MATCHES_DATA:
            continue
        row = MATCHES_DATA[match_no]["excel_row"]
        winner = act.get("winner")
        margin = act.get("margin")
        
        matches_sheet[f"M{row}"] = winner if winner else ""
        if margin is not None:
            try:
                matches_sheet[f"N{row}"] = int(margin)
            except (ValueError, TypeError):
                matches_sheet[f"N{row}"] = ""
        else:
            matches_sheet[f"N{row}"] = ""
            
    # 2. Update all employee sheets (all sheets except Matches and Master)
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
            if margin is not None:
                try:
                    ws[f"N{row}"] = int(margin)
                except (ValueError, TypeError):
                    ws[f"N{row}"] = ""
            else:
                ws[f"N{row}"] = ""
                
    wb.save(MASTER_FILE)
    wb.close()

def read_all_submissions():
    """
    Loads all submissions from master.xlsx, including predictions from each sheet.
    """
    initialize_master_if_needed()
    wb = openpyxl.load_workbook(MASTER_FILE, data_only=True)
    
    # First, read metadata from the Master sheet
    master_sheet = wb["Master"]
    submissions = []
    
    # Row 1 is header: Name, Employee ID, Department, Total Score, Submission Time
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
        
        # Load predictions from this employee's sheet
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
            # If for some reason the sheet is missing, populate empty predictions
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

def load_default_predictions():
    """
    Loads the initial prediction values from the template Excel sheet.
    """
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

