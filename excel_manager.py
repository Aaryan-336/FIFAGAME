# excel_manager.py

import os
import shutil
import json
from datetime import datetime
import openpyxl
import streamlit as st
from tournament import MATCHES_DATA

TEMPLATE_FILE = "Predict the Winner_FIFA World Cup 2026.xlsx"
MASTER_FILE = "master.xlsx"
MATCH_TEAMS_FILE = "match_teams.json"

def get_safe_sheet_name(employee_id, name):
    """
    Returns a safe sheet name for openpyxl (max 31 chars, no forbidden chars).
    """
    safe_id = str(employee_id).strip()
    safe_name = str(name).strip()
    combined = f"{safe_id}_{safe_name}"
    for char in ['*', '?', ':', '/', '\\', '[', ']']:
        combined = combined.replace(char, '')
    return combined[:31]

# Determine if Supabase backend is configured in Streamlit secrets
def is_supabase_enabled():
    try:
        return "supabase_url" in st.secrets and "supabase_key" in st.secrets
    except Exception:
        return False

def get_supabase_client():
    from supabase import create_client
    url = st.secrets["supabase_url"]
    key = st.secrets["supabase_key"]
    return create_client(url, key)

# -------------------------------------------------------------
# SUPABASE IMPLEMENTATION
# -------------------------------------------------------------

def employee_id_exists_supabase(employee_id):
    supabase = get_supabase_client()
    response = supabase.table("predictions").select("employee_id").eq("employee_id", str(employee_id).strip()).execute()
    return len(response.data) > 0

def submit_predictions_supabase(employee_id, name, department, predictions):
    supabase = get_supabase_client()
    if employee_id_exists_supabase(employee_id):
        raise ValueError(f"Employee ID '{employee_id}' has already submitted predictions.")
        
    data = {
        "employee_id": str(employee_id).strip(),
        "employee_name": name.strip(),
        "department": department.strip() if department else None,
        "predictions_json": predictions,
        "submitted_at": datetime.now().isoformat()
    }
    supabase.table("predictions").insert(data).execute()

def get_actual_results_supabase():
    supabase = get_supabase_client()
    response = supabase.table("actual_results").select("results_json").eq("id", 1).execute()
    if response.data:
        # Load margins, default to 1 if None
        results = response.data[0]["results_json"]
        for match_no in results:
            if results[match_no].get("margin") is None:
                results[match_no]["margin"] = 1
        return results
    else:
        # Default starting values
        return {m_no: {"winner": None, "margin": 1} for m_no in MATCHES_DATA}

def update_actuals_supabase(actual_results):
    supabase = get_supabase_client()
    data = {
        "id": 1,
        "results_json": actual_results,
        "updated_at": datetime.now().isoformat()
    }
    supabase.table("actual_results").upsert(data).execute()

def read_all_submissions_supabase():
    supabase = get_supabase_client()
    response = supabase.table("predictions").select("*").execute()
    submissions = []
    for row in response.data:
        predictions = row["predictions_json"]
        # Default margins to 1 if None
        for m_no in predictions:
            if predictions[m_no].get("margin") is None:
                predictions[m_no]["margin"] = 1
                
        submissions.append({
            "employee_id": row["employee_id"],
            "name": row["employee_name"],
            "department": row["department"] or "",
            "submission_time": row["submitted_at"],
            "predictions": predictions
        })
    return submissions

def load_default_predictions_supabase():
    # Load initial default values from the template Excel sheet
    return load_default_predictions_local()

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
    if is_supabase_enabled():
        pass # Created via DDL in Supabase Console
    else:
        initialize_master_local()

def employee_id_exists(employee_id):
    if is_supabase_enabled():
        return employee_id_exists_supabase(employee_id)
    else:
        return employee_id_exists_local(employee_id)

def submit_predictions(employee_id, name, department, predictions):
    if is_supabase_enabled():
        submit_predictions_supabase(employee_id, name, department, predictions)
    else:
        submit_predictions_local(employee_id, name, department, predictions)

def get_actual_results():
    if is_supabase_enabled():
        return get_actual_results_supabase()
    else:
        return get_actual_results_local()

def update_actuals(actual_results):
    if is_supabase_enabled():
        update_actuals_supabase(actual_results)
    else:
        update_actuals_local(actual_results)

def read_all_submissions():
    if is_supabase_enabled():
        return read_all_submissions_supabase()
    else:
        return read_all_submissions_local()

def load_default_predictions():
    if is_supabase_enabled():
        return load_default_predictions_supabase()
    else:
        return load_default_predictions_local()

# -------------------------------------------------------------
# MATCH TEAMS OVERRIDES (ADMIN CUSTOMIZATION)
# -------------------------------------------------------------

def get_match_teams_local():
    if os.path.exists(MATCH_TEAMS_FILE):
        try:
            with open(MATCH_TEAMS_FILE, "r") as f:
                return json.load(f)
        except Exception:
            pass
    # Fallback to default teams configured in tournament.MATCHES_DATA
    return {
        "97": {"team1": "Morocco", "team2": "France"},
        "98": {"team1": "Spain", "team2": "USA"},
        "99": {"team1": "Brazil", "team2": "England"},
        "100": {"team1": "Argentina or Cabo Verde", "team2": "Switzerland or Algeria"}
    }

def update_match_teams_local(match_teams):
    with open(MATCH_TEAMS_FILE, "w") as f:
        json.dump(match_teams, f, indent=4)
        
    # Attempt to update Excel files B & D columns for QF rows
    for filename in [MASTER_FILE, TEMPLATE_FILE]:
        if os.path.exists(filename):
            try:
                wb = openpyxl.load_workbook(filename)
                ws = wb["Matches"]
                for m_no, teams in match_teams.items():
                    if m_no in MATCHES_DATA:
                        row = MATCHES_DATA[m_no]["excel_row"]
                        ws[f"B{row}"] = teams["team1"]
                        ws[f"D{row}"] = teams["team2"]
                wb.save(filename)
                wb.close()
            except Exception:
                pass

def get_match_teams_supabase():
    try:
        supabase = get_supabase_client()
        response = supabase.table("actual_results").select("results_json").eq("id", 2).execute()
        if response.data:
            return response.data[0]["results_json"]
    except Exception:
        pass
    return get_match_teams_local()

def update_match_teams_supabase(match_teams):
    # Save locally first
    update_match_teams_local(match_teams)
    
    # Save to Supabase (id=2)
    supabase = get_supabase_client()
    data = {
        "id": 2,
        "results_json": match_teams,
        "updated_at": datetime.now().isoformat()
    }
    supabase.table("actual_results").upsert(data).execute()

def get_match_teams():
    if is_supabase_enabled():
        return get_match_teams_supabase()
    else:
        return get_match_teams_local()

def update_match_teams(match_teams):
    if is_supabase_enabled():
        update_match_teams_supabase(match_teams)
    else:
        update_match_teams_local(match_teams)

# -------------------------------------------------------------
# DELETE SUBMISSION (ADMIN FUNCTIONALITY)
# -------------------------------------------------------------

def delete_submission_supabase(employee_id):
    supabase = get_supabase_client()
    supabase.table("predictions").delete().eq("employee_id", str(employee_id).strip()).execute()

def delete_submission_local(employee_id, name):
    initialize_master_local()
    if os.path.exists(MASTER_FILE):
        try:
            wb = openpyxl.load_workbook(MASTER_FILE)
            
            # 1. Remove prediction sheet
            safe_name = get_safe_sheet_name(employee_id, name)
            if safe_name in wb.sheetnames:
                std = wb[safe_name]
                wb.remove(std)
                
            # 2. Remove row from Master sheet
            if "Master" in wb.sheetnames:
                ws = wb["Master"]
                row_to_delete = None
                for r in range(2, ws.max_row + 1):
                    cell_val = ws.cell(row=r, column=2).value
                    if cell_val is not None and str(cell_val).strip() == str(employee_id).strip():
                        row_to_delete = r
                        break
                if row_to_delete is not None:
                    ws.delete_rows(row_to_delete, 1)
                    
            wb.save(MASTER_FILE)
            wb.close()
        except Exception:
            pass

def delete_submission(employee_id, name):
    if is_supabase_enabled():
        delete_submission_supabase(employee_id)
    else:
        delete_submission_local(employee_id, name)
