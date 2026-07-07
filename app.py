# app.py

import streamlit as st
import pandas as pd
from datetime import datetime
import tournament
import scoring
import excel_manager

# Page Configuration
st.set_page_config(
    page_title="FIFA 2026 Prediction Portal",
    page_icon="⚽",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Initialize master file and session state on app load
excel_manager.initialize_master_if_needed()

# Load dynamic match team overrides
try:
    overrides = excel_manager.get_match_teams()
    for m_no, teams in overrides.items():
        if m_no in tournament.MATCHES_DATA:
            tournament.MATCHES_DATA[m_no]["default_team1"] = teams["team1"]
            tournament.MATCHES_DATA[m_no]["default_team2"] = teams["team2"]
except Exception as e:
    st.error(f"Error loading match team overrides: {e}")

# Session State Initialization
if "predictions" not in st.session_state:
    try:
        st.session_state.predictions = excel_manager.load_default_predictions()
    except Exception:
        # Fallback if template read fails
        st.session_state.predictions = {
            m_no: {"winner": None, "margin": 1} for m_no in tournament.MATCHES_DATA
        }

if "step" not in st.session_state:
    st.session_state.step = "form"

if "emp_name" not in st.session_state:
    st.session_state.emp_name = ""
if "emp_id" not in st.session_state:
    st.session_state.emp_id = ""
if "emp_dept" not in st.session_state:
    st.session_state.emp_dept = ""

# Cascading bracket resolution logic
st.session_state.predictions = tournament.clean_predictions(st.session_state.predictions)

# Ensure all prediction margins default to at least 1 in session state
for m_no in st.session_state.predictions:
    if st.session_state.predictions[m_no].get("margin") is None:
        st.session_state.predictions[m_no]["margin"] = 1

# Custom FIFA/Corporate Theming CSS
st.markdown("""
<style>
    /* Google Fonts */
    @import url('https://fonts.googleapis.com/css2?family=Outfit:wght@400;600;700&family=Inter:wght@400;500;600&display=swap');
    
    /* Define variables depending on Streamlit theme context */
    :root {
        --text-color-main: var(--text-color, #0F292F);
        --bg-color-main: var(--background-color, #F4F6F8);
        --card-bg: var(--secondary-background-color, #FFFFFF);
        --border-color: rgba(128, 128, 128, 0.15);
        --accent-gold: #D4AF37;
        --accent-brand: #0F292F;
        --badge-bg: rgba(15, 41, 47, 0.08);
        --badge-text: #0F292F;
        --time-label: #6C757D;
    }
    
    .stApp {
        background-color: var(--bg-color-main);
        color: var(--text-color-main);
        font-family: 'Inter', sans-serif;
    }
    
    /* Headers styling */
    h1, h2, h3, .stage-title {
        font-family: 'Outfit', sans-serif;
        color: var(--text-color-main) !important;
    }
    
    /* Stage section headers */
    .stage-section-header {
        background: linear-gradient(135deg, #0F292F 0%, #1A4D59 100%);
        color: #D4AF37 !important;
        padding: 12px 20px;
        border-radius: 8px;
        font-weight: 700;
        font-size: 1.25rem;
        margin-top: 30px;
        margin-bottom: 15px;
        font-family: 'Outfit', sans-serif;
        box-shadow: 0 4px 6px rgba(0,0,0,0.15);
        display: flex;
        justify-content: space-between;
        align-items: center;
        border: 1px solid rgba(212, 175, 55, 0.2);
    }
    
    /* Progress and Summary layout */
    .summary-card {
        background-color: var(--card-bg);
        color: var(--text-color-main);
        border-radius: 12px;
        padding: 20px;
        box-shadow: 0 4px 12px rgba(0,0,0,0.05);
        margin-bottom: 25px;
        border-left: 5px solid var(--accent-gold);
        border-top: 1px solid var(--border-color);
        border-right: 1px solid var(--border-color);
        border-bottom: 1px solid var(--border-color);
    }
    
    /* Custom Match Card styling */
    .match-header-badge {
        background-color: var(--border-color);
        color: var(--text-color-main);
        padding: 4px 10px;
        border-radius: 20px;
        font-size: 0.75rem;
        font-weight: 600;
        display: inline-block;
        margin-bottom: 6px;
        border: 1px solid rgba(128,128,128,0.2);
    }
    
    .match-time-label {
        font-size: 0.75rem;
        color: var(--text-color-main);
        opacity: 0.7;
        margin-bottom: 10px;
    }
    
    /* Buttons styling */
    .stButton>button {
        border-radius: 8px;
        font-family: 'Outfit', sans-serif;
        font-weight: 600;
    }
    
    /* Responsive Styling for Mobile Devices */
    @media (max-width: 768px) {
        h1 {
            font-size: 1.8rem !important;
        }
        h2 {
            font-size: 1.4rem !important;
        }
        h3 {
            font-size: 1.2rem !important;
        }
        .stage-section-header {
            font-size: 1.05rem !important;
            padding: 8px 12px !important;
            margin-top: 15px !important;
            margin-bottom: 10px !important;
        }
        .summary-card {
            padding: 15px !important;
            margin-bottom: 15px !important;
        }
        /* Make Tables / DataFrames scrollable horizontally on mobile */
        div[data-testid="stTable"] {
            overflow-x: auto !important;
            display: block !important;
            width: 100% !important;
        }
        div[data-testid="stDataFrame"] {
            overflow-x: auto !important;
        }
        /* Reduce block spacings in Streamlit for smaller screen paddings */
        .block-container {
            padding-left: 1rem !important;
            padding-right: 1rem !important;
            padding-top: 1.5rem !important;
        }
    }
</style>
""", unsafe_allow_html=True)

# Application Header Banner (Flex container for perfect responsive alignment)
st.markdown("""
<div style="display: flex; align-items: center; gap: 15px; margin-bottom: 20px; flex-wrap: wrap;">
    <span style="font-size: 3rem; line-height: 1;">🏆</span>
    <div>
        <h1 style="margin: 0; padding: 0; font-family: 'Outfit', sans-serif;">FIFA World Cup 2026 Prediction Portal</h1>
        <p style="color: #6C757D; margin: 2px 0 0 0; font-size: 0.95rem;">Internal Corporate Bracket Challenge</p>
    </div>
</div>
""", unsafe_allow_html=True)

# Main Navigation Tabs
tab_predict, tab_leaderboard, tab_admin = st.tabs([
    "🎯 Make Predictions", 
    "📊 Leaderboard", 
    "🛡️ Admin Portal"
])

# -------------------------------------------------------------
# TAB 1: MAKE PREDICTIONS
# -------------------------------------------------------------
with tab_predict:
    # STEP 1: SUCCESS SCREEN
    if st.session_state.step == "success":
        st.balloons()
        st.success("Your predictions have been successfully recorded.")
        
        st.markdown(f"""
        <div class="summary-card">
            <h3>Prediction Submitted!</h3>
            <p><strong>Employee ID:</strong> {st.session_state.emp_id}</p>
            <p><strong>Name:</strong> {st.session_state.emp_name}</p>
            <p><strong>Department:</strong> {st.session_state.emp_dept or "N/A"}</p>
            <p>Thank you for submitting your bracket. If the Admin enters match results, you'll see your rank on the Leaderboard tab.</p>
        </div>
        """, unsafe_allow_html=True)
        
        if st.button("Submit Another Prediction"):
            # Reset session state for new form submission
            st.session_state.emp_id = ""
            st.session_state.emp_name = ""
            st.session_state.emp_dept = ""
            st.session_state.predictions = excel_manager.load_default_predictions()
            st.session_state.step = "form"
            st.rerun()

    # STEP 2: CONFIRMATION SCREEN
    elif st.session_state.step == "review":
        st.subheader("Review Your Bracket Before Submitting")
        
        st.markdown(f"""
        <div class="summary-card">
            <h4>Employee Details</h4>
            <p><strong>Full Name:</strong> {st.session_state.emp_name}</p>
            <p><strong>Employee ID:</strong> {st.session_state.emp_id}</p>
            <p><strong>Department:</strong> {st.session_state.emp_dept or "N/A"}</p>
        </div>
        """, unsafe_allow_html=True)
        
        # Display predictions by stage
        resolved_teams = tournament.resolve_bracket(st.session_state.predictions)
        
        st.write("### Predicted Bracket Details")
        for stage in tournament.STAGES_ORDER:
            st.markdown(f"**{stage}**")
            stage_matches = [m for m, d in tournament.MATCHES_DATA.items() if d["stage"] == stage]
            stage_data = []
            for m_no in stage_matches:
                t1 = resolved_teams[m_no]["team1"]
                t2 = resolved_teams[m_no]["team2"]
                pred = st.session_state.predictions[m_no]
                winner = pred["winner"]
                margin = pred["margin"]
                stage_data.append({
                    "Match": f"Match {m_no}",
                    "Matchup": f"{t1} vs {t2}",
                    "Predicted Winner": winner,
                    "Predicted Margin": f"{margin} goals"
                })
            st.table(pd.DataFrame(stage_data))
            
        col_actions_1, col_actions_2 = st.columns(2)
        with col_actions_1:
            if st.button("⬅️ Edit Predictions", use_container_width=True):
                st.session_state.step = "form"
                st.rerun()
        with col_actions_2:
            if st.button("🚀 Confirm & Submit Bracket", type="primary", use_container_width=True):
                # Double-check for duplicate Employee ID to be safe
                if excel_manager.employee_id_exists(st.session_state.emp_id):
                    st.error("Duplicate Submission Error: This Employee ID has already submitted. Predictions cannot be modified.")
                else:
                    try:
                        excel_manager.submit_predictions(
                            employee_id=st.session_state.emp_id,
                            name=st.session_state.emp_name,
                            department=st.session_state.emp_dept,
                            predictions=st.session_state.predictions
                        )
                        st.session_state.step = "success"
                        st.rerun()
                    except Exception as e:
                        st.error(f"Error saving submission: {e}")

    # STEP 3: PREDICTION FORM
    else:
        # Collect Employee Info
        st.subheader("Employee Details")
        col_emp1, col_emp2, col_emp3 = st.columns(3)
        with col_emp1:
            emp_name = st.text_input("Full Name (required)", value=st.session_state.emp_name)
        with col_emp2:
            emp_id = st.text_input("Employee ID (required)", value=st.session_state.emp_id)
        with col_emp3:
            emp_dept = st.text_input("Department (optional)", value=st.session_state.emp_dept)
            
        # Update details in state
        st.session_state.emp_name = emp_name.strip()
        st.session_state.emp_id = emp_id.strip()
        st.session_state.emp_dept = emp_dept.strip()
        
        # Calculate Prediction Progress
        resolved_teams = tournament.resolve_bracket(st.session_state.predictions)
        predicted_count = 0
        total_matches = len(tournament.MATCHES_DATA)
        
        for m_no in tournament.MATCHES_DATA:
            pred = st.session_state.predictions.get(m_no, {})
            winner = pred.get("winner")
            if winner and not winner.startswith("Winner of Match") and not winner.startswith("Loser of Match") and winner != "0":
                predicted_count += 1
                
        # Progress Indicator Header
        st.markdown("<br>", unsafe_allow_html=True)
        col_prog_label, col_prog_bar = st.columns([1, 4])
        with col_prog_label:
            st.markdown(f"**Bracket Progress: {predicted_count} / {total_matches}**")
        with col_prog_bar:
            st.progress(predicted_count / total_matches)
            
        if predicted_count < total_matches:
            st.info("⚠️ Please complete winner and margin predictions for all matches in order of the rounds (earlier rounds unlock subsequent ones).")

        # Group and Display matches stage by stage
        for stage in tournament.STAGES_ORDER:
            st.markdown(f'<div class="stage-section-header">{stage}</div>', unsafe_allow_html=True)
            stage_matches = [m for m, d in tournament.MATCHES_DATA.items() if d["stage"] == stage]
            
            # Show cards in a clean layout
            # 2 columns for Quarterfinals, 1 column for others
            cols_count = 2 if stage == "Quarterfinals" else 1
            cols = st.columns(cols_count)
            
            for index, m_no in enumerate(stage_matches):
                col_index = index % cols_count
                m_info = tournament.MATCHES_DATA[m_no]
                t1 = resolved_teams[m_no]["team1"]
                t2 = resolved_teams[m_no]["team2"]
                
                # Check if teams are placeholders (prev rounds not completed)
                t1_is_placeholder = t1.startswith("Winner of Match") or t1.startswith("Loser of Match") or t1 == "0"
                t2_is_placeholder = t2.startswith("Winner of Match") or t2.startswith("Loser of Match") or t2 == "0"
                is_disabled = t1_is_placeholder or t2_is_placeholder
                
                with cols[col_index]:
                    with st.container(border=True):
                        # Card Header
                        st.markdown(f'<div class="match-header-badge">Match No. {m_no}</div>', unsafe_allow_html=True)
                        st.markdown(f'<div class="match-time-label">🕐 {m_info["date_str"]}</div>', unsafe_allow_html=True)
                        st.markdown(f"**{t1} vs {t2}**")
                        
                        if is_disabled:
                            st.warning("🔒 Pending results from previous rounds")
                        else:
                            # Dropdown options consisting only of the two teams
                            options = [t1, t2]
                            current_winner = st.session_state.predictions[m_no]["winner"]
                            
                            # Match index
                            default_idx = None
                            if current_winner in options:
                                default_idx = options.index(current_winner)
                                
                            selected_winner = st.selectbox(
                                "Predicted Winner",
                                options=options,
                                index=default_idx,
                                placeholder="Select Winner",
                                key=f"winner_{m_no}"
                            )
                            
                            # Cascading bracket trigger
                            if selected_winner != current_winner:
                                st.session_state.predictions[m_no]["winner"] = selected_winner
                                # Force clean and recalculation
                                st.session_state.predictions = tournament.clean_predictions(st.session_state.predictions)
                                st.rerun()
                                
                            # Victory Margin Numeric Input
                            current_margin = st.session_state.predictions[m_no]["margin"]
                            if current_margin is None:
                                current_margin = 1
                            
                            selected_margin = st.number_input(
                                "Victory Margin (Goal Difference)",
                                min_value=1,
                                value=int(current_margin),
                                step=1,
                                key=f"margin_{m_no}",
                                disabled=(selected_winner is None)
                            )
                            
                            # Always sync margin in state
                            st.session_state.predictions[m_no]["margin"] = selected_margin

        # Submit Form Validation
        st.markdown("<br><hr>", unsafe_allow_html=True)
        if st.button("Review predictions 🔍", type="primary", use_container_width=True):
            if not st.session_state.emp_name:
                st.error("Submission blocked: Please enter your Full Name.")
            elif not st.session_state.emp_id:
                st.error("Submission blocked: Please enter your Employee ID.")
            elif predicted_count < total_matches:
                st.error(f"Submission blocked: Please predict all {total_matches} matches before continuing. Currently predicted: {predicted_count}.")
            elif excel_manager.employee_id_exists(st.session_state.emp_id):
                st.error("Duplicate Submission blocked: A submission already exists for this Employee ID.")
            else:
                st.session_state.step = "review"
                st.rerun()

# -------------------------------------------------------------
# TAB 2: LEADERBOARD
# -------------------------------------------------------------
with tab_leaderboard:
    st.subheader("Corporate Standings & Predictions")
    
    # Reload and recalculate leaderboard
    actual_results = excel_manager.get_actual_results()
    submissions = excel_manager.read_all_submissions()
    
    if not submissions:
        st.info("No submissions found yet. Be the first to make a prediction!")
    else:
        # Rank submissions
        ranked_subs = scoring.rank_submissions(submissions, actual_results)
        
        # Build pandas DataFrame for visualization
        leaderboard_data = []
        current_rank = 0
        prev_sort_key = None
        
        for idx, sub in enumerate(ranked_subs):
            s_key = scoring.get_sort_key(sub["score_info"])
            # Shared rank for ties
            if s_key != prev_sort_key:
                current_rank = idx + 1
                prev_sort_key = s_key
                
            # Stage points summaries for detail columns
            stage_pts = sub["score_info"]["stage_scores"]
            
            leaderboard_data.append({
                "Rank": current_rank,
                "Name": sub["name"],
                "Employee ID": sub["employee_id"],
                "Department": sub["department"],
                "Total Score": sub["total_score"],
                "Correct Winners": sub["correct_winners"],
                "Final Pts": sub["score_info"]["match_scores"].get("104", {}).get("total_points", 0),
                "3rd Place Pts": sub["score_info"]["match_scores"].get("103", {}).get("total_points", 0),
                "SF Pts": stage_pts.get("Semifinals", 0),
                "QF Pts": stage_pts.get("Quarterfinals", 0),
                "Submission Time": sub["submission_time"]
            })
            
        df_leaderboard = pd.DataFrame(leaderboard_data)
        
        # Highlight top 3
        st.dataframe(
            df_leaderboard,
            use_container_width=True,
            hide_index=True,
            column_config={
                "Rank": st.column_config.NumberColumn(format="Rank %d"),
                "Total Score": st.column_config.NumberColumn(format="%d pts"),
                "Correct Winners": st.column_config.NumberColumn(format="%d matches")
            }
        )
        
        # Export Leaderboard & Predictions to Excel in memory on the fly
        import io
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df_leaderboard.to_excel(writer, sheet_name='Leaderboard', index=False)
            
            # Compile employee predictions details worksheet
            detail_rows = []
            for sub in ranked_subs:
                row_data = {
                    "Name": sub["name"],
                    "Employee ID": sub["employee_id"],
                    "Department": sub["department"],
                    "Total Score": sub["total_score"],
                    "Correct Winners": sub["correct_winners"]
                }
                for m_no in sorted(tournament.MATCHES_DATA.keys(), key=int):
                    pred = sub["predictions"].get(m_no, {})
                    row_data[f"Match {m_no} Winner"] = pred.get("winner") or ""
                    row_data[f"Match {m_no} Margin"] = pred.get("margin") or ""
                detail_rows.append(row_data)
                
            df_details = pd.DataFrame(detail_rows)
            df_details.to_excel(writer, sheet_name='Employee Predictions', index=False)
            
        excel_data = output.getvalue()
        
        st.download_button(
            label="📥 Export Leaderboard & Predictions to Excel (.xlsx)",
            data=excel_data,
            file_name=f"FIFA_2026_Leaderboard_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )
        
        # Details viewer
        st.markdown("<br><h4>Inspect Employee Bracket</h4>", unsafe_allow_html=True)
        selected_emp_name = st.selectbox(
            "Select employee to inspect their bracket predictions:",
            options=[sub["name"] for sub in ranked_subs]
        )
        
        if selected_emp_name:
            selected_sub = next(sub for sub in ranked_subs if sub["name"] == selected_emp_name)
            st.write(f"Showing predictions for: **{selected_sub['name']}** (ID: {selected_sub['employee_id']})")
            
            resolved_emp_teams = tournament.resolve_bracket(selected_sub["predictions"])
            details_list = []
            
            for m_no, m_info in tournament.MATCHES_DATA.items():
                t1 = resolved_emp_teams[m_no]["team1"]
                t2 = resolved_emp_teams[m_no]["team2"]
                pred = selected_sub["predictions"].get(m_no, {})
                act = actual_results.get(m_no, {})
                m_scores = selected_sub["score_info"]["match_scores"].get(m_no, {})
                
                details_list.append({
                    "Match": f"Match {m_no}",
                    "Stage": m_info["stage"],
                    "Matchup": f"{t1} vs {t2}",
                    "Predicted Winner": pred.get("winner"),
                    "Predicted Margin": f"{pred.get('margin')} goals" if pred.get('margin') else "",
                    "Actual Winner": act.get("winner") or "Pending",
                    "Actual Margin": f"{act.get('margin')} goals" if act.get('margin') else "Pending",
                    "Winner Pts": m_scores.get("winner_points", 0),
                    "Margin Pts": m_scores.get("margin_points", 0),
                    "Total Pts": m_scores.get("total_points", 0)
                })
            st.table(pd.DataFrame(details_list))

# -------------------------------------------------------------
# TAB 3: ADMIN PORTAL
# -------------------------------------------------------------
with tab_admin:
    st.subheader("Admin Result Entry Portal")
    st.write("Use this portal to enter the actual tournament results. All predictions will be scored against these entries.")
    
    # Admin password validation
    admin_password = st.text_input("🔑 Enter Admin Password", type="password")
    is_admin = (admin_password == "admin2026")
    
    if admin_password and not is_admin:
        st.error("Incorrect password. Access denied.")
        
    if is_admin:
        # Expander to edit Quarterfinals match recipients (default teams)
        with st.expander("✏️ Edit Quarterfinals Teams (Match Recipients)"):
            st.write("Use this form to change the starting teams for the Quarterfinals. Note: saving these changes will reset any incompatible user predictions.")
            
            # Load current overrides to display
            current_teams = excel_manager.get_match_teams()
            updated_teams = {}
            
            # Display text inputs for each QF match
            for m_no in ["97", "98", "99", "100"]:
                st.markdown(f"**Match {m_no} Matchup**")
                col_t1, col_t2 = st.columns(2)
                with col_t1:
                    t1_val = st.text_input(f"Match {m_no} - Team 1", value=current_teams[m_no]["team1"], key=f"edit_t1_{m_no}")
                with col_t2:
                    t2_val = st.text_input(f"Match {m_no} - Team 2", value=current_teams[m_no]["team2"], key=f"edit_t2_{m_no}")
                updated_teams[m_no] = {"team1": t1_val.strip(), "team2": t2_val.strip()}
                
            if st.button("Save Team Names 💾", use_container_width=True):
                # Validate inputs are not empty
                is_valid = True
                for m_no in updated_teams:
                    if not updated_teams[m_no]["team1"] or not updated_teams[m_no]["team2"]:
                        is_valid = False
                        st.error(f"Error: Competitor names for Match {m_no} cannot be empty.")
                        break
                
                if is_valid:
                    try:
                        excel_manager.update_match_teams(updated_teams)
                        # Clean user predictions based on new teams
                        st.session_state.predictions = tournament.clean_predictions(st.session_state.predictions)
                        # Clear admin_results in state to force refresh
                        if "admin_results" in st.session_state:
                            del st.session_state.admin_results
                        st.success("Successfully updated Quarterfinals team names!")
                        st.rerun()
                    except Exception as e:
                        st.error(f"Error saving team names: {e}")

        # Initialize admin results in session state if not present
        if "admin_results" not in st.session_state:
            st.session_state.admin_results = excel_manager.get_actual_results()
            
        actual_results_admin = st.session_state.admin_results
        
        # Dynamically resolve bracket for actual matches to ensure team options are valid
        resolved_actual_teams = tournament.resolve_bracket(actual_results_admin)
        
        st.write("### Actual Match Outcomes")
        
        # Display stages for admin inputs
        for stage in tournament.STAGES_ORDER:
            st.markdown(f"#### {stage}")
            stage_matches = [m for m, d in tournament.MATCHES_DATA.items() if d["stage"] == stage]
            
            # Render match cards for admin input
            for m_no in stage_matches:
                t1 = resolved_actual_teams[m_no]["team1"]
                t2 = resolved_actual_teams[m_no]["team2"]
                
                # Check if parent matches are entered
                t1_is_placeholder = t1.startswith("Winner of Match") or t1.startswith("Loser of Match") or t1 == "0"
                t2_is_placeholder = t2.startswith("Winner of Match") or t2.startswith("Loser of Match") or t2 == "0"
                is_disabled = t1_is_placeholder or t2_is_placeholder
                
                col_m1, col_m2, col_m3 = st.columns([2, 2, 2])
                with col_m1:
                    st.markdown(f"**Match {m_no}**: {t1} vs {t2}")
                with col_m2:
                    if is_disabled:
                        st.info("🔒 Pending previous actual results")
                        actual_results_admin[m_no]["winner"] = None
                    else:
                        options = ["Pending", t1, t2]
                        current_act_winner = actual_results_admin[m_no]["winner"]
                        
                        default_admin_idx = 0
                        if current_act_winner in options:
                            default_admin_idx = options.index(current_act_winner)
                            
                        sel_act_winner = st.selectbox(
                            "Actual Winner",
                            options=options,
                            index=default_admin_idx,
                            key=f"act_winner_{m_no}"
                        )
                        
                        val_winner = None if sel_act_winner == "Pending" else sel_act_winner
                        
                        # Handle cascading actual updates
                        if val_winner != current_act_winner:
                            st.session_state.admin_results[m_no]["winner"] = val_winner
                            # Propagate and cascade clears in administrative entries
                            st.session_state.admin_results = tournament.clean_predictions(st.session_state.admin_results)
                            st.rerun()
                with col_m3:
                    if not is_disabled and actual_results_admin[m_no]["winner"]:
                        current_act_margin = actual_results_admin[m_no]["margin"] or 1
                        sel_act_margin = st.number_input(
                            "Actual Victory Margin",
                            min_value=1,
                            value=int(current_act_margin),
                            step=1,
                            key=f"act_margin_{m_no}"
                        )
                        actual_results_admin[m_no]["margin"] = sel_act_margin
                    else:
                        actual_results_admin[m_no]["margin"] = None
            st.markdown("<hr style='margin: 10px 0;'>", unsafe_allow_html=True)
            
        if st.button("Save Actual Results & Update Scores 💾", type="primary", use_container_width=True):
            try:
                excel_manager.update_actuals(st.session_state.admin_results)
                st.success("Actual results successfully recorded in master.xlsx! Leaderboard score values updated.")
                if "admin_results" in st.session_state:
                    del st.session_state.admin_results
                st.rerun()
            except Exception as e:
                st.error(f"Error saving actual results: {e}")

        # Expander to delete any participant from the leaderboard
        st.markdown("<br><hr>", unsafe_allow_html=True)
        with st.expander("🗑️ Delete Participant from Leaderboard"):
            st.write("Use this form to delete a participant's predictions and score from the leaderboard.")
            
            # Read all submissions
            all_subs = excel_manager.read_all_submissions()
            if not all_subs:
                st.info("No submissions found yet.")
            else:
                # Build option labels
                options_dict = {
                    f"{sub['name']} (ID: {sub['employee_id']})": sub
                    for sub in all_subs
                }
                
                selected_del_label = st.selectbox(
                    "Select Participant to Delete",
                    options=list(options_dict.keys()),
                    index=None,
                    placeholder="Choose a participant..."
                )
                
                if selected_del_label:
                    sub_to_delete = options_dict[selected_del_label]
                    st.warning(f"⚠️ Are you sure you want to delete **{sub_to_delete['name']}** (ID: {sub_to_delete['employee_id']})? This is irreversible!")
                    
                    if st.button("Confirm Delete 🗑️", type="primary", use_container_width=True):
                        try:
                            excel_manager.delete_submission(sub_to_delete["employee_id"], sub_to_delete["name"])
                            st.success(f"Successfully deleted {sub_to_delete['name']}!")
                            st.rerun()
                        except Exception as e:
                            st.error(f"Error during deletion: {e}")
