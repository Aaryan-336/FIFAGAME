# scoring.py

from tournament import MATCHES_DATA

def calculate_match_score(predicted_winner, predicted_margin, actual_winner, actual_margin, stage_points):
    """
    Calculates winner points and victory margin points for a single match.
    """
    # If actual winner is not specified, no points are awarded
    if not actual_winner or actual_winner == "" or actual_winner == "0":
        return {"winner_points": 0, "margin_points": 0, "total_points": 0, "is_correct": False}
        
    # If predicted winner is not specified, no points are awarded
    if not predicted_winner or predicted_winner == "" or predicted_winner == "0":
        return {"winner_points": 0, "margin_points": 0, "total_points": 0, "is_correct": False}
        
    is_correct = (predicted_winner.strip().lower() == actual_winner.strip().lower())
    winner_points = stage_points if is_correct else 0
    
    margin_points = 0
    if is_correct:
        try:
            # Parse margins
            p_margin = int(predicted_margin) if predicted_margin is not None else -1
            a_margin = int(actual_margin) if actual_margin is not None else -2
            if p_margin >= 0 and p_margin == a_margin:
                margin_points = 10
        except (ValueError, TypeError):
            pass
            
    return {
        "winner_points": winner_points,
        "margin_points": margin_points,
        "total_points": winner_points + margin_points,
        "is_correct": is_correct
    }

def calculate_submission_score(predictions, actual_results):
    """
    Calculates the total score and stage-wise details for an employee's predictions.
    """
    results = {}
    total_score = 0
    correct_winners = 0
    stage_scores = {
        "Round of 16": 0,
        "Quarterfinals": 0,
        "Semifinals": 0,
        "Third Place Play-Off": 0,
        "Final": 0
    }
    
    for match_no, match_info in MATCHES_DATA.items():
        pred = predictions.get(str(match_no), {})
        act = actual_results.get(str(match_no), {})
        
        pred_winner = pred.get("winner")
        pred_margin = pred.get("margin")
        act_winner = act.get("winner")
        act_margin = act.get("margin")
        
        stage = match_info["stage"]
        stage_pts = match_info["winner_points"]
        
        score_info = calculate_match_score(pred_winner, pred_margin, act_winner, act_margin, stage_pts)
        results[str(match_no)] = score_info
        
        total_score += score_info["total_points"]
        if score_info["is_correct"]:
            correct_winners += 1
        stage_scores[stage] += score_info["total_points"]
        
    return {
        "match_scores": results,
        "total_score": total_score,
        "correct_winners": correct_winners,
        "stage_scores": stage_scores
    }

def get_sort_key(score):
    """
    Returns a tuple corresponding to the 7 tie-breaker criteria for descending sorting.
    """
    match_scores = score["match_scores"]
    stage_scores = score["stage_scores"]
    
    final_points = match_scores.get("104", {}).get("total_points", 0)
    third_place_points = match_scores.get("103", {}).get("total_points", 0)
    semifinal_points = stage_scores.get("Semifinals", 0)
    quarterfinal_points = stage_scores.get("Quarterfinals", 0)
    round_of_16_points = stage_scores.get("Round of 16", 0)
    
    return (
        score["total_score"],
        score["correct_winners"],
        final_points,
        third_place_points,
        semifinal_points,
        quarterfinal_points,
        round_of_16_points
    )

def rank_submissions(submissions, actual_results):
    """
    Ranks submissions according to the tie-breaker hierarchy.
    """
    scored_submissions = []
    for sub in submissions:
        score_info = calculate_submission_score(sub["predictions"], actual_results)
        
        scored_sub = {
            "employee_id": sub["employee_id"],
            "name": sub["name"],
            "department": sub["department"],
            "submission_time": sub["submission_time"],
            "predictions": sub["predictions"],
            "score_info": score_info,
            "total_score": score_info["total_score"],
            "correct_winners": score_info["correct_winners"]
        }
        scored_submissions.append(scored_sub)
        
    # Python sorts are stable. First sort by submission time (ascending - earlier first),
    # then sort by the score key (descending).
    scored_submissions.sort(key=lambda x: x["submission_time"] or "")
    scored_submissions.sort(key=lambda x: get_sort_key(x["score_info"]), reverse=True)
    
    return scored_submissions
