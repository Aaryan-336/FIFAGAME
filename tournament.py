# tournament.py

MATCHES_DATA = {
    "90": {
        "match_no": "90",
        "stage": "Round of 16",
        "default_team1": "Canada",
        "default_team2": "Morocco",
        "date_str": "Sat, 04 Jul 2026, 22:30",
        "winner_points": 20,
        "excel_row": 5
    },
    "89": {
        "match_no": "89",
        "stage": "Round of 16",
        "default_team1": "Paraguay",
        "default_team2": "France",
        "date_str": "Sun, 05 Jul 2026, 02:30",
        "winner_points": 20,
        "excel_row": 6
    },
    "91": {
        "match_no": "91",
        "stage": "Round of 16",
        "default_team1": "Brazil",
        "default_team2": "Norway",
        "date_str": "Mon, 06 Jul 2026, 01:30",
        "winner_points": 20,
        "excel_row": 7
    },
    "92": {
        "match_no": "92",
        "stage": "Round of 16",
        "default_team1": "Mexico",
        "default_team2": "England",
        "date_str": "Tue, 07 Jul 2026, 05:30",
        "winner_points": 20,
        "excel_row": 8
    },
    "93": {
        "match_no": "93",
        "stage": "Round of 16",
        "default_team1": "Spain",
        "default_team2": "Portugal",
        "date_str": "Tue, 07 Jul 2026, 00:30",
        "winner_points": 20,
        "excel_row": 9
    },
    "94": {
        "match_no": "94",
        "stage": "Round of 16",
        "default_team1": "Belgium",
        "default_team2": "USA",
        "date_str": "Tue, 07 Jul 2026, 05:30",
        "winner_points": 20,
        "excel_row": 10
    },
    "95": {
        "match_no": "95",
        "stage": "Round of 16",
        "default_team1": "Australia or Egypt",
        "default_team2": "Argentina or Cabo Verde",
        "date_str": "Tue, 07 Jul 2026, 21:30",
        "winner_points": 20,
        "excel_row": 11
    },
    "96": {
        "match_no": "96",
        "stage": "Round of 16",
        "default_team1": "Switzerland or Algeria",
        "default_team2": "Columbia or Ghana",
        "date_str": "Wed, 08 Jul 2026, 01:30",
        "winner_points": 20,
        "excel_row": 12
    },
    "97": {
        "match_no": "97",
        "stage": "Quarterfinals",
        "default_team1": "Winner of Match 90",
        "default_team2": "Winner of Match 89",
        "date_str": "Fri, 10 Jul 2026, 01:30",
        "winner_points": 30,
        "excel_row": 16
    },
    "98": {
        "match_no": "98",
        "stage": "Quarterfinals",
        "default_team1": "Winner of Match 93",
        "default_team2": "Winner of Match 94",
        "date_str": "Sat, 11 Jul 2026, 00:30",
        "winner_points": 30,
        "excel_row": 17
    },
    "99": {
        "match_no": "99",
        "stage": "Quarterfinals",
        "default_team1": "Winner of Match 91",
        "default_team2": "Winner of Match 92",
        "date_str": "Sun, 12 Jul 2026, 02:30",
        "winner_points": 30,
        "excel_row": 18
    },
    "100": {
        "match_no": "100",
        "stage": "Quarterfinals",
        "default_team1": "Winner of Match 95",
        "default_team2": "Winner of Match 96",
        "date_str": "Sun, 12 Jul 2026, 06:30",
        "winner_points": 30,
        "excel_row": 19
    },
    "101": {
        "match_no": "101",
        "stage": "Semifinals",
        "default_team1": "Winner of Match 97",
        "default_team2": "Winner of Match 98",
        "date_str": "Wed, 15 Jul 2026, 00:30",
        "winner_points": 40,
        "excel_row": 23
    },
    "102": {
        "match_no": "102",
        "stage": "Semifinals",
        "default_team1": "Winner of Match 99",
        "default_team2": "Winner of Match 100",
        "date_str": "Thu, 16 Jul 2026, 00:30",
        "winner_points": 40,
        "excel_row": 24
    },
    "103": {
        "match_no": "103",
        "stage": "Third Place Play-Off",
        "default_team1": "Loser of Match 101",
        "default_team2": "Loser of Match 102",
        "date_str": "Sun, 19 Jul 2026, 02:30",
        "winner_points": 40,
        "excel_row": 28
    },
    "104": {
        "match_no": "104",
        "stage": "Final",
        "default_team1": "Winner of Match 101",
        "default_team2": "Winner of Match 102",
        "date_str": "Mon, 20 Jul 2026, 00:30",
        "winner_points": 50,
        "excel_row": 32
    }
}

STAGES_ORDER = ["Round of 16", "Quarterfinals", "Semifinals", "Third Place Play-Off", "Final"]

def resolve_bracket(predictions):
    """
    Given predictions dict {match_no: {"winner": str, "margin": int}},
    resolves the active team names for all matches.
    """
    resolved = {}
    
    # Initialize Round of 16
    for m_no in ["90", "89", "91", "92", "93", "94", "95", "96"]:
        resolved[m_no] = {
            "team1": MATCHES_DATA[m_no]["default_team1"],
            "team2": MATCHES_DATA[m_no]["default_team2"]
        }
        
    def get_winner(match_no):
        pred = predictions.get(str(match_no), {})
        winner = pred.get("winner")
        if winner and not winner.startswith("Winner of Match") and not winner.startswith("Loser of Match") and winner != "0":
            return winner
        return f"Winner of Match {match_no}"
        
    def get_loser(match_no):
        pred = predictions.get(str(match_no), {})
        winner = pred.get("winner")
        m_info = resolved.get(str(match_no))
        if not m_info:
            return f"Loser of Match {match_no}"
        t1, t2 = m_info["team1"], m_info["team2"]
        if not winner or winner.startswith("Winner of Match") or winner.startswith("Loser of Match"):
            return f"Loser of Match {match_no}"
        if winner == t1:
            return t2
        elif winner == t2:
            return t1
        return f"Loser of Match {match_no}"

    # Quarterfinals
    resolved["97"] = {"team1": get_winner("90"), "team2": get_winner("89")}
    resolved["98"] = {"team1": get_winner("93"), "team2": get_winner("94")}
    resolved["99"] = {"team1": get_winner("91"), "team2": get_winner("92")}
    resolved["100"] = {"team1": get_winner("95"), "team2": get_winner("96")}
    
    # Semifinals
    resolved["101"] = {"team1": get_winner("97"), "team2": get_winner("98")}
    resolved["102"] = {"team1": get_winner("99"), "team2": get_winner("100")}
    
    # Third Place
    resolved["103"] = {"team1": get_loser("101"), "team2": get_loser("102")}
    
    # Final
    resolved["104"] = {"team1": get_winner("101"), "team2": get_winner("102")}
    
    return resolved

def clean_predictions(predictions):
    """
    Cleans predictions by resetting subsequent predictions if parent team assignments have changed.
    """
    cleaned = {}
    for k, v in predictions.items():
        # Ensure correct nested structure
        if isinstance(v, dict):
            cleaned[k] = {"winner": v.get("winner"), "margin": v.get("margin")}
        else:
            cleaned[k] = {"winner": None, "margin": None}

    while True:
        resolved = resolve_bracket(cleaned)
        changed = False
        for match_no, m_info in resolved.items():
            pred = cleaned.get(match_no, {})
            winner = pred.get("winner")
            if winner:
                t1, t2 = m_info["team1"], m_info["team2"]
                # Is placeholder?
                t1_is_placeholder = t1.startswith("Winner of Match") or t1.startswith("Loser of Match") or t1 == "0"
                t2_is_placeholder = t2.startswith("Winner of Match") or t2.startswith("Loser of Match") or t2 == "0"
                
                # If winner prediction is invalid under current resolved teams, clear it
                if winner not in [t1, t2] or t1_is_placeholder or t2_is_placeholder:
                    cleaned[match_no] = {"winner": None, "margin": None}
                    changed = True
        if not changed:
            break
            
    return cleaned
