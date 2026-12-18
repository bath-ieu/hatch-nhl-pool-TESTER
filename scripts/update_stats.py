import json
import os
import urllib.request
from datetime import datetime, timedelta
from zoneinfo import ZoneInfo

SEASON_ID = "20262027"
HISTORY_FILE = "history_cache.json"
RECORDS_FILE = "records.json"

# --- ECHANGES ---
# TEST TEMPORAIRE du 2026-12-18 (Excel Echanges_Test_0_rtck.xlsx) :
# 21 echanges inclus (11 patineurs, 9 gardiens, 1 equipe), 4 participants
# problematiques exclus (Eva Marre, Melanie Ouellette, Jean-Marc Gauthier,
# Marc Cousineau). A retirer dans quelques jours a la demande de Mathieu :
# restaurer les anciens IDs dans PARTICIPANTS et vider les trois listes.
# Liste vide pour l'instant : les 7 echanges test du 09 nov 2026 ont ete
# retires le 10 nov 2026 et les effectifs sont revenus a l'original
# (verifie contre le repo officiel : https://github.com/bath-ieu/Official-Hatch-NHL-Pool).
# La logique est gardee telle quelle (apply_trade_to_skater ci-dessous,
# affichage orange + \U0001f504 dans index.html) : pour un vrai echange,
# il suffit d'ajouter un dict ici. Les points de l'ancien joueur sont
# figes a la date de l'echange, le nouveau repart de 0 a partir de son
# plancher (ses points LNH au jour de l'echange). Echange permis seulement
# dans le meme groupe (boxes.json, groupes 1-25).
# Format patineur : participant, groupe, ancien_id, ancien_nom, ancien_pts, ancien_B, ancien_P,
#          nouveau_id, nouveau_nom, plancher_pts, plancher_B, plancher_P
# Format equipe (TEAM_TRADES ci-dessous) : participant, groupe, ancien_id, ancien_nom,
#          ancien_abbrev, ancien_pts, ancien_VR, ancien_VP, ancien_DP,
#          nouveau_id, nouveau_nom, nouveau_abbrev, plancher_pts, plancher_VR,
#          plancher_VP, plancher_DP. Meme mecanique : ancienne equipe figee,
#          nouvelle equipe repartant de 0 a partir de son plancher.
# Exemple (commente, a adapter ; ne pas activer tel quel) :
# {"participant": "C\u00e9drick Charest", "group": 1, "trade_date": "2026-11-09",
#  "old_id": 8478402, "old_name": "Connor McDavid", "old_points": 57, "old_goals": 10, "old_assists": 37, "old_abbrev": "EDM", "old_position": "A",
#  "new_id": 8480803, "new_name": "Evan Bouchard", "new_baseline_points": 72, "new_baseline_goals": 10, "new_baseline_assists": 21},
TRADES = [
    {'participant': 'Gabriel De Muy Larose', 'group': 19, 'trade_date': '2026-12-18', 'old_id': 8485406, 'old_name': 'Porter Martone', 'old_abbrev': 'PHI', 'old_position': 'A', 'old_points': 16, 'old_goals': 4, 'old_assists': 8, 'new_id': 8482809, 'new_name': 'Jackson Blake', 'new_baseline_points': 50, 'new_baseline_goals': 14, 'new_baseline_assists': 22},
    {'participant': 'Andrew Middleton', 'group': 16, 'trade_date': '2026-12-18', 'old_id': 8481524, 'old_name': 'Bowen Byram', 'old_abbrev': 'CHI', 'old_position': 'D', 'old_points': 2, 'old_goals': 0, 'old_assists': 1, 'new_id': 8479987, 'new_name': 'Morgan Geekie', 'new_baseline_points': 44, 'new_baseline_goals': 12, 'new_baseline_assists': 20},
    {'participant': 'Michael Brie', 'group': 14, 'trade_date': '2026-12-18', 'old_id': 8484984, 'old_name': 'Ivan Demidov', 'old_abbrev': 'MTL', 'old_position': 'A', 'old_points': 3, 'old_goals': 1, 'old_assists': 1, 'new_id': 8484873, 'new_name': 'Cole Hutson', 'new_baseline_points': 78, 'new_baseline_goals': 14, 'new_baseline_assists': 18},
    {'participant': 'Benjamin Arcand', 'group': 6, 'trade_date': '2026-12-18', 'old_id': 8484144, 'old_name': 'Connor Bedard', 'old_abbrev': 'CHI', 'old_position': 'A', 'old_points': 25, 'old_goals': 7, 'old_assists': 11, 'new_id': 8482740, 'new_name': 'Wyatt Johnston', 'new_baseline_points': 47, 'new_baseline_goals': 13, 'new_baseline_assists': 21},
    {'participant': 'Emmanuelle Lajoie', 'group': 19, 'trade_date': '2026-12-18', 'old_id': 8485406, 'old_name': 'Porter Martone', 'old_abbrev': 'PHI', 'old_position': 'A', 'old_points': 16, 'old_goals': 4, 'old_assists': 8, 'new_id': 8483516, 'new_name': 'Jimmy Snuggerud', 'new_baseline_points': 50, 'new_baseline_goals': 20, 'new_baseline_assists': 10},
    {'participant': 'Josianne Lafontaine', 'group': 14, 'trade_date': '2026-12-18', 'old_id': 8484984, 'old_name': 'Ivan Demidov', 'old_abbrev': 'MTL', 'old_position': 'A', 'old_points': 3, 'old_goals': 1, 'old_assists': 1, 'new_id': 8484873, 'new_name': 'Cole Hutson', 'new_baseline_points': 78, 'new_baseline_goals': 14, 'new_baseline_assists': 18},
    {'participant': 'Richard Verbanac', 'group': 19, 'trade_date': '2026-12-18', 'old_id': 8485406, 'old_name': 'Porter Martone', 'old_abbrev': 'PHI', 'old_position': 'A', 'old_points': 16, 'old_goals': 4, 'old_assists': 8, 'new_id': 8483516, 'new_name': 'Jimmy Snuggerud', 'new_baseline_points': 50, 'new_baseline_goals': 20, 'new_baseline_assists': 10},
    {'participant': 'Guildo Gagnon', 'group': 14, 'trade_date': '2026-12-18', 'old_id': 8484984, 'old_name': 'Ivan Demidov', 'old_abbrev': 'MTL', 'old_position': 'A', 'old_points': 3, 'old_goals': 1, 'old_assists': 1, 'new_id': 8484762, 'new_name': 'Beckett Sennecke', 'new_baseline_points': 56, 'new_baseline_goals': 18, 'new_baseline_assists': 20},
    {'participant': 'Lucas Parkinson', 'group': 17, 'trade_date': '2026-12-18', 'old_id': 8471214, 'old_name': 'Alex Ovechkin', 'old_abbrev': 'WSH', 'old_position': 'A', 'old_points': 14, 'old_goals': 3, 'old_assists': 8, 'new_id': 8474564, 'new_name': 'Steven Stamkos', 'new_baseline_points': 56, 'new_baseline_goals': 18, 'new_baseline_assists': 20},
    {'participant': 'Mathieu Labranche', 'group': 17, 'trade_date': '2026-12-18', 'old_id': 8471214, 'old_name': 'Alex Ovechkin', 'old_abbrev': 'WSH', 'old_position': 'A', 'old_points': 14, 'old_goals': 3, 'old_assists': 8, 'new_id': 8474564, 'new_name': 'Steven Stamkos', 'new_baseline_points': 56, 'new_baseline_goals': 18, 'new_baseline_assists': 20},
    {'participant': 'Olivier Jubelin', 'group': 1, 'trade_date': '2026-12-18', 'old_id': 8480069, 'old_name': 'Cale Makar', 'old_abbrev': 'COL', 'old_position': 'D', 'old_points': 77, 'old_goals': 7, 'old_assists': 28, 'new_id': 8480803, 'new_name': 'Evan Bouchard', 'new_baseline_points': 121, 'new_baseline_goals': 13, 'new_baseline_assists': 41},
]
TEAM_TRADES = [
    {'participant': 'Léonore Jean-François', 'group': 3, 'trade_date': '2026-12-18', 'old_id': 5, 'old_name': 'Pittsburgh Penguins', 'old_abbrev': 'PIT', 'old_points': 38, 'old_reg_wins': 7, 'old_ot_wins': 7, 'old_ot_losses': 3, 'new_id': 1, 'new_name': 'New Jersey Devils', 'new_abbrev': 'NJD', 'new_baseline_points': 72, 'new_baseline_reg_wins': 20, 'new_baseline_ot_wins': 6, 'new_baseline_ot_losses': 0},
]
GOALIE_TRADES = [
    {'participant': 'Mathieu Mei', 'group': 24, 'trade_date': '2026-12-18', 'old_id': 8482487, 'old_name': 'Jakub Dobes', 'old_abbrev': 'MTL', 'old_position': 'G', 'old_points': 26, 'old_wins': 6, 'old_shutouts': 0, 'old_ot_losses': 2, 'new_id': 8482661, 'new_name': 'Jesper Wallstedt', 'new_baseline_points': 85, 'new_baseline_wins': 20, 'new_baseline_shutouts': 0, 'new_baseline_ot_losses': 5},
    {'participant': 'Martin Bélanger', 'group': 23, 'trade_date': '2026-12-18', 'old_id': 8479406, 'old_name': 'Filip Gustavsson', 'old_abbrev': 'MIN', 'old_position': 'G', 'old_points': 8, 'old_wins': 2, 'old_shutouts': 0, 'old_ot_losses': 0, 'new_id': 8476999, 'new_name': 'Linus Ullmark', 'new_baseline_points': 74, 'new_baseline_wins': 17, 'new_baseline_shutouts': 1, 'new_baseline_ot_losses': 1},
    {'participant': 'Kevin Gadbois', 'group': 24, 'trade_date': '2026-12-18', 'old_id': 8480843, 'old_name': 'Lukas Dostal', 'old_abbrev': 'ANA', 'old_position': 'G', 'old_points': 25, 'old_wins': 6, 'old_shutouts': 0, 'old_ot_losses': 1, 'new_id': 8482661, 'new_name': 'Jesper Wallstedt', 'new_baseline_points': 85, 'new_baseline_wins': 20, 'new_baseline_shutouts': 0, 'new_baseline_ot_losses': 5},
    {'participant': 'Jean-Sebastien Langlois', 'group': 23, 'trade_date': '2026-12-18', 'old_id': 8478048, 'old_name': 'Igor Shesterkin', 'old_abbrev': 'NYR', 'old_position': 'G', 'old_points': 12, 'old_wins': 3, 'old_shutouts': 0, 'old_ot_losses': 0, 'new_id': 8476999, 'new_name': 'Linus Ullmark', 'new_baseline_points': 74, 'new_baseline_wins': 17, 'new_baseline_shutouts': 1, 'new_baseline_ot_losses': 1},
    {'participant': 'Florence Riopel', 'group': 23, 'trade_date': '2026-12-18', 'old_id': 8478048, 'old_name': 'Igor Shesterkin', 'old_abbrev': 'NYR', 'old_position': 'G', 'old_points': 12, 'old_wins': 3, 'old_shutouts': 0, 'old_ot_losses': 0, 'new_id': 8476999, 'new_name': 'Linus Ullmark', 'new_baseline_points': 74, 'new_baseline_wins': 17, 'new_baseline_shutouts': 1, 'new_baseline_ot_losses': 1},
    {'participant': 'Jordan Moman', 'group': 24, 'trade_date': '2026-12-18', 'old_id': 8482487, 'old_name': 'Jakub Dobes', 'old_abbrev': 'MTL', 'old_position': 'G', 'old_points': 26, 'old_wins': 6, 'old_shutouts': 0, 'old_ot_losses': 2, 'new_id': 8482661, 'new_name': 'Jesper Wallstedt', 'new_baseline_points': 85, 'new_baseline_wins': 20, 'new_baseline_shutouts': 0, 'new_baseline_ot_losses': 5},
    {'participant': 'Philippe Khalil', 'group': 23, 'trade_date': '2026-12-18', 'old_id': 8478048, 'old_name': 'Igor Shesterkin', 'old_abbrev': 'NYR', 'old_position': 'G', 'old_points': 12, 'old_wins': 3, 'old_shutouts': 0, 'old_ot_losses': 0, 'new_id': 8476999, 'new_name': 'Linus Ullmark', 'new_baseline_points': 74, 'new_baseline_wins': 17, 'new_baseline_shutouts': 1, 'new_baseline_ot_losses': 1},
    {'participant': 'Isabelle Lemay', 'group': 23, 'trade_date': '2026-12-18', 'old_id': 8478048, 'old_name': 'Igor Shesterkin', 'old_abbrev': 'NYR', 'old_position': 'G', 'old_points': 12, 'old_wins': 3, 'old_shutouts': 0, 'old_ot_losses': 0, 'new_id': 8476999, 'new_name': 'Linus Ullmark', 'new_baseline_points': 74, 'new_baseline_wins': 17, 'new_baseline_shutouts': 1, 'new_baseline_ot_losses': 1},
    {'participant': 'Serge Masse', 'group': 24, 'trade_date': '2026-12-18', 'old_id': 8482487, 'old_name': 'Jakub Dobes', 'old_abbrev': 'MTL', 'old_position': 'G', 'old_points': 26, 'old_wins': 6, 'old_shutouts': 0, 'old_ot_losses': 2, 'new_id': 8482661, 'new_name': 'Jesper Wallstedt', 'new_baseline_points': 85, 'new_baseline_wins': 20, 'new_baseline_shutouts': 0, 'new_baseline_ot_losses': 5},
]


def _trade_new_pts_last(participant_name, new_id, points_since_trade, raw_pts_last,
                        previous_trade_new_pts=None, preserved_trade_new_pts_last=None):
    """Delta de la soiree pour un nouveau joueur/equipe depuis un echange.

    Priorite a la valeur preservee lors d'un 2e run le meme jour, puis au
    delta entre les points depuis l'echange d'aujourd'hui et ceux du
    data.json precedent. Le dernier cas couvre aussi un nouveau joueur ou
    une nouvelle equipe que personne d'autre ne detient normalement.
    """
    key = (participant_name, new_id)
    if preserved_trade_new_pts_last is not None and key in preserved_trade_new_pts_last:
        return preserved_trade_new_pts_last[key]
    if previous_trade_new_pts is not None and key in previous_trade_new_pts:
        return max(0, points_since_trade - previous_trade_new_pts[key])
    if points_since_trade == 0:
        return 0
    return min(raw_pts_last or 0, points_since_trade)


def apply_trade_to_skater(participant_name, st, previous_trade_new_pts=None,
                          preserved_trade_new_pts_last=None):
    """Renvoie [ancien joueur fige, nouveau joueur a partir de 0] pour un poste echange, sinon [st]."""
    for t in TRADES:
        if t["participant"] == participant_name and t["new_id"] == st.get("id"):
            # Ancien joueur : garde tel quel, statistiques figees, pts_last 0
            old_entry = {
                "id": t["old_id"], "name": t["old_name"], "abbrev": t.get("old_abbrev", ""),
                "position": t.get("old_position", "A"),
                "goals": t["old_goals"], "assists": t["old_assists"], "points": t["old_points"],
                "wins": 0, "shutouts": 0, "otLosses": 0, "pts_last": 0, "is_trade": True, "is_trade_old": True,
            }
            # Nouveau joueur : comme un joueur normal, mais ses stats repartent de 0
            new_entry = dict(st)
            new_entry["points"] = max(0, st.get("points", 0) - t["new_baseline_points"])
            new_entry["goals"] = max(0, st.get("goals", 0) - t["new_baseline_goals"])
            new_entry["assists"] = max(0, st.get("assists", 0) - t["new_baseline_assists"])
            new_entry["is_trade"] = True
            new_entry["is_trade_new"] = True
            new_entry["points_since_trade"] = new_entry["points"]
            # Securite : pts_last ne peut pas depasser les points depuis l'echange.
            # Sinon, une reference precedente polluee ferait afficher +72 en une nuit.
            new_entry["pts_last"] = _trade_new_pts_last(
                participant_name, t["new_id"], new_entry["points_since_trade"],
                new_entry.get("pts_last", 0), previous_trade_new_pts,
                preserved_trade_new_pts_last)
            return [old_entry, new_entry]
    return [st]


def apply_trade_to_team(participant_name, team_id, st, previous_trade_new_pts=None,
                        preserved_trade_new_pts_last=None):
    """Renvoie [ancienne equipe figee, nouvelle equipe a partir de 0], sinon [st]."""
    for t in TEAM_TRADES:
        if t["participant"] == participant_name and t["new_id"] == team_id:
            old_entry = {
                "id": t["old_id"], "name": t["old_name"], "abbrev": t.get("old_abbrev", ""),
                "reg_wins": t["old_reg_wins"], "ot_wins": t["old_ot_wins"],
                "ot_losses": t["old_ot_losses"], "points": t["old_points"],
                "pts_last": 0, "is_trade": True, "is_trade_old": True,
            }
            new_entry = dict(st)
            new_entry["id"] = t["new_id"]
            new_entry["reg_wins"] = max(0, st.get("reg_wins", 0) - t["new_baseline_reg_wins"])
            new_entry["ot_wins"] = max(0, st.get("ot_wins", 0) - t["new_baseline_ot_wins"])
            new_entry["ot_losses"] = max(0, st.get("ot_losses", 0) - t["new_baseline_ot_losses"])
            new_entry["points"] = max(0, st.get("points", 0) - t["new_baseline_points"])
            new_entry["is_trade"] = True
            new_entry["is_trade_new"] = True
            new_entry["points_since_trade"] = new_entry["points"]
            new_entry["pts_last"] = _trade_new_pts_last(
                participant_name, t["new_id"], new_entry["points_since_trade"],
                new_entry.get("pts_last", 0), previous_trade_new_pts,
                preserved_trade_new_pts_last)
            return [old_entry, new_entry]
    entry = dict(st)
    entry["id"] = team_id
    return [entry]

def apply_trade_to_goalie(participant_name, st, previous_trade_new_pts=None,
                          preserved_trade_new_pts_last=None):
    """Renvoie [ancien gardien fige, nouveau gardien a partir de 0], sinon [st]."""
    for t in GOALIE_TRADES:
        if t["participant"] == participant_name and t["new_id"] == st.get("id"):
            old_entry = {
                "id": t["old_id"], "name": t["old_name"], "abbrev": t.get("old_abbrev", ""),
                "position": "G", "goals": 0, "assists": 0,
                "wins": t["old_wins"], "shutouts": t["old_shutouts"],
                "otLosses": t["old_ot_losses"], "points": t["old_points"],
                "pts_last": 0, "is_trade": True, "is_trade_old": True,
            }
            new_entry = dict(st)
            new_entry["wins"] = max(0, st.get("wins", 0) - t["new_baseline_wins"])
            new_entry["shutouts"] = max(0, st.get("shutouts", 0) - t["new_baseline_shutouts"])
            new_entry["otLosses"] = max(0, st.get("otLosses", 0) - t["new_baseline_ot_losses"])
            new_entry["points"] = max(0, st.get("points", 0) - t["new_baseline_points"])
            new_entry["is_trade"] = True
            new_entry["is_trade_new"] = True
            new_entry["points_since_trade"] = new_entry["points"]
            new_entry["pts_last"] = _trade_new_pts_last(
                participant_name, t["new_id"], new_entry["points_since_trade"],
                new_entry.get("pts_last", 0), previous_trade_new_pts,
                preserved_trade_new_pts_last)
            return [old_entry, new_entry]
    return [st]

RECENT_POINTS_FILE = "recent_points.json"

MOIS_FR = ["janvier", "février", "mars", "avril", "mai", "juin",
           "juillet", "août", "septembre", "octobre", "novembre", "décembre"]


def format_mois_fr(month_key):
    """'2026-11' -> 'Novembre 2026'. Pas besoin de locale fr sur le serveur."""
    try:
        annee, mois = month_key.split("-")
        return f"{MOIS_FR[int(mois) - 1].capitalize()} {annee}"
    except Exception:
        return month_key

PARTICIPANTS = [
{
"name": "Jean-Philip Tremblay",
"skaters": [8480069, 8484801, 8480839, 8480018, 8481540, 8484144, 8485366, 8477493, 8478483, 8478427, 8483445, 8484153, 8478397, 8484984, 8483515, 8484387, 8478013, 8481533, 8483495, 8478010, 8476468, 8481618],
"goalies": [8476883, 8479406, 8480045],
"teams": [8, 7, 1, 52]
},
{
"name": "Nicolas St-Pierre",
"skaters": [8480069, 8480800, 8477956, 8479318, 8477939, 8482740, 8485366, 8477493, 8478483, 8477960, 8475786, 8484153, 8477946, 8486067, 8483515, 8480893, 8478013, 8481581, 8485406, 8475168, 8484145, 8482775],
"goalies": [8476945, 8480280, 8482661],
"teams": [25, 14, 2, 28]
},
{
"name": "Alondra Rima",
"skaters": [8478402, 8484801, 8480027, 8480018, 8481557, 8478550, 8485366, 8477493, 8474578, 8478427, 8482699, 8483431, 8471215, 8484984, 8477500, 8479987, 8475754, 8481581, 8483495, 8476454, 8482702, 8481618],
"goalies": [8479979, 8479406, 8482487],
"teams": [25, 22, 2, 28]
},
{
"name": "Aya el Khazen",
"skaters": [8476453, 8483457, 8477956, 8480018, 8481540, 8471675, 8485366, 8481605, 8474590, 8482093, 8479343, 8473419, 8478397, 8484984, 8480830, 8481524, 8474564, 8481581, 8485391, 8476875, 8484145, 8481618],
"goalies": [8475683, 8480313, 8482487],
"teams": [8, 14, 29, 3]
},
{
"name": "Alain Roy",
"skaters": [8480069, 8483457, 8477956, 8480018, 8481540, 8471675, 8485366, 8477493, 8479420, 8478427, 8479314, 8480208, 8475166, 8484984, 8483515, 8484387, 8476462, 8481533, 8483495, 8478010, 8480002, 8482775],
"goalies": [8476883, 8480313, 8482487],
"teams": [21, 22, 4, 28]
},
{
"name": "Mathieu Huot",
"skaters": [8480803, 8477934, 8480839, 8480039, 8479345, 8477504, 8485366, 8481605, 8474590, 8477933, 8479343, 8476887, 8477946, 8484762, 8482078, 8481604, 8475754, 8479407, 8485406, 8482730, 8480002, 8481618],
"goalies": [8476883, 8480313, 8482661],
"teams": [21, 14, 1, 28]
},
{
"name": "Olivier Jubelin",
"skaters": [8480803, 8477934, 8478864, 8479325, 8478398, 8478550, 8485366, 8477404, 8474578, 8477933, 8479343, 8476887, 8477946, 8484227, 8477951, 8480893, 8480014, 8479407, 8483516, 8478010, 8480002, 8482775],
"goalies": [8476883, 8480313, 8474593],
"teams": [12, 7, 5, 18]
},
{
"name": "Yanick Tremblay",
"skaters": [8477492, 8483457, 8477956, 8479325, 8481540, 8480036, 8478420, 8481605, 8478483, 8480865, 8479314, 8483431, 8478397, 8484873, 8483515, 8482720, 8474564, 8477955, 8482809, 8476875, 8481598, 8481618],
"goalies": [8476945, 8480313, 8482487],
"teams": [8, 22, 26, 20]
},
{
"name": "Alexandre Neal",
"skaters": [8478402, 8483457, 8477956, 8480018, 8477939, 8471675, 8478420, 8481605, 8479420, 8480865, 8479314, 8480208, 8478038, 8484873, 8477500, 8481524, 8471214, 8478445, 8482809, 8475168, 8477346, 8478133],
"goalies": [8475683, 8479406, 8482487],
"teams": [8, 6, 26, 52]
},
{
"name": "Antoine Duguay",
"skaters": [8478402, 8480800, 8480027, 8480018, 8481540, 8482740, 8478403, 8477493, 8479420, 8480865, 8479314, 8476887, 8475166, 8484984, 8483515, 8481604, 8474564, 8477955, 8482809, 8475168, 8482702, 8481618],
"goalies": [8475683, 8478048, 8482487],
"teams": [21, 7, 26, 28]
},
{
"name": "Hakjun Oh",
"skaters": [8477492, 8484801, 8480839, 8481559, 8481540, 8478550, 8478420, 8477404, 8480801, 8476459, 8479314, 8476887, 8478397, 8486067, 8480830, 8480893, 8476462, 8481581, 8483495, 8478010, 8477346, 8482737],
"goalies": [8476883, 8475809, 8474593],
"teams": [13, 22, 1, 28]
},
{
"name": "Cédrick Charest",
"skaters": [8478402, 8480800, 8480839, 8480018, 8478398, 8471675, 8480023, 8477493, 8479420, 8478427, 8479343, 8484153, 8478038, 8484984, 8483515, 8481524, 8475754, 8478445, 8483495, 8478010, 8480002, 8481618],
"goalies": [8479979, 8479406, 8482487],
"teams": [8, 15, 1, 28]
},
{
"name": "Alexandru Rogai",
"skaters": [8478402, 8477934, 8478864, 8480018, 8478398, 8471675, 8478403, 8479337, 8474590, 8477960, 8483445, 8473419, 8477946, 8484762, 8477951, 8479987, 8475754, 8481581, 8485402, 8476875, 8476468, 8482737],
"goalies": [8478872, 8476999, 8480045],
"teams": [21, 68, 17, 18]
},
{
"name": "Thomas Gueville",
"skaters": [8480803, 8480800, 8480839, 8480018, 8479345, 8477504, 8478403, 8479542, 8474578, 8477933, 8477447, 8476887, 8477946, 8484984, 8482078, 8480893, 8476462, 8481581, 8485402, 8482730, 8477346, 8480074],
"goalies": [8476945, 8480313, 8480843],
"teams": [25, 22, 1, 52]
},
{
"name": "Michael Lee",
"skaters": [8478402, 8484801, 8477956, 8480039, 8478398, 8482740, 8478420, 8477493, 8478483, 8477933, 8479314, 8484153, 8477946, 8486067, 8482078, 8480893, 8474564, 8479407, 8485406, 8478010, 8476468, 8481523],
"goalies": [8476883, 8480313, 8474593],
"teams": [12, 22, 1, 3]
},
{
"name": "Robert Dellazizzo",
"skaters": [8480069, 8477934, 8480839, 8479318, 8479345, 8478550, 8474600, 8477404, 8478483, 8477933, 8479343, 8476887, 8478397, 8484984, 8482078, 8484387, 8471214, 8481581, 8485402, 8482730, 8480002, 8482737],
"goalies": [8479979, 8478048, 8474593],
"teams": [25, 22, 1, 52]
},
{
"name": "Isabelle Lemay",
"skaters": [8477492, 8477934, 8477956, 8479318, 8477939, 8478550, 8478420, 8479542, 8478483, 8477933, 8479314, 8476887, 8475166, 8484984, 8482078, 8484387, 8471214, 8479407, 8485402, 8478010, 8476468, 8482737],
"goalies": [8476945, 8476999, 8474593],
"teams": [25, 22, 1, 52]
},
{
"name": "Regina Nair",
"skaters": [8480069, 8484801, 8478864, 8479318, 8481540, 8471675, 8485366, 8479337, 8478483, 8478427, 8483445, 8483431, 8477946, 8484762, 8483515, 8484387, 8475754, 8479407, 8485406, 8478010, 8482702, 8482775],
"goalies": [8476883, 8475809, 8474593],
"teams": [13, 7, 4, 28]
},
{
"name": "François Lacerte",
"skaters": [8478402, 8484801, 8480839, 8480039, 8479345, 8480036, 8485366, 8477493, 8478483, 8478427, 8479314, 8480208, 8478038, 8486067, 8477951, 8479987, 8480014, 8478449, 8482809, 8478010, 8484145, 8481618],
"goalies": [8479979, 8478048, 8474593],
"teams": [21, 14, 4, 28]
},
{
"name": "Pamela Pachal",
"skaters": [8480069, 8484801, 8478864, 8480039, 8481540, 8484144, 8485366, 8477493, 8479420, 8480865, 8483445, 8484153, 8478038, 8484762, 8483515, 8482720, 8474564, 8481581, 8485406, 8482730, 8480002, 8481618],
"goalies": [8479979, 8480313, 8480843],
"teams": [21, 15, 2, 28]
},
{
"name": "Léonore Jean-François",
"skaters": [8480803, 8480800, 8480027, 8481559, 8478398, 8484144, 8480023, 8481605, 8474590, 8482093, 8483445, 8473419, 8477495, 8484227, 8476880, 8479987, 8476462, 8477955, 8485391, 8475168, 8476468, 8480074],
"goalies": [8478872, 8476999, 8480045],
"teams": [8, 24, 1, 28]
},
{
"name": "Francois Létourneau",
"skaters": [8476453, 8484801, 8480839, 8480018, 8481540, 8484144, 8485366, 8479542, 8474578, 8478427, 8479314, 8473419, 8478397, 8484984, 8483515, 8481524, 8471214, 8481581, 8482809, 8476875, 8482702, 8481618],
"goalies": [8476883, 8479406, 8482487],
"teams": [8, 7, 26, 28]
},
{
"name": "Mathieu Mei",
"skaters": [8478402, 8480800, 8478864, 8480039, 8479345, 8480036, 8485366, 8477404, 8479420, 8477933, 8479343, 8480208, 8477495, 8484984, 8483515, 8480893, 8480014, 8479407, 8485406, 8478010, 8480002, 8482737],
"goalies": [8476883, 8480313, 8482661],
"teams": [21, 15, 1, 28]
},
{
"name": "Mathieu Labranche",
"skaters": [8480069, 8483457, 8480839, 8480018, 8479410, 8477504, 8485366, 8477493, 8482116, 8477933, 8479343, 8480208, 8477495, 8484873, 8483515, 8484387, 8474564, 8481533, 8485406, 8478010, 8484145, 8482737],
"goalies": [8476883, 8480313, 8480981],
"teams": [12, 15, 4, 28]
},
{
"name": "Olivier Tom",
"skaters": [8478402, 8484801, 8477956, 8480018, 8481540, 8482740, 8485366, 8477493, 8478483, 8478427, 8483445, 8484153, 8478038, 8484227, 8480830, 8481604, 8476462, 8478445, 8485406, 8476875, 8482702, 8481618],
"goalies": [8476883, 8478048, 8482661],
"teams": [21, 14, 1, 28]
},
{
"name": "Gabrielle Lamirande-Gauvin",
"skaters": [8480069, 8483457, 8480839, 8479318, 8477939, 8477504, 8474600, 8481605, 8478483, 8480865, 8479314, 8479425, 8478397, 8484984, 8482078, 8484387, 8476462, 8481581, 8485402, 8478010, 8477346, 8482737],
"goalies": [8476945, 8478048, 8482661],
"teams": [13, 14, 1, 52]
},
{
"name": "Charles-Antoine Dubeau",
"skaters": [8478402, 8484801, 8480839, 8480039, 8479345, 8482740, 8485366, 8479542, 8474590, 8477960, 8483445, 8484153, 8478397, 8484984, 8483515, 8479987, 8474564, 8481533, 8483516, 8478010, 8480002, 8481618],
"goalies": [8476883, 8480313, 8482487],
"teams": [21, 15, 1, 28]
},
{
"name": "Quentin Tuphile",
"skaters": [8480069, 8477934, 8480839, 8479318, 8477939, 8477504, 8474600, 8477404, 8478483, 8480865, 8479314, 8476887, 8477946, 8484984, 8482078, 8484387, 8476462, 8481581, 8485402, 8482730, 8476468, 8481523],
"goalies": [8476945, 8478048, 8480843],
"teams": [25, 22, 1, 52]
},
{
"name": "Nousk Ghailane",
"skaters": [8478402, 8477934, 8477956, 8479318, 8477939, 8478550, 8478420, 8477404, 8478483, 8477933, 8479314, 8476887, 8477946, 8484166, 8480830, 8484387, 8471214, 8479407, 8485402, 8478010, 8476468, 8481523],
"goalies": [8476945, 8478048, 8474593],
"teams": [13, 22, 1, 52]
},
{
"name": "Leandro Pereira",
"skaters": [8478402, 8484801, 8480839, 8480018, 8481540, 8480036, 8485366, 8481605, 8474578, 8482093, 8482699, 8479425, 8478397, 8484873, 8483515, 8481524, 8480014, 8481533, 8485406, 8478010, 8482702, 8482775],
"goalies": [8476883, 8480313, 8482487],
"teams": [21, 14, 29, 28]
},
{
"name": "Louis-Philippe Dufresne Viau",
"skaters": [8480803, 8483457, 8480839, 8479318, 8479345, 8477504, 8485366, 8477493, 8478483, 8480865, 8477447, 8479425, 8478038, 8484984, 8483515, 8481524, 8476462, 8481581, 8483495, 8476875, 8477346, 8482775],
"goalies": [8479979, 8480313, 8474593],
"teams": [8, 22, 1, 55]
},
{
"name": "Alexis Lemire",
"skaters": [8478402, 8477934, 8478864, 8479318, 8477939, 8478550, 8478420, 8477404, 8478483, 8477933, 8479314, 8476887, 8475166, 8484984, 8482078, 8484387, 8471214, 8479407, 8485402, 8478010, 8480002, 8481523],
"goalies": [8476945, 8478048, 8474593],
"teams": [25, 22, 1, 52]
},
{
"name": "Marc-Antoine Dery",
"skaters": [8478402, 8478178, 8480839, 8480018, 8481557, 8482740, 8485366, 8481605, 8482116, 8478427, 8477447, 8484153, 8478038, 8484762, 8476880, 8481604, 8476462, 8478445, 8485402, 8476875, 8482702, 8478133],
"goalies": [8478009, 8475809, 8480843],
"teams": [21, 15, 4, 28]
},
{
"name": "Sabrina Ficara",
"skaters": [8477492, 8484801, 8480839, 8480039, 8481540, 8480036, 8485366, 8477404, 8474578, 8478427, 8479343, 8476887, 8478397, 8484984, 8483515, 8479987, 8475754, 8481533, 8483516, 8482730, 8480002, 8482775],
"goalies": [8476883, 8475809, 8482487],
"teams": [21, 7, 4, 28]
},
{
"name": "Logan Bélanger",
"skaters": [8480069, 8484801, 8477956, 8480018, 8481540, 8482740, 8478420, 8479542, 8478483, 8482093, 8479343, 8476887, 8475166, 8484984, 8482078, 8480893, 8474564, 8479407, 8485402, 8478010, 8476468, 8481618],
"goalies": [8476883, 8480313, 8474593],
"teams": [12, 7, 1, 52]
},
{
"name": "Normand Yelle",
"skaters": [8480069, 8483457, 8480839, 8479318, 8479410, 8480036, 8485366, 8481605, 8474590, 8477933, 8483445, 8484153, 8478397, 8484984, 8483515, 8480893, 8480014, 8481581, 8482809, 8478010, 8480002, 8481618],
"goalies": [8479979, 8480313, 8480843],
"teams": [21, 7, 4, 28]
},
{
"name": "Arnaud Fournier",
"skaters": [8478402, 8484801, 8478864, 8481542, 8481540, 8482740, 8485366, 8477404, 8482116, 8478427, 8482699, 8484153, 8475166, 8484873, 8482078, 8480893, 8474564, 8481533, 8485402, 8476454, 8481598, 8482737],
"goalies": [8476883, 8480313, 8482487],
"teams": [21, 15, 4, 28]
},
{
"name": "Ariel Beauregard Breton",
"skaters": [8478402, 8477934, 8480839, 8479318, 8478398, 8480036, 8478420, 8479542, 8479420, 8477933, 8482699, 8476887, 8477946, 8484873, 8482078, 8480893, 8476462, 8481581, 8485402, 8482730, 8477346, 8481618],
"goalies": [8476883, 8480313, 8482661],
"teams": [21, 22, 4, 28]
},
{
"name": "Nicolas Besner",
"skaters": [8480069, 8483457, 8480839, 8479318, 8477939, 8484144, 8478420, 8477404, 8478483, 8477933, 8479314, 8476887, 8477495, 8484984, 8482078, 8484387, 8478013, 8481581, 8485402, 8482730, 8476468, 8482737],
"goalies": [8476945, 8478048, 8480843],
"teams": [21, 22, 1, 52]
},
{
"name": "Jean-Sebastien Bisaillon",
"skaters": [8480069, 8480800, 8480839, 8479318, 8477939, 8478550, 8478420, 8479542, 8478483, 8477933, 8479343, 8476887, 8477946, 8484984, 8483515, 8484387, 8471214, 8479407, 8485402, 8478010, 8476468, 8482737],
"goalies": [8476945, 8478048, 8480843],
"teams": [21, 22, 1, 52]
},
{
"name": "Alexandre Bergeron",
"skaters": [8480803, 8483457, 8480027, 8480018, 8481540, 8484144, 8485366, 8481605, 8478483, 8478427, 8479343, 8484153, 8471215, 8484984, 8480830, 8480893, 8475754, 8481533, 8485402, 8480064, 8482702, 8481618],
"goalies": [8476883, 8480313, 8482661],
"teams": [21, 7, 1, 28]
},
{
"name": "Pierre-Luc Pigeon",
"skaters": [8478402, 8484801, 8477956, 8480018, 8481540, 8478550, 8478420, 8479337, 8478483, 8477933, 8479314, 8483431, 8477495, 8484984, 8483515, 8480893, 8474564, 8481581, 8485402, 8478010, 8480002, 8481618],
"goalies": [8476883, 8475809, 8482487],
"teams": [8, 14, 1, 28]
},
{
"name": "Serge Masse",
"skaters": [8478402, 8480800, 8478864, 8479318, 8481540, 8484144, 8485366, 8477404, 8478483, 8478427, 8483445, 8484153, 8478038, 8484984, 8480830, 8479987, 8471214, 8478449, 8485406, 8476454, 8482702, 8481618],
"goalies": [8476883, 8476999, 8482661],
"teams": [21, 14, 4, 28]
},
{
"name": "Charles Gauthier",
"skaters": [8478402, 8483457, 8480839, 8480018, 8481540, 8478550, 8478420, 8477404, 8478483, 8477933, 8479314, 8476887, 8475166, 8484984, 8483515, 8484387, 8471214, 8479407, 8485402, 8478010, 8476468, 8481618],
"goalies": [8476945, 8478048, 8482487],
"teams": [8, 14, 1, 28]
},
{
"name": "Samia Merazga",
"skaters": [8478460, 8480800, 8478864, 8481542, 8481540, 8477504, 8474600, 8481605, 8474578, 8480865, 8477447, 8476887, 8478397, 8484873, 8482078, 8481524, 8476462, 8481581, 8485406, 8482730, 8477346, 8482737],
"goalies": [8476883, 8480313, 8482661],
"teams": [21, 14, 1, 3]
},
{
"name": "Lucas Parkinson",
"skaters": [8480069, 8483457, 8480839, 8479318, 8481540, 8471675, 8485366, 8479337, 8478483, 8480865, 8479314, 8484153, 8477495, 8484873, 8483515, 8481524, 8474564, 8481581, 8483495, 8482730, 8480002, 8482775],
"goalies": [8476945, 8480313, 8482487],
"teams": [21, 14, 1, 28]
},
{
"name": "Jessica Forest",
"skaters": [8478402, 8484801, 8477956, 8480018, 8481540, 8471675, 8478420, 8479542, 8479420, 8478427, 8479314, 8473419, 8475166, 8484984, 8483515, 8482720, 8471214, 8477955, 8482809, 8476875, 8484145, 8481618],
"goalies": [8476883, 8480313, 8480045],
"teams": [12, 14, 4, 28]
},
{
"name": "Marc Cousineau",
"skaters": [8480069, 8483457, 8480839, 8480018, 8479345, 8477504, 8474600, 8477493, 8474590, 8477933, 8479343, 8479425, 8478397, 8484984, 8483515, 8484387, 8480014, 8481581, 8485402, 8478010, 8480002, 8482737],
"goalies": [8476883, 8478048, 8474593],
"teams": [21, 22, 1, 52]
},
{
"name": "Michael Bino",
"skaters": [8478402, 8484801, 8478864, 8480018, 8481540, 8484144, 8478420, 8477493, 8480801, 8478427, 8479314, 8484153, 8477946, 8484166, 8482078, 8480893, 8475754, 8481533, 8482809, 8480064, 8476468, 8481618],
"goalies": [8476883, 8475809, 8474593],
"teams": [13, 14, 4, 3]
},
{
"name": "Alexy Fafard",
"skaters": [8478402, 8484801, 8477956, 8481559, 8481557, 8484144, 8485366, 8477404, 8478483, 8477933, 8479343, 8480208, 8475166, 8484227, 8482078, 8481524, 8474564, 8479407, 8485402, 8478010, 8480002, 8481618],
"goalies": [8476883, 8480313, 8480981],
"teams": [12, 22, 1, 28]
},
{
"name": "Marie-Laurence Boutin",
"skaters": [8480069, 8480800, 8480839, 8480039, 8481557, 8482740, 8485366, 8481605, 8478483, 8480865, 8483445, 8476887, 8478397, 8484984, 8482078, 8480893, 8471214, 8478449, 8482809, 8478010, 8477346, 8482775],
"goalies": [8479979, 8480313, 8482487],
"teams": [21, 22, 2, 28]
},
{
"name": "Martin Brunet",
"skaters": [8480069, 8484801, 8477956, 8480018, 8478398, 8477504, 8478420, 8477404, 8478483, 8478427, 8479314, 8476887, 8477946, 8484873, 8480830, 8484387, 8476462, 8481533, 8485402, 8478010, 8480002, 8482775],
"goalies": [8476883, 8478048, 8482487],
"teams": [8, 14, 1, 28]
},
{
"name": "Rebecca Owen",
"skaters": [8478402, 8480800, 8478864, 8479318, 8477939, 8484144, 8478420, 8477493, 8478483, 8477933, 8479314, 8476887, 8478038, 8484984, 8482078, 8484387, 8476462, 8481581, 8485402, 8478010, 8476468, 8482737],
"goalies": [8476945, 8478048, 8480843],
"teams": [8, 22, 1, 52]
},
{
"name": "Gabriel De Muy Larose",
"skaters": [8477492, 8484801, 8478864, 8479318, 8481540, 8471675, 8485366, 8479542, 8479420, 8478427, 8479314, 8483431, 8477946, 8484227, 8476880, 8482720, 8471214, 8481533, 8482809, 8478010, 8484145, 8481618],
"goalies": [8476945, 8480313, 8482487],
"teams": [21, 7, 1, 28]
},
{
"name": "Josianne Lafontaine",
"skaters": [8478402, 8477934, 8478864, 8479318, 8477939, 8478550, 8478420, 8479542, 8478483, 8477933, 8479314, 8476887, 8477946, 8484873, 8482078, 8484387, 8471214, 8479407, 8485402, 8478010, 8476468, 8482737],
"goalies": [8476945, 8478048, 8474593],
"teams": [13, 22, 1, 52]
},
{
"name": "Soulaiman Benaamer",
"skaters": [8480069, 8480800, 8480839, 8481542, 8479345, 8482740, 8485366, 8481605, 8474578, 8477933, 8482699, 8476887, 8477946, 8484873, 8482078, 8480893, 8474564, 8479407, 8485406, 8478010, 8480002, 8482775],
"goalies": [8476883, 8480313, 8482661],
"teams": [21, 15, 4, 28]
},
{
"name": "Xavier Rousseau-Laliberte",
"skaters": [8480069, 8480800, 8480839, 8480039, 8479345, 8477504, 8485366, 8481605, 8474590, 8477933, 8477447, 8484153, 8477946, 8484227, 8480830, 8481524, 8474564, 8481581, 8485406, 8478010, 8480002, 8482737],
"goalies": [8476883, 8480313, 8482487],
"teams": [12, 68, 1, 28]
},
{
"name": "Andreanne Blais",
"skaters": [8480803, 8483457, 8480027, 8480018, 8481540, 8477504, 8474600, 8481605, 8482116, 8478427, 8483445, 8473419, 8478038, 8484984, 8483515, 8484387, 8471214, 8478445, 8483495, 8476875, 8482702, 8482737],
"goalies": [8475683, 8480280, 8482487],
"teams": [8, 22, 5, 23]
},
{
"name": "Matthew Totarella",
"skaters": [8480069, 8483457, 8480839, 8481542, 8479410, 8480036, 8485366, 8477493, 8479420, 8480865, 8477447, 8483431, 8478038, 8484873, 8483515, 8484387, 8476462, 8481581, 8482809, 8482730, 8477346, 8482737],
"goalies": [8479979, 8478048, 8482487],
"teams": [25, 14, 1, 3]
},
{
"name": "Dina Lagonskaya",
"skaters": [8476453, 8477934, 8478864, 8479318, 8479410, 8478550, 8478420, 8477493, 8480801, 8477933, 8479314, 8476887, 8477946, 8484984, 8480830, 8484387, 8480014, 8479407, 8485402, 8478010, 8480002, 8481523],
"goalies": [8476883, 8478048, 8474593],
"teams": [21, 22, 1, 52]
},
{
"name": "Martin Bélanger",
"skaters": [8478402, 8477934, 8482105, 8480018, 8478398, 8484144, 8485366, 8479542, 8478483, 8478427, 8475786, 8484153, 8478038, 8486067, 8483515, 8480893, 8475754, 8478445, 8483495, 8478010, 8480002, 8481618],
"goalies": [8476883, 8476999, 8482487],
"teams": [54, 7, 2, 52]
},
{
"name": "Julie Arseneault",
"skaters": [8478402, 8484801, 8480839, 8480018, 8481540, 8478550, 8485366, 8477493, 8474590, 8480865, 8479314, 8476887, 8478397, 8484984, 8483515, 8481524, 8471214, 8481581, 8482809, 8478010, 8480002, 8481618],
"goalies": [8476883, 8475809, 8482487],
"teams": [12, 7, 2, 28]
},
{
"name": "Eduardo",
"skaters": [8477492, 8477934, 8478864, 8479318, 8477939, 8478550, 8478420, 8479542, 8478483, 8477933, 8479314, 8476887, 8477946, 8484984, 8482078, 8484387, 8471214, 8479407, 8485402, 8478010, 8476468, 8481523],
"goalies": [8476945, 8478048, 8474593],
"teams": [21, 22, 1, 52]
},
{
"name": "Rami El Mays",
"skaters": [8478402, 8484801, 8480027, 8479325, 8481540, 8471675, 8485366, 8481605, 8474578, 8480865, 8483445, 8479425, 8477946, 8484984, 8477951, 8481524, 8475754, 8481581, 8485402, 8476875, 8484145, 8482737],
"goalies": [8475683, 8475809, 8482487],
"teams": [8, 7, 29, 3]
},
{
"name": "Nick Totarella",
"skaters": [8480803, 8483457, 8480839, 8480039, 8479345, 8484144, 8485366, 8477493, 8474578, 8480865, 8483445, 8484153, 8478397, 8484984, 8483515, 8481524, 8474564, 8481581, 8485406, 8482730, 8480002, 8481618],
"goalies": [8479979, 8480313, 8482487],
"teams": [21, 22, 5, 55]
},
{
"name": "Marlyn Tchoukuegno",
"skaters": [8477492, 8483457, 8478864, 8480039, 8479410, 8484144, 8475913, 8481605, 8474578, 8480865, 8483445, 8479425, 8471215, 8484166, 8483515, 8481604, 8476462, 8478445, 8485406, 8475168, 8484145, 8480074],
"goalies": [8479979, 8479406, 8480843],
"teams": [54, 6, 26, 18]
},
{
"name": "Lenna Gatouillat",
"skaters": [8480069, 8484801, 8478864, 8481559, 8481540, 8471675, 8474600, 8477404, 8480801, 8480865, 8479314, 8484153, 8471215, 8484984, 8476880, 8481604, 8476462, 8481581, 8485406, 8478010, 8477346, 8482775],
"goalies": [8479979, 8478048, 8482487],
"teams": [8, 22, 5, 3]
},
{
"name": "Simon-Pierre Lefebvre",
"skaters": [8480069, 8484801, 8478864, 8479318, 8477939, 8484144, 8485366, 8477493, 8478483, 8477933, 8483445, 8484153, 8477495, 8484227, 8483515, 8481524, 8471214, 8481581, 8485406, 8478010, 8482702, 8481618],
"goalies": [8476883, 8480313, 8474593],
"teams": [13, 15, 1, 28]
},
{
"name": "Mélanie Ouellette",
"skaters": [8478402, 8484801, 8480839, 8480018, 8481540, 8471675, 8485366, 8477404, 8478483, 8478427, 8479343, 8476887, 8478397, 8484984, 8483515, 8480893, 8480014, 8479407, 8483516, 8478010, 8480002, 8481618],
"goalies": [8478872, 8480313, 8474593],
"teams": [8, 22, 1, 28]
},
{
"name": "Laurence Gamache",
"skaters": [8480803, 8484801, 8480839, 8480018, 8481540, 8482740, 8478420, 8477493, 8479420, 8477933, 8479343, 8476887, 8475166, 8484873, 8483515, 8481524, 8475754, 8481581, 8485406, 8478010, 8480002, 8481618],
"goalies": [8479979, 8480313, 8482487],
"teams": [21, 7, 1, 28]
},
{
"name": "Cristina Murillo",
"skaters": [8480069, 8483457, 8480839, 8479325, 8481540, 8480036, 8485366, 8481605, 8474578, 8480865, 8483445, 8483431, 8478038, 8484984, 8480830, 8484387, 8476462, 8478445, 8485406, 8478010, 8484145, 8481618],
"goalies": [8476883, 8480313, 8474593],
"teams": [12, 68, 4, 28]
},
{
"name": "Julie Harvey",
"skaters": [8480069, 8480800, 8480839, 8481542, 8479410, 8480036, 8485366, 8481605, 8474578, 8480865, 8477447, 8476887, 8477495, 8484984, 8483515, 8481524, 8474564, 8478449, 8485406, 8476875, 8477346, 8481618],
"goalies": [8476883, 8480313, 8482487],
"teams": [21, 15, 1, 28]
},
{
"name": "Vincent Joyal",
"skaters": [8480069, 8480800, 8480839, 8480018, 8479345, 8480036, 8478420, 8477404, 8478483, 8478427, 8479343, 8484153, 8475166, 8484984, 8482078, 8480893, 8480014, 8479407, 8485406, 8478010, 8480002, 8481618],
"goalies": [8476883, 8480313, 8474593],
"teams": [21, 14, 4, 28]
},
{
"name": "Benjamin Arcand",
"skaters": [8480069, 8480800, 8478864, 8480018, 8479410, 8482740, 8485366, 8481605, 8474590, 8477933, 8479314, 8476887, 8477946, 8484984, 8477500, 8480893, 8476462, 8479407, 8483495, 8482730, 8480002, 8481618],
"goalies": [8476883, 8480313, 8482661],
"teams": [21, 14, 1, 28]
},
{
"name": "Bruno Cournoyer",
"skaters": [8478402, 8484801, 8477956, 8479318, 8478398, 8482740, 8478420, 8477404, 8479420, 8478427, 8483445, 8484153, 8475166, 8484762, 8483515, 8484387, 8471214, 8479407, 8485406, 8478010, 8480002, 8482775],
"goalies": [8479979, 8480280, 8482487],
"teams": [25, 15, 5, 28]
},
{
"name": "Mathieu St-Pierre",
"skaters": [8480069, 8483457, 8480839, 8479318, 8481540, 8477504, 8478420, 8477493, 8478483, 8477933, 8479314, 8476887, 8478038, 8484873, 8482078, 8484387, 8480014, 8481581, 8485406, 8478010, 8484145, 8481618],
"goalies": [8479979, 8478048, 8482487],
"teams": [8, 14, 1, 28]
},
{
"name": "Francis Emond",
"skaters": [8480069, 8480800, 8480839, 8481559, 8477939, 8482740, 8485366, 8481605, 8479420, 8477933, 8477447, 8484153, 8477946, 8484873, 8482078, 8481524, 8480014, 8481581, 8485406, 8482730, 8480002, 8482775],
"goalies": [8479979, 8480313, 8482487],
"teams": [21, 14, 19, 28]
},
{
"name": "Maxime Beaudry-Lemay",
"skaters": [8480069, 8483457, 8480027, 8479318, 8481540, 8480036, 8485366, 8481605, 8478483, 8478427, 8483445, 8484153, 8477946, 8484984, 8482078, 8482720, 8471214, 8479407, 8485402, 8478010, 8477346, 8481618],
"goalies": [8476945, 8478048, 8482487],
"teams": [8, 22, 2, 28]
},
{
"name": "Marc-Antoine Laforest",
"skaters": [8478402, 8484801, 8478864, 8480018, 8481540, 8484144, 8485366, 8477493, 8478483, 8477933, 8482699, 8484153, 8477946, 8484984, 8482078, 8481524, 8474564, 8478445, 8485406, 8476454, 8480002, 8481618],
"goalies": [8479979, 8476999, 8482487],
"teams": [12, 14, 4, 28]
},
{
"name": "Carine Adam",
"skaters": [8478402, 8477934, 8477956, 8479318, 8477939, 8478550, 8478420, 8477404, 8478483, 8477933, 8479314, 8476887, 8477946, 8484166, 8482078, 8484387, 8471214, 8479407, 8485402, 8478010, 8476468, 8481523],
"goalies": [8479979, 8478048, 8480843],
"teams": [13, 22, 1, 52]
},
{
"name": "Samantha Levac",
"skaters": [8478402, 8483457, 8477956, 8480018, 8481540, 8477504, 8485366, 8481605, 8474578, 8477933, 8483445, 8484153, 8478397, 8484984, 8483515, 8480893, 8478013, 8479407, 8485391, 8476875, 8481598, 8480074],
"goalies": [8476945, 8480280, 8482487],
"teams": [8, 7, 29, 28]
},
{
"name": "Xavier Lafortune",
"skaters": [8478402, 8484801, 8480027, 8480018, 8481540, 8482740, 8485366, 8477404, 8482116, 8478427, 8479343, 8476887, 8475166, 8486067, 8483515, 8482720, 8471214, 8481533, 8482809, 8475168, 8482702, 8481618],
"goalies": [8476883, 8480313, 8482487],
"teams": [21, 9, 2, 28]
},
{
"name": "Jean-Sebastien Langlois",
"skaters": [8480069, 8483457, 8478864, 8479318, 8477939, 8478550, 8485366, 8477404, 8478483, 8477933, 8479314, 8476887, 8477946, 8484984, 8482078, 8484387, 8471214, 8479407, 8485402, 8478010, 8476468, 8482737],
"goalies": [8479979, 8476999, 8480843],
"teams": [8, 22, 1, 28]
},
{
"name": "Chloe Sallé",
"skaters": [8478460, 8478178, 8476906, 8481559, 8479410, 8482740, 8478403, 8477493, 8474578, 8477933, 8479314, 8476887, 8477946, 8486067, 8480830, 8481604, 8474564, 8478445, 8485406, 8476454, 8477346, 8481618],
"goalies": [8478872, 8478048, 8480045],
"teams": [8, 68, 5, 55]
},
{
"name": "Sophie Couture",
"skaters": [8478460, 8483457, 8477956, 8480018, 8481540, 8480036, 8478403, 8479542, 8478483, 8480865, 8479314, 8473419, 8477495, 8484984, 8483515, 8479987, 8471214, 8477955, 8485402, 8475168, 8482702, 8482737],
"goalies": [8476883, 8476999, 8482487],
"teams": [12, 14, 26, 52]
},
{
"name": "Richard Verbanac",
"skaters": [8478402, 8480800, 8480839, 8479318, 8477939, 8477504, 8474600, 8479542, 8478483, 8480865, 8479314, 8476887, 8478038, 8484762, 8483515, 8481604, 8476462, 8481581, 8483516, 8482730, 8477346, 8481618],
"goalies": [8479979, 8480313, 8482487],
"teams": [21, 14, 4, 28]
},
{
"name": "Steeve Simard",
"skaters": [8478402, 8484801, 8480027, 8480018, 8481540, 8484144, 8474600, 8481605, 8479420, 8478427, 8483445, 8473419, 8478397, 8484984, 8483515, 8481524, 8480014, 8481533, 8483495, 8476875, 8481598, 8482737],
"goalies": [8476883, 8479406, 8474593],
"teams": [8, 7, 4, 52]
},
{
"name": "Vincent Coulombe",
"skaters": [8480069, 8484801, 8477956, 8480018, 8481557, 8482740, 8478403, 8477404, 8478483, 8477933, 8482699, 8484153, 8477946, 8484227, 8483515, 8481604, 8475754, 8478445, 8485406, 8478010, 8484145, 8481618],
"goalies": [8476883, 8480313, 8482487],
"teams": [8, 15, 4, 28]
},
{
"name": "Elisabeth Danis",
"skaters": [8480069, 8480800, 8480839, 8481559, 8481557, 8482740, 8485366, 8481605, 8479420, 8477933, 8477447, 8484153, 8477946, 8484227, 8482078, 8481524, 8474564, 8481581, 8485402, 8482730, 8480002, 8482737],
"goalies": [8476883, 8480313, 8482487],
"teams": [21, 7, 4, 28]
},
{
"name": "Pier-Olivier Hotte-Rene",
"skaters": [8477492, 8484801, 8480839, 8480039, 8481540, 8482740, 8478403, 8479337, 8479420, 8477933, 8479314, 8484153, 8477946, 8484984, 8482078, 8481604, 8475754, 8479407, 8483516, 8478010, 8484145, 8482737],
"goalies": [8479979, 8479406, 8480843],
"teams": [13, 22, 19, 28]
},
{
"name": "Karl St-André",
"skaters": [8480069, 8477934, 8478864, 8481559, 8478398, 8484144, 8478420, 8477493, 8478483, 8477933, 8483445, 8483431, 8478038, 8484984, 8483515, 8481604, 8480014, 8478449, 8483516, 8476875, 8480002, 8482775],
"goalies": [8479979, 8478048, 8482487],
"teams": [21, 14, 1, 16]
},
{
"name": "Benoit Gaudet",
"skaters": [8478402, 8483457, 8480839, 8479318, 8481540, 8482740, 8485366, 8479337, 8478483, 8478427, 8483445, 8484153, 8477495, 8484984, 8483515, 8481604, 8471214, 8479407, 8485406, 8478010, 8480002, 8481618],
"goalies": [8479979, 8478048, 8482487],
"teams": [21, 22, 1, 28]
},
{
"name": "Colin Barbeau",
"skaters": [8477492, 8477934, 8477956, 8479318, 8477939, 8478550, 8478420, 8479542, 8478483, 8477933, 8479314, 8476887, 8475166, 8484984, 8482078, 8484387, 8471214, 8479407, 8485402, 8478010, 8476468, 8482737],
"goalies": [8476945, 8478048, 8474593],
"teams": [21, 22, 1, 52]
},
{
"name": "Jean-Marc Gauthier",
"skaters": [8480069, 8484801, 8478864, 8480018, 8481540, 8478550, 8485366, 8477493, 8480801, 8478427, 8479314, 8476887, 8477946, 8484984, 8483515, 8479987, 8480014, 8478445, 8483495, 8478010, 8481598, 8482775],
"goalies": [8478009, 8478048, 8482661],
"teams": [21, 22, 4, 18]
},
{
"name": "Charles Simard",
"skaters": [8480069, 8483457, 8480027, 8480018, 8481540, 8480036, 8478420, 8477404, 8474590, 8476459, 8479343, 8484153, 8475166, 8484984, 8482078, 8479987, 8474564, 8479407, 8483495, 8475168, 8480002, 8481618],
"goalies": [8476883, 8480313, 8482487],
"teams": [21, 14, 1, 28]
},
{
"name": "Daniel Marcoux",
"skaters": [8478402, 8477934, 8477956, 8480018, 8481557, 8484144, 8478403, 8477404, 8478483, 8478427, 8483445, 8483431, 8477946, 8484984, 8476880, 8484387, 8471214, 8478445, 8482809, 8478010, 8482702, 8481618],
"goalies": [8475683, 8480280, 8482487],
"teams": [21, 6, 1, 3]
},
{
"name": "Nathalie Bourgeois",
"skaters": [8480803, 8483457, 8480839, 8480018, 8481540, 8480036, 8485366, 8481605, 8474578, 8476459, 8477447, 8476887, 8477946, 8484984, 8483515, 8479987, 8475754, 8479407, 8482809, 8478010, 8480002, 8482737],
"goalies": [8476883, 8475809, 8480981],
"teams": [21, 7, 4, 18]
},
{
"name": "Daniel Reichelson",
"skaters": [8477492, 8484801, 8478864, 8480039, 8481540, 8482740, 8485366, 8477404, 8478483, 8478427, 8482699, 8484153, 8477946, 8486067, 8480830, 8479987, 8474564, 8481533, 8483516, 8476454, 8480002, 8482737],
"goalies": [8476883, 8475809, 8480843],
"teams": [21, 68, 5, 28]
},
{
"name": "Gerald Tugas",
"skaters": [8478402, 8484801, 8477956, 8479318, 8481540, 8484144, 8485366, 8477493, 8482116, 8482093, 8479314, 8479425, 8478397, 8484984, 8482078, 8482720, 8478013, 8481581, 8485406, 8478010, 8480002, 8481618],
"goalies": [8476883, 8480313, 8482661],
"teams": [21, 22, 2, 28]
},
{
"name": "Eva Marre",
"skaters": [8478402, 8477934, 8480839, 8480018, 8481540, 8477504, 8485366, 8479542, 8474590, 8477933, 8483445, 8484153, 8477495, 8484984, 8483515, 8484387, 8476462, 8479407, 8483516, 8476875, 8476468, 8478133],
"goalies": [8476883, 8480313, 8482487],
"teams": [12, 22, 1, 28]
},
{
"name": "Serge Arguin",
"skaters": [8480803, 8480800, 8477956, 8480018, 8479345, 8477504, 8485366, 8481605, 8474578, 8480865, 8482699, 8476887, 8478397, 8484984, 8483515, 8479987, 8474564, 8479407, 8482809, 8476875, 8480002, 8482775],
"goalies": [8476883, 8480280, 8474593],
"teams": [21, 14, 2, 28]
},
{
"name": "Veronique Therrien",
"skaters": [8480069, 8484801, 8477956, 8480018, 8481540, 8484144, 8485366, 8479337, 8482116, 8478427, 8479314, 8484153, 8471215, 8484984, 8483515, 8481604, 8476462, 8481533, 8485402, 8476454, 8484145, 8482737],
"goalies": [8476883, 8479406, 8482487],
"teams": [8, 7, 4, 28]
},
{
"name": "Jacob Bissonnette",
"skaters": [8480069, 8477934, 8477956, 8479318, 8477939, 8478550, 8478420, 8477404, 8478483, 8477933, 8479314, 8476887, 8477946, 8484984, 8482078, 8484387, 8471214, 8479407, 8485402, 8478010, 8476468, 8482737],
"goalies": [8476945, 8478048, 8474593],
"teams": [25, 22, 1, 52]
},
{
"name": "Kalvin Southern",
"skaters": [8477492, 8477934, 8477956, 8479318, 8477939, 8478550, 8478420, 8479542, 8478483, 8477933, 8479314, 8476887, 8475166, 8484984, 8482078, 8484387, 8471214, 8479407, 8485402, 8478010, 8476468, 8482737],
"goalies": [8476945, 8478048, 8474593],
"teams": [13, 22, 1, 52]
},
{
"name": "Ashley Nguyen",
"skaters": [8478402, 8484801, 8480839, 8480039, 8478398, 8484144, 8485366, 8479337, 8479420, 8477933, 8482699, 8484153, 8478397, 8484984, 8483515, 8482720, 8474564, 8479407, 8483495, 8478010, 8480002, 8481523],
"goalies": [8476883, 8480313, 8482661],
"teams": [25, 15, 1, 28]
},
{
"name": "Yves Couture",
"skaters": [8480069, 8484801, 8480839, 8480018, 8481540, 8484144, 8485366, 8479542, 8479420, 8477933, 8483445, 8484153, 8477495, 8484227, 8483515, 8481604, 8480014, 8477955, 8485402, 8478010, 8482702, 8480074],
"goalies": [8476883, 8475809, 8482487],
"teams": [13, 7, 4, 28]
},
{
"name": "Axelle Monnot",
"skaters": [8480803, 8483457, 8480839, 8479325, 8481540, 8480036, 8485366, 8481605, 8480801, 8482093, 8479314, 8480208, 8478397, 8484984, 8483515, 8481524, 8476462, 8481581, 8485391, 8482730, 8482702, 8480074],
"goalies": [8476883, 8480313, 8480981],
"teams": [21, 14, 5, 28]
},
{
"name": "Andrew Middleton",
"skaters": [8477492, 8477934, 8480027, 8479318, 8477939, 8484144, 8478403, 8479542, 8478483, 8478427, 8477447, 8484153, 8475166, 8486067, 8483515, 8479987, 8471214, 8478445, 8482809, 8476454, 8480002, 8481618],
"goalies": [8475683, 8480313, 8482487],
"teams": [12, 7, 4, 28]
},
{
"name": "Olivier Lemoine",
"skaters": [8480803, 8480800, 8480839, 8480039, 8477939, 8477504, 8485366, 8477404, 8474578, 8480865, 8479343, 8476887, 8475166, 8484873, 8482078, 8481524, 8474564, 8479407, 8485406, 8478010, 8480002, 8482775],
"goalies": [8476883, 8480313, 8480843],
"teams": [21, 14, 4, 28]
},
{
"name": "Michel Bolduc",
"skaters": [8480803, 8484801, 8480839, 8479318, 8479345, 8482740, 8485366, 8481605, 8474578, 8477933, 8479314, 8476887, 8475166, 8484227, 8482078, 8481604, 8474564, 8479407, 8483516, 8478010, 8480002, 8482775],
"goalies": [8476883, 8480313, 8482661],
"teams": [13, 15, 1, 28]
},
{
"name": "Martin Beaulieu",
"skaters": [8480069, 8484801, 8480839, 8480018, 8481540, 8482740, 8478420, 8479542, 8479420, 8477933, 8479343, 8483431, 8478397, 8484984, 8480830, 8484387, 8480014, 8479407, 8485402, 8478010, 8480002, 8482737],
"goalies": [8476883, 8480313, 8474593],
"teams": [21, 22, 1, 52]
},
{
"name": "Caroline Bergeron",
"skaters": [8478460, 8483457, 8477956, 8480018, 8481540, 8477504, 8478420, 8479542, 8478483, 8480865, 8475786, 8473419, 8471215, 8484984, 8483515, 8481604, 8474564, 8481533, 8485406, 8482730, 8481598, 8481618],
"goalies": [8476883, 8476999, 8480981],
"teams": [12, 7, 1, 20]
},
{
"name": "Florence Gagnon",
"skaters": [8480069, 8480800, 8478864, 8479318, 8481540, 8484144, 8478420, 8479542, 8478483, 8477933, 8479314, 8473419, 8478397, 8486067, 8483515, 8484387, 8474564, 8478445, 8483495, 8478010, 8480002, 8482775],
"goalies": [8476883, 8478048, 8482487],
"teams": [13, 7, 1, 3]
},
{
"name": "Alexia Fiorilli",
"skaters": [8477492, 8477934, 8477956, 8479318, 8477939, 8482740, 8478420, 8477404, 8480801, 8477933, 8479314, 8476887, 8477946, 8484984, 8480830, 8484387, 8480014, 8479407, 8485402, 8478010, 8476468, 8481523],
"goalies": [8476945, 8478048, 8480843],
"teams": [25, 22, 1, 52]
},
{
"name": "John Greene",
"skaters": [8480069, 8484801, 8478864, 8480018, 8481540, 8471675, 8485366, 8477493, 8479420, 8478427, 8479314, 8484153, 8477495, 8484984, 8476880, 8479987, 8474564, 8481581, 8485406, 8476875, 8482702, 8481618],
"goalies": [8475683, 8478048, 8482487],
"teams": [21, 15, 1, 28]
},
{
"name": "Jules Saint-Jean",
"skaters": [8480069, 8483457, 8480839, 8480039, 8477939, 8477504, 8485366, 8477404, 8479420, 8480865, 8479314, 8476887, 8478397, 8484984, 8482078, 8481524, 8475754, 8481533, 8483516, 8476875, 8477346, 8482737],
"goalies": [8476945, 8475809, 8482661],
"teams": [21, 22, 2, 28]
},
{
"name": "Jean Lamoureux",
"skaters": [8478402, 8483457, 8477956, 8480018, 8481540, 8478550, 8478403, 8477493, 8478483, 8478427, 8477447, 8483431, 8477495, 8484227, 8480830, 8481604, 8471214, 8481533, 8483495, 8476454, 8480002, 8481618],
"goalies": [8476945, 8480280, 8480045],
"teams": [12, 22, 17, 55]
},
{
"name": "Bakar Amara",
"skaters": [8478402, 8477934, 8480839, 8479318, 8477939, 8478550, 8474600, 8477493, 8480801, 8477933, 8479314, 8476887, 8478038, 8484984, 8480830, 8484387, 8471214, 8481581, 8485402, 8478010, 8476468, 8482737],
"goalies": [8476945, 8478048, 8474593],
"teams": [25, 22, 1, 52]
},
{
"name": "Steven Parent",
"skaters": [8480803, 8484801, 8480839, 8479318, 8481540, 8482740, 8485366, 8481605, 8482116, 8477933, 8483445, 8484153, 8475166, 8484227, 8482078, 8481524, 8480014, 8478449, 8483516, 8478010, 8480002, 8481618],
"goalies": [8479979, 8480313, 8482661],
"teams": [13, 15, 1, 28]
},
{
"name": "Jean-Benoit Boucher",
"skaters": [8480069, 8480800, 8480839, 8480039, 8481557, 8482740, 8485366, 8481605, 8478483, 8477933, 8482699, 8484153, 8475166, 8484227, 8482078, 8481524, 8474564, 8481581, 8483516, 8482730, 8481598, 8481618],
"goalies": [8476883, 8480313, 8474593],
"teams": [12, 68, 1, 28]
},
{
"name": "Jean Gohin",
"skaters": [8478402, 8477934, 8477956, 8479318, 8477939, 8478550, 8478420, 8477493, 8478483, 8477933, 8479314, 8476887, 8477946, 8484984, 8482078, 8484387, 8471214, 8479407, 8485402, 8478010, 8480002, 8481523],
"goalies": [8476945, 8478048, 8474593],
"teams": [13, 22, 1, 52]
},
{
"name": "Philippe Khalil",
"skaters": [8480069, 8484801, 8478864, 8480018, 8481540, 8480036, 8485366, 8477404, 8479420, 8478427, 8479343, 8484153, 8478397, 8484984, 8480830, 8484387, 8476462, 8478449, 8483495, 8478010, 8480002, 8482775],
"goalies": [8476883, 8476999, 8480843],
"teams": [21, 7, 1, 3]
},
{
"name": "Xavier Leblanc",
"skaters": [8480803, 8480800, 8480839, 8479318, 8477939, 8482740, 8485366, 8481605, 8478483, 8478427, 8482699, 8484153, 8475166, 8484873, 8482078, 8481524, 8474564, 8479407, 8485402, 8482730, 8480002, 8481618],
"goalies": [8479979, 8480313, 8482487],
"teams": [25, 15, 4, 28]
},
{
"name": "Emmanuelle Lajoie",
"skaters": [8478402, 8484801, 8477956, 8479318, 8481557, 8482740, 8478403, 8477404, 8482116, 8477960, 8483445, 8484153, 8475166, 8484227, 8482078, 8480893, 8475754, 8479407, 8483516, 8482730, 8482702, 8481618],
"goalies": [8479979, 8480313, 8480981],
"teams": [21, 22, 19, 28]
},
{
"name": "Anne-Laurence Trudeau",
"skaters": [8478402, 8483457, 8477956, 8480018, 8481540, 8478550, 8478420, 8477404, 8480801, 8477933, 8479314, 8476887, 8477946, 8484984, 8483515, 8484387, 8480014, 8479407, 8485406, 8476875, 8480002, 8480074],
"goalies": [8476945, 8478048, 8482487],
"teams": [8, 22, 1, 52]
},
{
"name": "Xavier Monette",
"skaters": [8478402, 8483457, 8478864, 8479325, 8478398, 8477504, 8478403, 8481605, 8480801, 8480865, 8479314, 8473419, 8478397, 8484873, 8483515, 8480893, 8471214, 8477955, 8485391, 8482730, 8476468, 8482737],
"goalies": [8476883, 8479406, 8482487],
"teams": [21, 14, 26, 3]
},
{
"name": "Dominic Neveu",
"skaters": [8480069, 8484801, 8478864, 8480018, 8481557, 8482740, 8485366, 8477493, 8479420, 8482093, 8483445, 8483431, 8477946, 8484984, 8483515, 8481604, 8480014, 8479407, 8485391, 8482730, 8480002, 8481618],
"goalies": [8476883, 8480313, 8474593],
"teams": [12, 68, 19, 28]
},
{
"name": "Serge Danis",
"skaters": [8480069, 8483457, 8480027, 8480018, 8479345, 8480036, 8478420, 8481605, 8474590, 8482093, 8483445, 8484153, 8478397, 8484984, 8483515, 8479987, 8475754, 8478445, 8482809, 8482730, 8484145, 8481618],
"goalies": [8475683, 8478048, 8482487],
"teams": [21, 7, 17, 55]
},
{
"name": "Mounir Tamimi",
"skaters": [8480069, 8480800, 8478864, 8480018, 8477939, 8477504, 8474600, 8477404, 8474590, 8480865, 8477447, 8476887, 8477946, 8484984, 8483515, 8484387, 8476462, 8479407, 8483495, 8476875, 8476468, 8481523],
"goalies": [8476883, 8480280, 8482487],
"teams": [25, 22, 26, 28]
},
{
"name": "Florence Riopel",
"skaters": [8477492, 8483457, 8477956, 8479318, 8477939, 8477504, 8478420, 8477404, 8474590, 8477933, 8479314, 8476887, 8477946, 8484984, 8482078, 8484387, 8476462, 8479407, 8483495, 8476875, 8476468, 8481618],
"goalies": [8476945, 8476999, 8480045],
"teams": [12, 22, 1, 3]
},
{
"name": "Guillaume Leblanc",
"skaters": [8480069, 8483457, 8477956, 8480018, 8481540, 8477504, 8485366, 8479542, 8478483, 8480865, 8483445, 8483431, 8477946, 8484984, 8483515, 8482720, 8480014, 8481533, 8485406, 8478010, 8476468, 8482737],
"goalies": [8476883, 8480280, 8482487],
"teams": [8, 14, 4, 28]
},
{
"name": "Shayne Renaud",
"skaters": [8478402, 8484801, 8478864, 8480018, 8481540, 8484144, 8478403, 8479542, 8478483, 8478427, 8483445, 8484153, 8475166, 8484984, 8483515, 8480893, 8480014, 8479407, 8485391, 8478010, 8482702, 8482775],
"goalies": [8476883, 8475809, 8482487],
"teams": [13, 22, 1, 28]
},
{
"name": "Jordan Moman",
"skaters": [8480069, 8483457, 8480839, 8480018, 8481540, 8482740, 8485366, 8477404, 8478483, 8480865, 8479343, 8483431, 8478397, 8484984, 8483515, 8482720, 8480014, 8477955, 8485406, 8478010, 8477346, 8481618],
"goalies": [8478872, 8480313, 8482661],
"teams": [8, 68, 19, 28]
},
{
"name": "Samuel Rouleau",
"skaters": [8477492, 8480800, 8477956, 8480018, 8481540, 8480036, 8478420, 8477493, 8474590, 8480865, 8479343, 8484153, 8475166, 8484984, 8483515, 8482720, 8476462, 8478445, 8485406, 8478010, 8480002, 8481618],
"goalies": [8476883, 8480280, 8482487],
"teams": [8, 14, 4, 28]
},
{
"name": "Ludovic Morissette",
"skaters": [8480069, 8480800, 8480839, 8480039, 8481540, 8480036, 8485366, 8481605, 8474578, 8477933, 8479343, 8479425, 8478038, 8484984, 8482078, 8481604, 8474564, 8481581, 8482809, 8478010, 8477346, 8482775],
"goalies": [8476883, 8475809, 8480843],
"teams": [21, 14, 5, 28]
},
{
"name": "Lyès Hacini",
"skaters": [8476453, 8483457, 8477956, 8480018, 8477939, 8484144, 8478403, 8479337, 8480801, 8480865, 8479314, 8476887, 8478038, 8484984, 8483515, 8481524, 8471214, 8479407, 8483516, 8475168, 8484145, 8481618],
"goalies": [8476883, 8479406, 8482487],
"teams": [8, 14, 26, 3]
},
{
"name": "Etienne Paquin-Foisy",
"skaters": [8480803, 8480800, 8480839, 8479318, 8479345, 8480036, 8485366, 8481605, 8474590, 8477933, 8479343, 8484153, 8477495, 8484762, 8483515, 8481524, 8474564, 8478449, 8485406, 8478010, 8476468, 8482775],
"goalies": [8478872, 8480313, 8482661],
"teams": [12, 68, 1, 3]
},
{
"name": "Ahmad Bou Aram",
"skaters": [8478402, 8484801, 8477956, 8480018, 8477939, 8477504, 8485366, 8477493, 8482116, 8482093, 8479314, 8473419, 8471215, 8484166, 8480830, 8479987, 8476462, 8477955, 8482809, 8480064, 8482702, 8482737],
"goalies": [8476883, 8480313, 8482487],
"teams": [13, 14, 26, 55]
},
{
"name": "Michael Brie",
"skaters": [8480069, 8483457, 8480839, 8480018, 8479345, 8477504, 8485366, 8481605, 8474578, 8480865, 8477447, 8479425, 8477946, 8484873, 8477951, 8480893, 8476462, 8481581, 8482809, 8476875, 8480002, 8482775],
"goalies": [8476883, 8475809, 8482487],
"teams": [12, 7, 5, 28]
},
{
"name": "Lauriane Marchand",
"skaters": [8478402, 8483457, 8478864, 8480018, 8481540, 8484144, 8485366, 8477493, 8478483, 8482093, 8479314, 8484153, 8475166, 8484984, 8480830, 8481524, 8474564, 8478445, 8485402, 8476875, 8476468, 8481523],
"goalies": [8476945, 8475809, 8482487],
"teams": [8, 22, 17, 28]
},
{
"name": "Jean Francois Boulet",
"skaters": [8480069, 8480800, 8478864, 8481559, 8481557, 8482740, 8485366, 8477493, 8478483, 8478427, 8482699, 8483431, 8475166, 8484227, 8477500, 8484387, 8475754, 8478449, 8485406, 8478010, 8482702, 8482775],
"goalies": [8476883, 8480313, 8474593],
"teams": [21, 14, 4, 28]
},
{
"name": "Janet Long",
"skaters": [8477492, 8484801, 8477956, 8481559, 8481540, 8471675, 8480023, 8479542, 8474590, 8477960, 8483445, 8476887, 8477946, 8484873, 8483515, 8484387, 8471214, 8479407, 8485402, 8478010, 8480002, 8481618],
"goalies": [8476883, 8479406, 8482487],
"teams": [8, 6, 5, 28]
},
{
"name": "Louis-Philippe Corriveau",
"skaters": [8480069, 8480800, 8480839, 8480039, 8481540, 8482740, 8485366, 8479542, 8474578, 8477933, 8479314, 8476887, 8477946, 8484873, 8482078, 8481524, 8476462, 8481581, 8482809, 8478010, 8480002, 8482737],
"goalies": [8476883, 8480313, 8482661],
"teams": [21, 14, 1, 28]
},
{
"name": "Philippe Denis-Ducharme",
"skaters": [8480069, 8480800, 8480839, 8479318, 8477939, 8477504, 8474600, 8477404, 8480801, 8480865, 8477447, 8476887, 8477946, 8484984, 8482078, 8484387, 8476462, 8481581, 8485402, 8478010, 8476468, 8482737],
"goalies": [8476945, 8478048, 8474593],
"teams": [25, 22, 1, 52]
},
{
"name": "Line Poirier",
"skaters": [8476453, 8478178, 8476906, 8480018, 8481540, 8471675, 8485366, 8477493, 8482116, 8478427, 8479343, 8473419, 8477946, 8484984, 8476880, 8479987, 8474564, 8479407, 8485406, 8476454, 8477346, 8481618],
"goalies": [8478009, 8480280, 8480981],
"teams": [8, 6, 4, 52]
},
{
"name": "Olivier Guimond",
"skaters": [8480069, 8483457, 8480839, 8480018, 8481540, 8478550, 8474600, 8477404, 8482116, 8476459, 8475786, 8479425, 8477946, 8484984, 8483515, 8481524, 8471214, 8478445, 8482809, 8476454, 8476468, 8481523],
"goalies": [8476945, 8479406, 8482487],
"teams": [8, 22, 5, 55]
},
{
"name": "Allen Chan",
"skaters": [8478402, 8484801, 8478864, 8479318, 8481540, 8482740, 8485366, 8477404, 8474590, 8478427, 8483445, 8484153, 8475166, 8484227, 8482078, 8484387, 8474564, 8478449, 8485406, 8478010, 8476468, 8482775],
"goalies": [8476883, 8475809, 8482661],
"teams": [21, 14, 4, 28]
},
{
"name": "Fabrice Danger",
"skaters": [8478402, 8484801, 8477956, 8479318, 8481540, 8484144, 8478403, 8477493, 8478483, 8480865, 8479314, 8484153, 8477946, 8484984, 8483515, 8484387, 8480014, 8479407, 8485402, 8478010, 8476468, 8482737],
"goalies": [8476883, 8478048, 8480843],
"teams": [25, 22, 1, 3]
},
{
"name": "Joel Labadie",
"skaters": [8480069, 8480800, 8480839, 8479318, 8479345, 8482740, 8485366, 8477404, 8474578, 8477933, 8482699, 8476887, 8477495, 8484873, 8483515, 8481524, 8471214, 8478449, 8485406, 8482730, 8480002, 8481618],
"goalies": [8479979, 8480313, 8482661],
"teams": [25, 15, 26, 28]
},
{
"name": "Frederic Langevin",
"skaters": [8480069, 8483457, 8480839, 8479318, 8481540, 8471675, 8485366, 8477404, 8479420, 8478427, 8479314, 8484153, 8477495, 8484984, 8483515, 8482720, 8476462, 8481533, 8482809, 8476454, 8481598, 8481618],
"goalies": [8478872, 8475809, 8482487],
"teams": [8, 7, 4, 28]
},
{
"name": "Jeanne Lemonde-Trudeau",
"skaters": [8480069, 8480800, 8480839, 8480039, 8477939, 8482740, 8485366, 8479542, 8479420, 8478427, 8477447, 8484153, 8477946, 8484227, 8482078, 8481524, 8474564, 8481581, 8485402, 8478010, 8480002, 8482737],
"goalies": [8479979, 8478048, 8474593],
"teams": [8, 24, 2, 52]
},
{
"name": "Dany Lafontaine",
"skaters": [8480069, 8480800, 8480839, 8479325, 8481557, 8480036, 8485366, 8481605, 8478483, 8477933, 8482699, 8484153, 8475166, 8484227, 8483515, 8481524, 8480014, 8479407, 8483516, 8478010, 8480002, 8481618],
"goalies": [8476883, 8480313, 8474593],
"teams": [13, 14, 4, 28]
},
{
"name": "Charles-Olivier Boudrias",
"skaters": [8480069, 8480800, 8480839, 8479318, 8477939, 8480036, 8485366, 8477404, 8480801, 8478427, 8477447, 8476887, 8478038, 8484984, 8483515, 8481524, 8476462, 8481581, 8485402, 8482730, 8477346, 8482775],
"goalies": [8476883, 8478048, 8482487],
"teams": [12, 22, 29, 52]
},
{
"name": "Amelie Mercier Arsenault",
"skaters": [8480069, 8480800, 8478864, 8479318, 8481540, 8480036, 8485366, 8477493, 8478483, 8478427, 8479314, 8476887, 8477495, 8484984, 8482078, 8484387, 8471214, 8479407, 8485402, 8476875, 8477346, 8482737],
"goalies": [8476883, 8478048, 8474593],
"teams": [8, 22, 1, 28]
},
{
"name": "Marine Quemeneur",
"skaters": [8478402, 8483457, 8480839, 8480018, 8479410, 8471675, 8485366, 8479337, 8474590, 8480865, 8479314, 8473419, 8477495, 8484762, 8483515, 8481524, 8476462, 8481581, 8482809, 8476875, 8484145, 8480074],
"goalies": [8475683, 8475809, 8482487],
"teams": [8, 14, 4, 28]
},
{
"name": "Tristan Juette",
"skaters": [8480803, 8480800, 8480839, 8480039, 8481540, 8480036, 8485366, 8481605, 8474590, 8477933, 8483445, 8484153, 8471215, 8484984, 8480830, 8481524, 8476462, 8481581, 8485402, 8478010, 8480002, 8481618],
"goalies": [8476883, 8480313, 8482487],
"teams": [21, 14, 1, 28]
},
{
"name": "Catherine Gaudio",
"skaters": [8480069, 8480800, 8480839, 8481559, 8481557, 8482740, 8485366, 8479542, 8474578, 8478427, 8479343, 8484153, 8477946, 8484762, 8482078, 8480893, 8476462, 8479407, 8483516, 8478010, 8480002, 8482775],
"goalies": [8476883, 8480313, 8482661],
"teams": [21, 15, 1, 28]
},
{
"name": "Marie-Claude Tremblay",
"skaters": [8478402, 8484801, 8477956, 8480018, 8481540, 8484144, 8474600, 8479542, 8478483, 8478427, 8479343, 8484153, 8475166, 8484984, 8483515, 8481524, 8476462, 8481581, 8483495, 8478010, 8482702, 8482775],
"goalies": [8476883, 8480280, 8482487],
"teams": [8, 7, 2, 28]
},
{
"name": "Anthony Lamer",
"skaters": [8478402, 8484801, 8480027, 8480018, 8481540, 8478550, 8485366, 8481605, 8478483, 8478427, 8479343, 8484153, 8478397, 8484984, 8476880, 8482720, 8480014, 8481533, 8485391, 8482730, 8484145, 8482775],
"goalies": [8476883, 8480280, 8474593],
"teams": [21, 15, 19, 3]
},
{
"name": "Marc-Antoine Lebel",
"skaters": [8480069, 8479323, 8480839, 8479318, 8479345, 8478550, 8474600, 8477493, 8478483, 8480865, 8477447, 8476887, 8478397, 8484873, 8480830, 8481524, 8476462, 8479407, 8483495, 8478010, 8477346, 8482737],
"goalies": [8479979, 8478048, 8474593],
"teams": [21, 14, 1, 3]
},
{
"name": "Vincent Cassabon",
"skaters": [8480069, 8483457, 8477956, 8479318, 8481540, 8478550, 8485366, 8481605, 8478483, 8477933, 8479343, 8483431, 8475166, 8484984, 8483515, 8481604, 8474564, 8478449, 8482809, 8478010, 8481598, 8481618],
"goalies": [8476883, 8480280, 8474593],
"teams": [21, 22, 19, 28]
},
{
"name": "Robert Austen",
"skaters": [8476453, 8484801, 8480839, 8480039, 8479410, 8478550, 8478420, 8479542, 8474578, 8477933, 8483445, 8473419, 8478038, 8484227, 8480830, 8479987, 8476462, 8478449, 8483516, 8475168, 8481598, 8480074],
"goalies": [8476883, 8478048, 8482487],
"teams": [12, 14, 2, 52]
},
{
"name": "Philippe Martin",
"skaters": [8480069, 8480800, 8480839, 8480039, 8477939, 8480036, 8485366, 8479542, 8474578, 8477933, 8483445, 8484153, 8477495, 8484873, 8480830, 8481524, 8480014, 8481581, 8482809, 8478010, 8480002, 8481618],
"goalies": [8476883, 8480313, 8482661],
"teams": [21, 14, 26, 52]
},
{
"name": "Kevin Gadbois",
"skaters": [8480803, 8483457, 8480839, 8480039, 8479345, 8484144, 8485366, 8477404, 8474578, 8477933, 8483445, 8476887, 8477495, 8484873, 8483515, 8480893, 8476462, 8479407, 8485406, 8478010, 8480002, 8481618],
"goalies": [8479979, 8480313, 8482661],
"teams": [21, 15, 4, 28]
},
{
"name": "Hubert Perreault",
"skaters": [8480069, 8483457, 8480839, 8480018, 8479410, 8482740, 8485366, 8481605, 8474590, 8477933, 8477447, 8484153, 8477495, 8484873, 8483515, 8481524, 8480014, 8479407, 8483516, 8482730, 8481598, 8481618],
"goalies": [8476883, 8480313, 8474593],
"teams": [21, 14, 5, 28]
},
{
"name": "Noémie Pinsonnault-Duchemin",
"skaters": [8480803, 8480800, 8480839, 8480018, 8481540, 8480036, 8478420, 8479542, 8478483, 8478427, 8479314, 8480208, 8478397, 8484984, 8483515, 8481524, 8471214, 8479407, 8483516, 8482730, 8480002, 8481618],
"goalies": [8476883, 8480280, 8482487],
"teams": [21, 22, 1, 28]
},
{
"name": "Vinh Truong",
"skaters": [8478402, 8480800, 8477956, 8480039, 8481540, 8478550, 8478420, 8477493, 8479420, 8480865, 8475786, 8476887, 8475166, 8484984, 8480830, 8484387, 8476462, 8479407, 8485406, 8478010, 8476468, 8481523],
"goalies": [8476883, 8478048, 8474593],
"teams": [21, 22, 1, 3]
},
{
"name": "George Forlini",
"skaters": [8480069, 8480800, 8477956, 8479318, 8479345, 8477504, 8485366, 8477404, 8482116, 8477960, 8483445, 8484153, 8475166, 8484984, 8483515, 8481524, 8471214, 8479407, 8485406, 8482730, 8480002, 8481618],
"goalies": [8479979, 8480313, 8474593],
"teams": [13, 14, 1, 28]
},
{
"name": "Samuel Leblanc",
"skaters": [8478402, 8483457, 8478864, 8480018, 8479410, 8480036, 8485366, 8477404, 8478483, 8482093, 8475786, 8484153, 8478038, 8484984, 8483515, 8482720, 8471214, 8478445, 8485406, 8476454, 8477346, 8481618],
"goalies": [8476883, 8475809, 8482661],
"teams": [12, 14, 19, 55]
},
{
"name": "Aymeric Bellefeuille",
"skaters": [8480069, 8483457, 8480839, 8480018, 8479345, 8480036, 8485366, 8477404, 8478483, 8478427, 8483445, 8484153, 8477495, 8484984, 8483515, 8481524, 8471214, 8481581, 8485406, 8478010, 8482702, 8481618],
"goalies": [8476883, 8478048, 8480843],
"teams": [8, 22, 1, 28]
},
{
"name": "Justine Fournier",
"skaters": [8478402, 8480800, 8480839, 8480018, 8477939, 8477504, 8474600, 8477404, 8479420, 8480865, 8479343, 8476887, 8475166, 8484166, 8483515, 8481524, 8480014, 8479407, 8483495, 8478010, 8480002, 8481618],
"goalies": [8479979, 8480313, 8482661],
"teams": [21, 22, 1, 28]
},
{
"name": "Patrick Bisson",
"skaters": [8480803, 8480800, 8480839, 8480039, 8477939, 8482740, 8485366, 8479542, 8474578, 8477933, 8483445, 8476887, 8477946, 8484227, 8483515, 8481604, 8480014, 8479407, 8483516, 8482730, 8480002, 8482737],
"goalies": [8476883, 8480313, 8480843],
"teams": [21, 7, 1, 52]
},
{
"name": "Danny Bouchard",
"skaters": [8478402, 8484801, 8480839, 8480039, 8478398, 8482740, 8485366, 8477404, 8482116, 8478427, 8483445, 8484153, 8478038, 8484984, 8482078, 8481524, 8480014, 8481533, 8485406, 8482730, 8480002, 8481618],
"goalies": [8476883, 8480313, 8480843],
"teams": [21, 24, 4, 28]
},
{
"name": "Naomie Curis-Friedman",
"skaters": [8478402, 8477934, 8478864, 8479318, 8481540, 8482740, 8485366, 8477404, 8474590, 8478427, 8483445, 8484153, 8477946, 8484984, 8483515, 8482720, 8480014, 8478449, 8485406, 8475168, 8482702, 8481618],
"goalies": [8476883, 8480280, 8474593],
"teams": [21, 14, 1, 28]
},
{
"name": "Guildo Gagnon",
"skaters": [8478402, 8484801, 8478864, 8480018, 8481540, 8484144, 8478420, 8477493, 8478483, 8477960, 8482699, 8483431, 8477946, 8484762, 8483515, 8480893, 8475754, 8478449, 8485402, 8480064, 8482702, 8482775],
"goalies": [8478009, 8478048, 8480045],
"teams": [8, 68, 19, 55]
},
{
"name": "Mohamad Bouaram",
"skaters": [8478402, 8480800, 8480839, 8480039, 8479345, 8480036, 8474600, 8481605, 8474590, 8480865, 8477447, 8479425, 8478397, 8484873, 8482078, 8480893, 8476462, 8481581, 8483495, 8482730, 8477346, 8481618],
"goalies": [8476883, 8480313, 8482661],
"teams": [21, 15, 1, 28]
},
{
"name": "Patrick Barbieri",
"skaters": [8480069, 8480800, 8478864, 8479318, 8481540, 8471675, 8478403, 8477404, 8479420, 8478427, 8479343, 8484153, 8477495, 8484873, 8482078, 8480893, 8476462, 8479407, 8485406, 8482730, 8484145, 8482775],
"goalies": [8479979, 8475809, 8480843],
"teams": [25, 24, 5, 52]
},
]

TEAM_INFO = {
    1: {"name": "New Jersey Devils", "abbrev": "NJD"},
    2: {"name": "New York Islanders", "abbrev": "NYI"},
    3: {"name": "New York Rangers", "abbrev": "NYR"},
    4: {"name": "Philadelphia Flyers", "abbrev": "PHI"},
    5: {"name": "Pittsburgh Penguins", "abbrev": "PIT"},
    6: {"name": "Boston Bruins", "abbrev": "BOS"},
    7: {"name": "Buffalo Sabres", "abbrev": "BUF"},
    8: {"name": "Montreal Canadiens", "abbrev": "MTL"},
    9: {"name": "Ottawa Senators", "abbrev": "OTT"},
    10: {"name": "Toronto Maple Leafs", "abbrev": "TOR"},
    12: {"name": "Carolina Hurricanes", "abbrev": "CAR"},
    13: {"name": "Florida Panthers", "abbrev": "FLA"},
    14: {"name": "Tampa Bay Lightning", "abbrev": "TBL"},
    15: {"name": "Washington Capitals", "abbrev": "WSH"},
    16: {"name": "Chicago Blackhawks", "abbrev": "CHI"},
    17: {"name": "Detroit Red Wings", "abbrev": "DET"},
    18: {"name": "Nashville Predators", "abbrev": "NSH"},
    19: {"name": "St. Louis Blues", "abbrev": "STL"},
    20: {"name": "Calgary Flames", "abbrev": "CGY"},
    21: {"name": "Colorado Avalanche", "abbrev": "COL"},
    22: {"name": "Edmonton Oilers", "abbrev": "EDM"},
    23: {"name": "Vancouver Canucks", "abbrev": "VAN"},
    24: {"name": "Anaheim Ducks", "abbrev": "ANA"},
    25: {"name": "Dallas Stars", "abbrev": "DAL"},
    26: {"name": "Los Angeles Kings", "abbrev": "LAK"},
    28: {"name": "San Jose Sharks", "abbrev": "SJS"},
    29: {"name": "Columbus Blue Jackets", "abbrev": "CBJ"},
    30: {"name": "Minnesota Wild", "abbrev": "MIN"},
    52: {"name": "Winnipeg Jets", "abbrev": "WPG"},
    53: {"name": "Arizona Coyotes", "abbrev": "ARI"},
    54: {"name": "Vegas Golden Knights", "abbrev": "VGK"},
    55: {"name": "Seattle Kraken", "abbrev": "SEA"},
    59: {"name": "Utah Hockey Club", "abbrev": "UTA"},
    68: {"name": "Utah Hockey Club", "abbrev": "UTA"},
}


def fetch_json(url):
    req = urllib.request.Request(
        url,
        headers={"User-Agent": "Mozilla/5.0 (compatible; NHLSuperPool/1.0)"},
    )
    with urllib.request.urlopen(req, timeout=30) as resp:
        return json.loads(resp.read().decode("utf-8"))


def load_previous():
    previous_ranks = {}
    previous_player_pts = {}
    previous_team_pts = {}
    existing_records = {}
    preserved_pts_last = {}
    preserved_team_pts_last = {}
    preserved_rank_change = {}
    preserved_trend = {}
    previous_trade_new_pts = {}
    preserved_trade_new_pts_last = {}
    same_day_rerun = False

    if not os.path.exists("data.json"):
        return (previous_ranks, previous_player_pts, previous_team_pts, existing_records,
                same_day_rerun, preserved_pts_last, preserved_team_pts_last,
                preserved_rank_change, preserved_trend, previous_trade_new_pts,
                preserved_trade_new_pts_last)

    old = {}
    try:
        with open("data.json", "r", encoding="utf-8") as f:
            old = json.load(f)
            existing_records = old.get("stats_records", {})
    except Exception:
        pass

    # Detection d'un 2e run le meme jour : si data.json a deja ete genere
    # aujourd'hui (date de Toronto), les deltas du jour (pts_last, rank_change)
    # ont deja ete calcules par le 1er run. Les recalculer contre ce data.json
    # les mettrait a 0 (la reference inclut deja les points de la soiree).
    # On preserve donc les valeurs du 1er run.
    try:
        upd = old.get("updated_at")
        if upd:
            upd_dt = datetime.fromisoformat(upd)
            if upd_dt.tzinfo is None:
                upd_dt = upd_dt.replace(tzinfo=ZoneInfo("UTC"))
            prev_date = upd_dt.astimezone(ZoneInfo("America/Toronto")).date()
            same_day_rerun = (prev_date == datetime.now(ZoneInfo("America/Toronto")).date())
    except Exception:
        same_day_rerun = False

    for i, p in enumerate(old.get("leaderboard", []), start=1):
        previous_ranks[p.get("name")] = i
        preserved_rank_change[p.get("name")] = p.get("rank_change", 0)
        preserved_trend[p.get("name")] = p.get("trend", "same")

    # D'abord la liste "players" : ce sont les points bruts LNH, non ajustes par les echanges.
    for pl in old.get("players", []):
        name = pl.get("name")
        if name:
            previous_player_pts[name] = pl.get("points", 0)
            preserved_pts_last[name] = pl.get("pts_last", 0)

    for p in old.get("leaderboard", []):
        for s in p.get("skaters", []) + p.get("goalies", []):
            # Ne jamais utiliser une entree d'echange comme reference : son "points"
            # vaut 0 (nouveau joueur) ou un score fige (ancien joueur), pas le total LNH.
            # C'est ce qui a fait passer Bouchard a pts_last = 72 pour tout le monde.
            if s.get("is_trade_new"):
                key = (p.get("name"), s.get("id"))
                previous_trade_new_pts[key] = s.get("points_since_trade", s.get("points", 0))
                preserved_trade_new_pts_last[key] = s.get("pts_last", 0)
            if s.get("is_trade"):
                continue
            name = s.get("name")
            if name and name not in previous_player_pts:
                previous_player_pts[name] = s.get("points", 0)
            if name and name not in preserved_pts_last:
                preserved_pts_last[name] = s.get("pts_last", 0)
        for t in p.get("teams", []):
            if t.get("is_trade_new"):
                trade_key = (p.get("name"), t.get("id"))
                previous_trade_new_pts[trade_key] = t.get(
                    "points_since_trade", t.get("points", 0))
                preserved_trade_new_pts_last[trade_key] = t.get("pts_last", 0)
            # Ne jamais utiliser une equipe d'echange comme reference brute :
            # ancienne = points figes, nouvelle = points depuis l'echange.
            if t.get("is_trade"):
                continue
            key = t.get("abbrev") or t.get("name")
            if key:
                previous_team_pts[key] = t.get("points", 0)
                preserved_team_pts_last[key] = t.get("pts_last", 0)

    return (previous_ranks, previous_player_pts, previous_team_pts, existing_records,
            same_day_rerun, preserved_pts_last, preserved_team_pts_last,
            preserved_rank_change, preserved_trend, previous_trade_new_pts,
            preserved_trade_new_pts_last)


def load_history_cache():
    if os.path.exists(HISTORY_FILE):
        try:
            with open(HISTORY_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return {"chart_dates": [], "cumulative_history": {}}


def save_history_cache(cache):
    with open(HISTORY_FILE, "w", encoding="utf-8") as f:
        json.dump(cache, f, ensure_ascii=False, indent=2)


def load_records():
    default = {
        "best_week": {"name": "\u2014", "points": 0, "date": "", "period": ""},
        "best_month": {"name": "\u2014", "points": 0, "date": "", "period": ""},
        "current_week": {"key": None, "scores": {}, "last_run_date": None},
        "current_month": {"key": None, "scores": {}, "last_run_date": None},
        "history": {"weeks": [], "months": []},
        "daily": {},
        "daily_points": {},
    }
    if not os.path.exists(RECORDS_FILE):
        return default
    try:
        with open(RECORDS_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
        for key, value in default.items():
            data.setdefault(key, value)
        return data
    except Exception:
        return default


def save_records(records):
    with open(RECORDS_FILE, "w", encoding="utf-8") as f:
        json.dump(records, f, ensure_ascii=False, indent=2)


def update_recent_points_history(leaderboard, records=None):
    # Fonction reprise du projet Official-Hatch-NHL-Pool, ou elle existe.
    # Dans TESTER elle avait disparu : c'est pour ca que recent_points.json
    # etait fige au 04 nov et que le badge feu ne marchait pas.
    # Chaque run : on decale la liste de 3 jours vers la gauche et on ajoute
    # les points de la derniere soiree a droite : [jour-2, jour-1, aujourd'hui].
    # pts_last3 = somme des 3.
    today = datetime.now(ZoneInfo("America/Toronto")).date().isoformat()

    recent_history = {}
    if os.path.exists(RECENT_POINTS_FILE):
        try:
            with open(RECENT_POINTS_FILE, "r", encoding="utf-8") as f:
                recent_history = json.load(f)
        except Exception:
            recent_history = {}

    # Garde-fou ajoute par rapport a l'officiel : si le script tourne 2 fois
    # le meme jour, on ne decale pas une 2e fois (sinon on perd un jour et
    # on ajoute 0). On remet juste pts_last3 depuis la liste existante.
    if records is not None and records.get("recent_points_last_run_date") == today:
        for p in leaderboard:
            p["pts_last3"] = sum(recent_history.get(p["name"], [0, 0, 0]))
        return

    for p in leaderboard:
        name = p["name"]
        night_pts = (
            sum(s.get("pts_last", 0) for s in p.get("skaters", [])) +
            sum(g.get("pts_last", 0) for g in p.get("goalies", [])) +
            sum(t.get("pts_last", 0) for t in p.get("teams", []))
        )

        user_history = recent_history.get(name, [0, 0, 0])
        user_history = [user_history[1], user_history[2], night_pts]
        recent_history[name] = user_history
        p["pts_last3"] = sum(user_history)

    with open(RECENT_POINTS_FILE, "w", encoding="utf-8") as f:
        json.dump(recent_history, f, ensure_ascii=False, indent=2)
    print(f"OK — {RECENT_POINTS_FILE} mis à jour.")
    if records is not None:
        records["recent_points_last_run_date"] = today


def update_friday_history(leaderboard):
    now = datetime.now(ZoneInfo("America/Toronto"))
    is_friday = (now.weekday() == 4)

    cache = load_history_cache()
    chart_dates = cache.get("chart_dates", [])
    cumulative_history = cache.get("cumulative_history", {})

    friday_label = now.strftime("%d %b")

    if is_friday and (not chart_dates or chart_dates[-1] != friday_label):
        chart_dates.append(friday_label)
        for p in leaderboard:
            name = p.get("name")
            total = p.get("total_points", 0)
            if name not in cumulative_history:
                cumulative_history[name] = []
            cumulative_history[name].append(total)
        save_history_cache({"chart_dates": chart_dates, "cumulative_history": cumulative_history})

    for p in leaderboard:
        name = p.get("name")
        total = p.get("total_points", 0)
        user_series = cumulative_history.get(name, [])
        
        if not user_series or user_series[-1] != total:
            p["history"] = user_series + [total]
        else:
            p["history"] = user_series

    return chart_dates


def with_pts_last(st, previous_player_pts, preserved_pts_last=None):
    entry = dict(st)
    name = entry.get("name", "")
    # 2e run le meme jour : garder le pts_last calcule par le 1er run.
    if preserved_pts_last is not None and name in preserved_pts_last:
        entry["pts_last"] = preserved_pts_last[name]
        return entry
    current = entry.get("points", 0)
    if name in previous_player_pts:
        entry["pts_last"] = max(0, current - previous_player_pts[name])
    else:
        entry["pts_last"] = 0
    return entry


def with_team_pts_last(st, previous_team_pts, preserved_team_pts_last=None):
    entry = dict(st)
    key = entry.get("abbrev") or entry.get("name", "")
    # 2e run le meme jour : garder le pts_last calcule par le 1er run.
    if preserved_team_pts_last is not None and key in preserved_team_pts_last:
        entry["pts_last"] = preserved_team_pts_last[key]
        return entry
    current = entry.get("points", 0)
    if key in previous_team_pts:
        entry["pts_last"] = max(0, current - previous_team_pts[key])
    else:
        entry["pts_last"] = 0
    return entry


def parse_player(pid, data):
    first = ""
    last = ""
    if isinstance(data.get("firstName"), dict):
        first = data["firstName"].get("default", "")
    else:
        first = data.get("firstName") or ""
    if isinstance(data.get("lastName"), dict):
        last = data["lastName"].get("default", "")
    else:
        last = data.get("lastName") or ""
    full_name = f"{first} {last}".strip() or f"ID {pid}"

    pos_code = data.get("position") or data.get("positionCode") or "F"
    if isinstance(pos_code, dict):
        pos_code = pos_code.get("code") or pos_code.get("default") or "F"
    pos_code = str(pos_code).upper().strip()

    if pos_code == "G":
        position = "G"
    elif pos_code == "D":
        position = "D"
    else:
        position = "A"

    abbrev = str(
        data.get("currentTeamAbbrev")
        or data.get("teamAbbrev")
        or ""
    ).upper()

    goals = assists = points = 0
    wins = shutouts = ot_losses = 0
    found = False

    for st in data.get("seasonTotals") or []:
        if str(st.get("season")) != SEASON_ID:
            continue
        if st.get("gameTypeId") not in (2, "2"):
            continue
        league = str(st.get("leagueAbbrev") or "NHL").upper()
        if league not in ("NHL",):
            continue

        # Un joueur echange en cours de saison a UNE entree seasonTotals PAR
        # equipe (ex. Larkin 2026-27 : Detroit 2 B / 4 P + Montreal 0 B / 1 P).
        # Il faut ADDITIONNER toutes les equipes au lieu de s'arreter a la
        # premiere (l'ancien `break` jetait les points de la 2e equipe).
        if position == "G":
            wins += int(st.get("wins") or 0)
            shutouts += int(st.get("shutouts") or 0)
            ot_losses += int(st.get("otLosses") or st.get("overtimeLosses") or 0)
        else:
            goals += int(st.get("goals") or 0)
            assists += int(st.get("assists") or 0)
        found = True

    if found:
        if position == "G":
            points = wins * 4 + shutouts * 5 + ot_losses * 1
        elif position == "D":
            points = goals * 3 + assists * 2
        else:
            points = goals * 2 + assists * 1

    if not found:
        featured = data.get("featuredStats") or {}
        feat_season = str(featured.get("season") or "")
        if feat_season == SEASON_ID:
            reg = featured.get("regularSeason") or {}
            sub = reg.get("subSeason") if isinstance(reg, dict) else None
            if not isinstance(sub, dict) or not sub:
                sub = featured.get("subSeason") if isinstance(featured.get("subSeason"), dict) else {}
            if isinstance(sub, dict) and sub:
                if position == "G":
                    wins = int(sub.get("wins") or 0)
                    shutouts = int(sub.get("shutouts") or 0)
                    ot_losses = int(sub.get("otLosses") or sub.get("overtimeLosses") or 0)
                    points = wins * 4 + shutouts * 5 + ot_losses * 1
                else:
                    goals = int(sub.get("goals") or 0)
                    assists = int(sub.get("assists") or 0)
                    if position == "D":
                        points = goals * 3 + assists * 2
                    else:
                        points = goals * 2 + assists * 1

    return {
        "id": pid,
        "name": full_name,
        "abbrev": abbrev,
        "position": position,
        "goals": goals,
        "assists": assists,
        "points": points,
        "wins": wins,
        "shutouts": shutouts,
        "otLosses": ot_losses,
    }


def update_periodic_records(leaderboard, records):
    now = datetime.now(ZoneInfo("America/Toronto"))
    today = now.date().isoformat()
    # Le run du matin compte les points de la soiree d'avant, pas ceux du jour meme
    # (aucun match n'est joue a 7h du matin). On attribue donc pts_last a hier
    # si le run est avant midi, a aujourd'hui sinon. Sinon les points du dimanche
    # soir tomberaient dans la nouvelle semaine, et ceux du 31 oct dans novembre.
    game_date = now.date() - timedelta(days=1) if now.hour < 12 else now.date()
    current_week_key = game_date.strftime("%Y-W%V")  # ex: 2026-W46, lundi au dimanche
    current_month_key = game_date.strftime("%Y-%m")  # ex: 2026-11

    week = records.setdefault("current_week", {"key": None, "scores": {}, "last_run_date": None})
    month = records.setdefault("current_month", {"key": None, "scores": {}, "last_run_date": None})
    records.setdefault("best_week", {"name": "\u2014", "points": 0, "date": "", "period": ""})
    records.setdefault("best_month", {"name": "\u2014", "points": 0, "date": "", "period": ""})
    records.setdefault("history", {"weeks": [], "months": []})
    records.setdefault("daily", {})
    records.setdefault("daily_points", {})

    # Anti-double-comptage : si le script tourne 2 fois le meme jour, on ne rajoute rien
    if week.get("last_run_date") == today and month.get("last_run_date") == today:
        return records

    week_scores = dict(week.get("scores") or {})
    month_scores = dict(month.get("scores") or {})

    # 1. Cloture de la semaine precedente
    saved_week = week.get("key")
    if saved_week is None:
        week["key"] = current_week_key
    elif saved_week != current_week_key:
        if week_scores:
            best_prev_week_user = max(week_scores, key=week_scores.get)
            prev_week_pts = week_scores[best_prev_week_user]
            records["history"]["weeks"].append({
                "period": saved_week,
                "name": best_prev_week_user,
                "points": prev_week_pts,
                "date": f"Semaine {saved_week}",
            })
            current_best_week = records.get("best_week", {"points": 0})
            if prev_week_pts > current_best_week.get("points", 0):
                records["best_week"] = {
                    "name": best_prev_week_user,
                    "points": prev_week_pts,
                    "date": f"Semaine {saved_week}",
                    "period": saved_week,
                }
        week_scores = {}
        week["key"] = current_week_key

    # 2. Cloture du mois precedent
    saved_month = month.get("key")
    if saved_month is None:
        month["key"] = current_month_key
    elif saved_month != current_month_key:
        if month_scores:
            best_prev_month_user = max(month_scores, key=month_scores.get)
            prev_month_pts = month_scores[best_prev_month_user]
            records["history"]["months"].append({
                "period": saved_month,
                "name": best_prev_month_user,
                "points": prev_month_pts,
                "date": format_mois_fr(saved_month),
            })
            current_best_month = records.get("best_month", {"points": 0})
            if prev_month_pts > current_best_month.get("points", 0):
                records["best_month"] = {
                    "name": best_prev_month_user,
                    "points": prev_month_pts,
                    "date": format_mois_fr(saved_month),
                    "period": saved_month,
                }
        month_scores = {}
        month["key"] = current_month_key

    # 3. Accumulation des points du jour (pts_last = delta depuis le dernier data.json)
    daily_points = {}
    for p in leaderboard:
        name = p.get("name")
        night_pts = (
            sum(x.get("pts_last", 0) for x in p.get("skaters", [])) +
            sum(x.get("pts_last", 0) for x in p.get("goalies", [])) +
            sum(x.get("pts_last", 0) for x in p.get("teams", []))
        )
        daily_points[name] = night_pts
        week_scores[name] = week_scores.get(name, 0) + night_pts
        month_scores[name] = month_scores.get(name, 0) + night_pts

    week["scores"] = week_scores
    month["scores"] = month_scores
    week["last_run_date"] = today
    month["last_run_date"] = today

    # 4. Historique journalier : permet de verifier / reconstruire une semaine plus tard
    # Cle = date des matchs (game_date), pas date du run
    records["daily"][game_date.isoformat()] = {p.get("name"): p.get("total_points", 0) for p in leaderboard}
    records["daily_points"][game_date.isoformat()] = daily_points

    return records



TEAM_COLORS = {
    "ANA": "#F47A38", "BOS": "#FFB81C", "BUF": "#003087", "CAR": "#CE1126", "CBJ": "#002654",
    "CGY": "#C8102E", "CHI": "#CF0A2C", "COL": "#6F263D", "DAL": "#006847", "DET": "#CE1126",
    "EDM": "#FF4C00", "FLA": "#C8102E", "LAK": "#111111", "MIN": "#154734", "MTL": "#AF1E2D",
    "NJD": "#CE1126", "NSH": "#FFB81C", "NYI": "#00539B", "NYR": "#0038A8", "OTT": "#C52032",
    "PHI": "#F74902", "PIT": "#FCB514", "SJS": "#006D75", "SEA": "#001628", "STL": "#002F87",
    "TBL": "#002868", "TOR": "#00205B", "UTA": "#6CACE4", "VAN": "#00205B", "VGK": "#B4975A",
    "WPG": "#041E42", "WSH": "#C8102E",
}

JOURS_FR = ["lundi", "mardi", "mercredi", "jeudi", "vendredi", "samedi", "dimanche"]
MOIS_FR = ["janvier", "février", "mars", "avril", "mai", "juin", "juillet", "août",
           "septembre", "octobre", "novembre", "décembre"]


def format_date_fr(d):
    return f"{JOURS_FR[d.weekday()].capitalize()} {d.day} {MOIS_FR[d.month - 1]} {d.year}"


def _period_label_fr(goal):
    pd = goal.get("periodDescriptor", {}) or {}
    n = pd.get("number")
    tp = pd.get("periodType")
    if tp == "OT":
        return "Prolongation"
    if tp == "SO":
        return "Tirs de barrage"
    return {1: "1re période", 2: "2e période", 3: "3e période"}.get(n, f"Période {n}")


def _fmt_pct(v):
    return f".{round(v * 1000):03d}" if v is not None else "—"


def _team_out(t, records):
    return {
        "abbrev": t.get("abbrev", ""),
        "name": (t.get("name") or {}).get("default", ""),
        "logo": t.get("logo", ""),
        "record": records.get(t.get("abbrev", ""), ""),
        "score": t.get("score"),
        "sog": t.get("sog"),
        "color": TEAM_COLORS.get(t.get("abbrev", ""), "#425563"),
    }


def update_games_json(players_stats, all_skater_ids, all_goalie_ids):
    """Regenere games.json pour la section LNH (matchs d'hier + matchs de ce soir).
    Ne doit jamais faire echouer le run principal : toute erreur est loggee et ignoree."""
    try:
        tz = ZoneInfo("America/Toronto")
        today = datetime.now(tz).date()
        yesterday = today - timedelta(days=1)
        pool_ids = set(all_skater_ids) | set(all_goalie_ids)
        pool_by_team = {}
        for pid, st in (players_stats or {}).items():
            ab = (st.get("abbrev") or "").upper()
            if ab:
                pool_by_team.setdefault(ab, []).append(st)
        for lst in pool_by_team.values():
            lst.sort(key=lambda x: -(x.get("points") or 0))
        standings = fetch_json("https://api-web.nhle.com/v1/standings/now")
        records = {}
        for s in standings.get("standings", []):
            ab = s.get("teamAbbrev", {})
            ab = ab.get("default", "") if isinstance(ab, dict) else ab
            records[str(ab).upper()] = f"{s.get('wins')}-{s.get('losses')}-{s.get('otLosses')}"
        score_y = fetch_json(f"https://api-web.nhle.com/v1/score/{yesterday.isoformat()}")
        score_t = fetch_json(f"https://api-web.nhle.com/v1/score/{today.isoformat()}")
        y_games = []
        for g in score_y.get("games", []):
            away, home = g.get("awayTeam", {}), g.get("homeTeam", {})
            try:
                box = fetch_json(f"https://api-web.nhle.com/v1/gamecenter/{g.get('id')}/boxscore")
            except Exception as e:
                print(f"Erreur boxscore {g.get('id')}: {e}")
                box = {}
            pbg = box.get("playerByGameStats", {}) or {}
            goals = []
            for gl in g.get("goals", []):
                goals.append({
                    "period": _period_label_fr(gl),
                    "time": gl.get("timeInPeriod", ""),
                    "scorer": {
                        "id": gl.get("playerId"),
                        "name": (gl.get("name") or {}).get("default", ""),
                        "mugshot": gl.get("mugshot", ""),
                        "team": gl.get("teamAbbrev", ""),
                        "goalsToDate": gl.get("goalsToDate", 0),
                        "pool": gl.get("playerId") in pool_ids,
                    },
                    "assists": [
                        {"id": a.get("playerId"), "name": (a.get("name") or {}).get("default", ""),
                         "pool": a.get("playerId") in pool_ids}
                        for a in gl.get("assists", [])
                    ],
                    "awayScore": gl.get("awayScore"),
                    "homeScore": gl.get("homeScore"),
                })
            goalies = []
            for side, tab in (("awayTeam", away.get("abbrev", "")), ("homeTeam", home.get("abbrev", ""))):
                for gk in (pbg.get(side, {}) or {}).get("goalies", []):
                    if (gk.get("shotsAgainst") or 0) == 0 and not gk.get("decision"):
                        continue
                    pid = gk.get("playerId")
                    goalies.append({
                        "team": tab, "id": pid,
                        "name": (gk.get("name") or {}).get("default", ""),
                        "mugshot": f"https://assets.nhle.com/mugs/nhl/20262027/{tab}/{pid}.png",
                        "decision": "V" if gk.get("decision") == "W" else ("D" if gk.get("decision") == "L" else ""),
                        "shotsAgainst": gk.get("shotsAgainst"),
                        "goalsAgainst": gk.get("goalsAgainst"),
                        "saves": gk.get("saves"),
                        "savePctg": _fmt_pct(gk.get("savePctg")),
                        "pool": pid in pool_ids,
                    })
            y_games.append({"id": g.get("id"), "away": _team_out(away, records),
                            "home": _team_out(home, records), "goals": goals, "goalies": goalies})

        def to_et(utc):
            dt = datetime.strptime(utc, "%Y-%m-%dT%H:%M:%SZ") - timedelta(hours=5)
            return f"{dt.hour} h {dt.minute:02d}"

        t_games = []
        for g in score_t.get("games", []):
            away, home = g.get("awayTeam", {}), g.get("homeTeam", {})
            watch = []
            for ab in (away.get("abbrev", ""), home.get("abbrev", "")):
                watch += [p.get("name", "") for p in pool_by_team.get(ab, [])[:2]]
            t_games.append({"away": _team_out(away, records), "home": _team_out(home, records),
                            "startTime": to_et(g.get("startTimeUTC", "")), "watch": watch})
        out = {
            "generated_at": datetime.now().astimezone().isoformat(),
            "yesterday": {"date": yesterday.isoformat(), "label": format_date_fr(yesterday), "games": y_games},
            "tonight": {"date": today.isoformat(), "label": format_date_fr(today), "games": t_games},
        }
        with open("games.json", "w", encoding="utf-8") as f:
            json.dump(out, f, ensure_ascii=False, indent=1)
        print(f"OK — games.json : {len(y_games)} matchs hier, {len(t_games)} matchs ce soir")
    except Exception as e:
        print(f"Erreur games.json (ignoree) : {e}")


def main():
    (previous_ranks, previous_player_pts, previous_team_pts, existing_records,
     same_day_rerun, preserved_pts_last, preserved_team_pts_last,
     preserved_rank_change, preserved_trend, previous_trade_new_pts,
     preserved_trade_new_pts_last) = load_previous()
    records = load_records()

    # 2e run le meme jour : on rafraichit les totaux de saison et games.json,
    # mais on preserve les deltas du jour (pts_last, rank_change) du 1er run.
    keep_pts_last = preserved_pts_last if same_day_rerun else None
    keep_team_pts_last = preserved_team_pts_last if same_day_rerun else None
    keep_trade_new_pts_last = preserved_trade_new_pts_last if same_day_rerun else None
    if same_day_rerun:
        print("2e run le meme jour detecte : pts_last et rank_change preserves depuis le run precedent.")

    all_skater_ids = set()
    all_goalie_ids = set()
    all_team_ids = set()
    for p in PARTICIPANTS:
        all_skater_ids.update(p["skaters"])
        all_goalie_ids.update(p["goalies"])
        all_team_ids.update(p["teams"])

    players_stats = {}

    for pid in sorted(all_skater_ids | all_goalie_ids):
        try:
            data = fetch_json(f"https://api-web.nhle.com/v1/player/{pid}/landing")
            players_stats[pid] = parse_player(pid, data)
        except Exception as e:
            print(f"Erreur joueur {pid}: {e}")
            players_stats[pid] = {
                "id": pid,
                "name": f"ID {pid}",
                "abbrev": "",
                "position": "G" if pid in all_goalie_ids else "A",
                "goals": 0,
                "assists": 0,
                "points": 0,
                "wins": 0,
                "shutouts": 0,
                "otLosses": 0,
            }

    teams_by_abbrev = {}
    try:
        standings = fetch_json("https://api-web.nhle.com/v1/standings/now")
        for t in standings.get("standings", []):
            abbrev = t.get("teamAbbrev", {})
            if isinstance(abbrev, dict):
                abbrev = abbrev.get("default", "")
            abbrev = str(abbrev or "").upper()
            if not abbrev:
                continue

            team_name = t.get("teamName", {})
            if isinstance(team_name, dict):
                team_name = team_name.get("default", abbrev)
            team_name = team_name or abbrev

            reg_wins = int(t.get("regulationWins") or 0)
            wins = int(t.get("wins") or 0)
            ot_wins = max(0, wins - reg_wins)
            ot_losses = int(t.get("otLosses") or 0)
            points = reg_wins * 3 + ot_wins * 2 + ot_losses * 1

            teams_by_abbrev[abbrev] = {
                "name": team_name,
                "abbrev": abbrev,
                "points": points,
                "reg_wins": reg_wins,
                "ot_wins": ot_wins,
                "ot_losses": ot_losses,
            }
        print(f"Standings chargés: {len(teams_by_abbrev)} équipes")
    except Exception as e:
        print(f"Erreur standings: {e}")

    teams_stats = {}
    for tid in all_team_ids:
        info = TEAM_INFO.get(tid, {"name": f"Équipe {tid}", "abbrev": ""})
        abbrev = (info.get("abbrev") or "").upper()
        if abbrev and abbrev in teams_by_abbrev:
            teams_stats[tid] = dict(teams_by_abbrev[abbrev])
        else:
            teams_stats[tid] = {
                "name": info["name"],
                "abbrev": abbrev,
                "points": 0,
                "reg_wins": 0,
                "ot_wins": 0,
                "ot_losses": 0,
            }

    leaderboard = []

    for p in PARTICIPANTS:
        att_pts = def_pts = goalie_pts = team_pts = 0
        skater_details = []
        goalie_details = []
        team_details = []

        for pid in p["skaters"]:
            st = players_stats.get(
                pid,
                {
                    "id": pid,
                    "name": f"ID {pid}",
                    "abbrev": "",
                    "points": 0,
                    "goals": 0,
                    "assists": 0,
                    "position": "A",
                },
            )
            st = with_pts_last(st, previous_player_pts, keep_pts_last)
            for entry in apply_trade_to_skater(p["name"], st, previous_trade_new_pts,
                                               keep_trade_new_pts_last):
                if entry.get("position") == "D":
                    def_pts += entry.get("points", 0)
                else:
                    att_pts += entry.get("points", 0)
                skater_details.append(entry)

        for pid in p["goalies"]:
            st = players_stats.get(
                pid,
                {
                    "id": pid,
                    "name": f"ID {pid}",
                    "abbrev": "",
                    "points": 0,
                    "wins": 0,
                    "shutouts": 0,
                    "otLosses": 0,
                    "position": "G",
                },
            )
            st = with_pts_last(st, previous_player_pts, keep_pts_last)
            for entry in apply_trade_to_goalie(p["name"], st, previous_trade_new_pts,
                                               keep_trade_new_pts_last):
                goalie_pts += entry.get("points", 0)
                goalie_details.append(entry)

        for tid in p["teams"]:
            st = teams_stats.get(tid)
            if st is None:
                info = TEAM_INFO.get(tid, {"name": f"Équipe {tid}", "abbrev": ""})
                st = {
                    "name": info["name"],
                    "abbrev": info.get("abbrev", ""),
                    "points": 0,
                    "reg_wins": 0,
                    "ot_wins": 0,
                    "ot_losses": 0,
                }
            st = with_team_pts_last(st, previous_team_pts, keep_team_pts_last)
            for entry in apply_trade_to_team(p["name"], tid, st,
                                             previous_trade_new_pts,
                                             keep_trade_new_pts_last):
                team_pts += entry.get("points", 0)
                team_details.append(entry)

        total_points = att_pts + def_pts + goalie_pts + team_pts

        leaderboard.append(
            {
                "name": p["name"],
                "total_points": total_points,
                "att_pts": att_pts,
                "def_pts": def_pts,
                "goalie_pts": goalie_pts,
                "team_pts": team_pts,
                "skaters": skater_details,
                "goalies": goalie_details,
                "teams": team_details,
                "trades": [t for t in TRADES + GOALIE_TRADES + TEAM_TRADES if t["participant"] == p["name"]],
            }
        )

    leaderboard.sort(key=lambda x: x["total_points"], reverse=True)

    for new_rank, p in enumerate(leaderboard, start=1):
        old_rank = previous_ranks.get(p["name"])
        p["rank"] = new_rank

        # 2e run le meme jour : garder le mouvement calcule par le 1er run
        # (le recalculer contre les rangs de ce matin donnerait 0 partout).
        if same_day_rerun and p["name"] in preserved_rank_change:
            p["rank_change"] = preserved_rank_change[p["name"]]
            p["trend"] = preserved_trend.get(p["name"], "same")
        elif old_rank is None:
            p["rank_change"] = 0
            p["trend"] = "same"
        else:
            p["rank_change"] = old_rank - new_rank
            if old_rank == new_rank:
                p["trend"] = "same"
            elif new_rank < old_rank:
                p["trend"] = "up"
            else:
                p["trend"] = "down"

    update_recent_points_history(leaderboard, records)
    chart_dates = update_friday_history(leaderboard)

    # Calcul dynamique de la meilleure soirée (best_night)
    max_night_pts = -1
    best_night_user = None
    for p in leaderboard:
        night_pts = (
            sum(x.get("pts_last", 0) for x in p.get("skaters", [])) +
            sum(x.get("pts_last", 0) for x in p.get("goalies", [])) +
            sum(x.get("pts_last", 0) for x in p.get("teams", []))
        )
        if night_pts > max_night_pts:
            max_night_pts = night_pts
            best_night_user = p.get("name")

    current_best_night = existing_records.get("best_night", {})
    if max_night_pts > current_best_night.get("points", 0):
        current_best_night = {
            "name": best_night_user,
            "points": max_night_pts,
            "date": datetime.now(ZoneInfo("America/Toronto")).strftime("%d %b %Y")
        }

    # Mise à jour des records de Semaine et de Mois
    records = update_periodic_records(leaderboard, records)
    save_records(records)

    stats_records = {
        "best_night": current_best_night,
        "best_week": records.get("best_week", {"name": "—", "points": 0, "date": ""}),
        "best_month": records.get("best_month", {"name": "—", "points": 0, "date": ""})
    }

    seen = {}
    for entry in leaderboard:
        for s in entry.get("skaters", []):
            if s.get("is_trade"):
                continue
            key = s.get("id") if s.get("id") is not None else s.get("name")
            if key is not None and key not in seen:
                seen[key] = s
        for g in entry.get("goalies", []):
            key = g.get("id") if g.get("id") is not None else g.get("name")
            if key is not None and key not in seen:
                seen[key] = g
    players_unique = list(seen.values())

    output = {
        "season": SEASON_ID,
        "updated_at": datetime.now().astimezone().isoformat(),
        "chart_dates": chart_dates if chart_dates else ["Début"],
        "stats_records": stats_records,
        "leaderboard": leaderboard,
        "players": players_unique,
    }

    update_games_json(players_stats, all_skater_ids, all_goalie_ids)

    with open("data.json", "w", encoding="utf-8") as f:
        json.dump(output, f, ensure_ascii=False, indent=2)

    print(f"OK — {len(leaderboard)} participants, {len(players_unique)} joueurs uniques → data.json")


if __name__ == "__main__":
    main()
