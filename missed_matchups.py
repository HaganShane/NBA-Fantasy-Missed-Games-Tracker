"""
ESPN Fantasy Basketball - Missed Game Counter
=============================================
Counts every individual missed game for every rostered player on every team
across an entire fantasy basketball season.

**The Big Picture**

The script talks to ESPN's hidden internal API (the same one their website uses behind the scenes) to pull your fantasy league data, then crunches it and writes a formatted Excel report. 
There are 4 main phases: authenticate, map the schedule, fetch player stats, and write the output.

A "miss" is defined as:
  - A player had a real NBA game scheduled that day, AND
  - They scored exactly 0 fantasy points (injury, DNP, coach's decision, etc.)

Players with no game scheduled that day are NOT counted.

Output: A formatted Excel workbook with four sheets:
  1. Summary           - leaderboard ranked by total missed games per team
  2. Weekly Breakdown  - grid of all teams
  3. Main Culprits     - top 8 players per team by missed games + estimated pts lost (missed games x avg FPTS)
  4. Per-Team Detail   - every individual miss listed by team, week, player

SETUP INSTRUCTIONS:
-------------------
1. Install dependencies:
      pip install requests openpyxl

2. Get your ESPN cookies (required for private leagues):
   a. Go to https://www.espn.com/fantasy/basketball and log in
   b. Open Developer Tools (F12) -> Application tab -> Cookies -> https://www.espn.com
   c. Copy the values for:
        - espn_s2  (very long encoded string)
        - SWID     (looks like {XXXXXXXX-XXXX-XXXX-XXXX-XXXXXXXXXXXX})
   Note: Cookies expire when you log out. Re-grab them if you get a 403 error.

3. Find your League ID:
   - It's in the URL when viewing your league:
     https://fantasy.espn.com/basketball/league?leagueId=XXXXXXXX

4. Fill in the CONFIG section below and run:
      python espn_missed_matchups.py
"""

import requests
import json
from collections import defaultdict
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ============================================================
#  CONFIG - fill these in
# ESPN's fantasy API is not publicly documented and requires you to be logged in. The `espn_s2` and `SWID` values are session cookies that ESPN sets in your browser when you log in - they basically prove to the server "this is a real logged-in user." 
# Without them, ESPN returns a 403 Forbidden error. The `SEASON` number is the year the season *ends* (so 2025-26 season = 2026).
# ============================================================
LEAGUE_ID  = 12345678               # Your ESPN league ID (integer)
SEASON     = 2026           # Season year (e.g. 2025 for 2024-25 season)
ESPN_S2    = ""
SWID       = ""
# ============================================================

# ============================================================
# URL Config
# This is ESPN's internal league management API (`lm-api-reads`). We discovered through debugging that `fantasy.espn.com` returns HTML (a webpage), but `lm-api-reads.fantasy.espn.com` returns raw JSON data. 
# The `fba` stands for Fantasy Basketball. The URL is constructed with your league ID and season baked in.
# The `HEADERS` block (especially the `User-Agent`) makes the request look like it's coming from a real Chrome browser. Without this, ESPN's CDN (CloudFront) detects it as a bot and blocks it.
# ============================================================
BASE_URL = f"https://lm-api-reads.fantasy.espn.com/apis/v3/games/fba/seasons/{SEASON}/segments/0/leagues/{LEAGUE_ID}"
COOKIES  = {"espn_s2": ESPN_S2, "SWID": SWID}
HEADERS  = {
    "Accept": "application/json",
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36",
    "Referer": "https://fantasy.espn.com/",
    "Origin": "https://fantasy.espn.com",
}


def get_league_info():
    """Fetch league settings including number of matchup weeks."""
    params = {"view": "mSettings"}
    r = requests.get(BASE_URL, params=params, cookies=COOKIES, headers=HEADERS)
    r.raise_for_status()
    return r.json()

def get_schedule_data():
    """
    Fetch full matchup schedule. Used to map individual game days (scoring periods)
    to matchup weeks. Each matchup has a pointsByScoringPeriod dict whose keys are
    the actual daily period numbers (e.g. week 18 = periods 126-132).
    """
    params = {"view": ["mMatchupScore", "mTeam"]}
    r = requests.get(BASE_URL, params=params, cookies=COOKIES, headers=HEADERS)
    r.raise_for_status()
    return r.json()

def get_scoring_period_data(scoring_period):
    """
    Fetch all team rosters with per-player stats for one specific game day.
    Called once per game day - 136 calls for a full season.
    """
    params = {"view": ["mRoster", "mTeam"], "scoringPeriodId": scoring_period}
    r = requests.get(BASE_URL, params=params, cookies=COOKIES, headers=HEADERS)
    r.raise_for_status()
    return r.json()


def get_player_name(roster_entry):
    """Extract player full name safely from a roster entry."""
    try:
        return roster_entry["playerPoolEntry"]["player"]["fullName"]
    except (KeyError, TypeError):
        return "Unknown Player"


def player_had_game_scheduled(roster_entry, scoring_period):
    """
    Check if a player had a real NBA game on a specific scoring period.
    Returns (had_game: bool, points: float | None).

    ESPN creates a stat entry (statSplitTypeId=5, statSourceId=0) for each
    scoring period the player had a game. No entry = no game scheduled.
    Entry with appliedTotal=0 = had a game but scored 0 (a miss).
    """
    stats = roster_entry.get("playerPoolEntry", {}).get("player", {}).get("stats", [])
    for stat in stats:
        if (
            stat.get("scoringPeriodId") == scoring_period
            and stat.get("statSourceId") == 0
            and stat.get("statSplitTypeId") == 5
        ):
            return True, stat.get("appliedTotal", 0)
    return False, None


def analyze_scoring_period(scoring_period, data):
    """
    For every rostered player on every team, check if they had a game
    and scored 0. Returns list of miss records, the team name map,
    player game stats for average calculation, and current injury statuses.
    All slots checked: active, bench (BE), and injured reserve (IR).
    """
    misses            = []
    player_game_stats = defaultdict(list)
    teams             = data.get("teams", [])
    team_map          = {}

    for team in teams:
        tid  = team["id"]
        loc  = team.get("location", "")
        nick = team.get("nickname", "")
        team_map[tid] = f"{loc} {nick}".strip() or team.get("name") or f"Team {tid}"

    for team in teams:
        tid       = team["id"]
        team_name = team_map[tid]
        for entry in team.get("roster", {}).get("entries", []):
            player_name      = get_player_name(entry)
            had_game, points = player_had_game_scheduled(entry, scoring_period)

            if had_game:
                if points and points > 0:
                    player_game_stats[player_name].append(points)
                if points == 0:
                    misses.append({
                        "scoring_period": scoring_period,
                        "team_id":        tid,
                        "team_name":      team_name,
                        "player_name":    player_name,
                        "points":         0,
                    })

    return misses, team_map, player_game_stats


# ----- Excel styling helpers -----

def style_header(cell, bg="1F4E79"):
    cell.font      = Font(bold=True, color="FFFFFF", name="Arial", size=11)
    cell.fill      = PatternFill("solid", start_color=bg)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

def style_subheader(cell):
    cell.font      = Font(bold=True, color="FFFFFF", name="Arial", size=10)
    cell.fill      = PatternFill("solid", start_color="2E75B6")
    cell.alignment = Alignment(horizontal="center", vertical="center")

def style_data(cell, bold=False, center=False, bg=None):
    cell.font      = Font(bold=bold, name="Arial", size=10)
    cell.alignment = Alignment(horizontal="center" if center else "left", vertical="center")
    if bg:
        cell.fill  = PatternFill("solid", start_color=bg)

def thin_border():
    s = Side(style="thin", color="CCCCCC")
    return Border(left=s, right=s, top=s, bottom=s)


def write_excel(all_misses, team_map, week_map, period_to_week, player_avgs,
                filepath):
    """
    Build and save the Excel workbook with four sheets:
      1. Summary          - ranked leaderboard
      2. Weekly Breakdown - teams 
      3. Main Culprits    - top 8 players per team + estimated points lost
      4. Per-Team Detail  - every miss row by row
    """
    wb             = Workbook()
    all_team_names = sorted(team_map.values())
    all_weeks      = sorted(w for w in week_map if w > 0)

    # ----- Sheet 1: Summary leaderboard -----
    ws1 = wb.active
    ws1.title = "Summary"

    ws1.merge_cells("A1:C1")
    ws1["A1"] = "ESPN FANTASY BASKETBALL - MISSED GAMES REPORT"
    style_header(ws1["A1"])
    ws1.row_dimensions[1].height = 28

    ws1["A2"] = f"Season: {SEASON}"
    ws1["B2"] = f"Weeks: {len(all_weeks)}"
    ws1["C2"] = f"Total Missed Games: {len(all_misses)}"
    for cell in [ws1["A2"], ws1["B2"], ws1["C2"]]:
        style_data(cell, bold=True, bg="D6E4F0")

    ws1.append([])
    for i, h in enumerate(["Rank", "Team", "Missed Games"], 1):
        ws1.cell(row=4, column=i, value=h)
        style_subheader(ws1.cell(row=4, column=i))

    team_counts = defaultdict(int)
    for m in all_misses:
        team_counts[m["team_name"]] += 1
    for tname in all_team_names:
        team_counts.setdefault(tname, 0)

    for rank, (tname, count) in enumerate(
        sorted(team_counts.items(), key=lambda x: x[1], reverse=True), 1
    ):
        row = ws1.max_row + 1
        ws1.cell(row=row, column=1, value=rank)
        ws1.cell(row=row, column=2, value=tname)
        ws1.cell(row=row, column=3, value=count)
        bg = "EBF3FB" if rank % 2 == 0 else None
        for col in range(1, 4):
            c = ws1.cell(row=row, column=col)
            style_data(c, center=(col != 2), bg=bg)
            c.border = thin_border()

    ws1.column_dimensions["A"].width = 8
    ws1.column_dimensions["B"].width = 32
    ws1.column_dimensions["C"].width = 16

    # ----- Sheet 2: Weekly breakdown grid -----
    ws2 = wb.create_sheet("Weekly Breakdown")

    ws2.merge_cells(f"A1:{get_column_letter(len(all_team_names)+1)}1")
    ws2["A1"] = "WEEKLY BREAKDOWN - Missed Games Per Team Per Week"
    style_header(ws2["A1"])
    ws2.row_dimensions[1].height = 28

    ws2.cell(row=2, column=1, value="Week")
    style_subheader(ws2.cell(row=2, column=1))
    for col, tname in enumerate(all_team_names, 2):
        ws2.cell(row=2, column=col, value=tname)
        style_subheader(ws2.cell(row=2, column=col))
    ws2.row_dimensions[2].height = 45

    week_team_counts = defaultdict(lambda: defaultdict(int))
    for m in all_misses:
        wk = period_to_week.get(m["scoring_period"], 0)
        week_team_counts[wk][m["team_name"]] += 1

    max_val = max(
        (week_team_counts[wk].get(t, 0) for wk in all_weeks for t in all_team_names),
        default=1
    )

    for row_i, wk in enumerate(all_weeks, 3):
        ws2.cell(row=row_i, column=1, value=week_map[wk])
        style_data(ws2.cell(row=row_i, column=1), bold=True,
                   bg="EBF3FB" if row_i % 2 == 0 else "FFFFFF")
        for col, tname in enumerate(all_team_names, 2):
            count = week_team_counts[wk].get(tname, 0)
            c     = ws2.cell(row=row_i, column=col, value=count if count > 0 else "")
            if count > 0:
                ratio  = min(count / max_val, 1.0)
                green  = int(255 - ratio * 200)
                c.fill = PatternFill("solid", start_color=f"FFFF{green:02X}00")
            bg = "EBF3FB" if row_i % 2 == 0 else "FFFFFF"
            style_data(c, center=True, bg=None if count > 0 else bg)
            c.border = thin_border()

    tot_row = ws2.max_row + 1
    ws2.cell(row=tot_row, column=1, value="TOTAL")
    ws2.cell(row=tot_row, column=1).font = Font(bold=True, color="FFFFFF", name="Arial")
    ws2.cell(row=tot_row, column=1).fill = PatternFill("solid", start_color="1F4E79")
    for col, tname in enumerate(all_team_names, 2):
        col_letter = get_column_letter(col)
        c = ws2.cell(row=tot_row, column=col,
                     value=f"=SUM({col_letter}3:{col_letter}{tot_row-1})")
        style_data(c, bold=True, center=True, bg="D6E4F0")
        c.border = thin_border()

    ws2.column_dimensions["A"].width = 12
    for col in range(2, len(all_team_names) + 2):
        ws2.column_dimensions[get_column_letter(col)].width = max(
            len(all_team_names[col-2]) + 2, 10
        )

    # ----- Sheet 3: Main Culprits -----
    # Top 8 players per team by missed games + season avg + estimated pts lost
    ws3 = wb.create_sheet("Main Culprits")

    ws3.merge_cells("A1:E1")
    ws3["A1"] = "MAIN CULPRITS - Top 8 Players Per Team by Missed Games"
    style_header(ws3["A1"])
    ws3.row_dimensions[1].height = 28

    ws3.merge_cells("A2:E2")
    ws3["A2"] = "Est. Pts Lost = player's avg pts/game (excl. DNPs)  x  games missed"
    ws3["A2"].font      = Font(italic=True, name="Arial", size=9, color="555555")
    ws3["A2"].alignment = Alignment(horizontal="left", vertical="center")
    ws3.row_dimensions[2].height = 16

    for col, h in enumerate(["Team", "Player", "Games Missed", "Avg Pts/Game", "Est. Pts Lost"], 1):
        ws3.cell(row=3, column=col, value=h)
        style_subheader(ws3.cell(row=3, column=col))

    # Build per-team per-player miss counts
    team_player_misses = defaultdict(lambda: defaultdict(int))
    for m in all_misses:
        team_player_misses[m["team_name"]][m["player_name"]] += 1

    row_i  = 4
    alt_bg = False
    for tname in sorted(team_player_misses.keys()):
        top8   = sorted(
            team_player_misses[tname].items(),
            key=lambda x: x[1],
            reverse=True
        )[:8]
        bg     = "EBF3FB" if alt_bg else "FFFFFF"
        alt_bg = not alt_bg

        for player_name, missed in top8:
            avg_pts  = player_avgs.get(player_name)
            est_lost = round(avg_pts * missed, 1) if avg_pts is not None else ""

            vals = [
                tname,
                player_name,
                missed,
                round(avg_pts, 2) if avg_pts is not None else "N/A",
                est_lost
            ]

            for col, val in enumerate(vals, 1):
                c = ws3.cell(row=row_i, column=col, value=val)
                style_data(c, bg=bg, center=(col in (3, 4, 5)))
                c.border = thin_border()
                if col in (4, 5) and isinstance(val, float):
                    c.number_format = "0.00"

            # Color-code Est. Pts Lost: deep orange >= 100, light orange >= 50
            if isinstance(est_lost, float):
                if est_lost >= 100:
                    ws3.cell(row=row_i, column=5).fill = PatternFill(
                        "solid", start_color="FFCC66")
                elif est_lost >= 50:
                    ws3.cell(row=row_i, column=5).fill = PatternFill(
                        "solid", start_color="FFEEBB")

            row_i += 1

        # Totals row for this team
        first_data_row = row_i - len(top8)
        last_data_row  = row_i - 1
        total_missed   = sum(missed for _, missed in top8)
        # Use Excel SUM formula for Est. Pts Lost column
        c_team  = ws3.cell(row=row_i, column=1, value=f"{tname} - TOTAL")
        c_miss  = ws3.cell(row=row_i, column=3, value=total_missed)
        c_avg   = ws3.cell(row=row_i, column=4, value="")
        c_est   = ws3.cell(row=row_i, column=5,
                           value=f"=SUM(E{first_data_row}:E{last_data_row})")
        for c in [c_team, c_miss, c_avg, c_est]:
            c.font      = Font(bold=True, name="Arial", size=10)
            c.fill      = PatternFill("solid", start_color="D6E4F0")
            c.border    = thin_border()
            c.alignment = Alignment(horizontal="left" if c == c_team else "center",
                                    vertical="center")
        c_est.number_format = "0.00"

        row_i += 1  # blank separator between teams
        row_i += 1

    ws3.column_dimensions["A"].width = 30
    ws3.column_dimensions["B"].width = 28
    ws3.column_dimensions["C"].width = 14
    ws3.column_dimensions["D"].width = 14
    ws3.column_dimensions["E"].width = 16

    # ----- Sheet 4: Per-team detail -----
    ws4 = wb.create_sheet("Per-Team Detail")

    ws4.merge_cells("A1:C1")
    ws4["A1"] = "PER-TEAM DETAIL - All Missed Games by Team"
    style_header(ws4["A1"])
    ws4.row_dimensions[1].height = 28

    for col, h in enumerate(["Team", "Week", "Player"], 1):
        ws4.cell(row=2, column=col, value=h)
        style_subheader(ws4.cell(row=2, column=col))

    misses_by_team = defaultdict(list)
    for m in all_misses:
        misses_by_team[m["team_name"]].append(m)

    row_i  = 3
    alt_bg = False
    for tname in sorted(misses_by_team.keys()):
        tmisses = sorted(misses_by_team[tname], key=lambda x: x["scoring_period"])
        bg      = "EBF3FB" if alt_bg else "FFFFFF"
        alt_bg  = not alt_bg
        for m in tmisses:
            wk    = period_to_week.get(m["scoring_period"], 0)
            label = week_map.get(wk, f"Week {wk}")
            for col, val in enumerate([tname, label, m["player_name"]], 1):
                c = ws4.cell(row=row_i, column=col, value=val)
                style_data(c, bg=bg)
                c.border = thin_border()
            row_i += 1

    ws4.column_dimensions["A"].width = 30
    ws4.column_dimensions["B"].width = 12
    ws4.column_dimensions["C"].width = 28

    # Freeze header rows on all sheets
    ws1.freeze_panes = ws1.cell(row=3, column=1)
    ws2.freeze_panes = ws2.cell(row=3, column=1)
    ws3.freeze_panes = ws3.cell(row=4, column=1)
    ws4.freeze_panes = ws4.cell(row=3, column=1)

    wb.save(filepath)
    print(f"  Excel report saved to: {filepath}")


def main():
    print("Fetching league info...")
    league_data          = get_league_info()
    settings             = league_data.get("settings", {})
    schedule_settings    = settings.get("scheduleSettings", {})
    matchup_period_count = schedule_settings.get("matchupPeriodCount", 22)

    print("Fetching schedule to map game days to weeks...")
    schedule_data  = get_schedule_data()
    period_to_week = {}

    for matchup in schedule_data.get("schedule", []):
        wk = matchup.get("matchupPeriodId")
        if wk is None or wk > matchup_period_count:
            continue
        for side in ("home", "away"):
            for period_str in matchup.get(side, {}).get("pointsByScoringPeriod", {}):
                period = int(period_str)
                period_to_week[period] = wk

    week_map    = {wk: f"Week {wk:>2}" for wk in range(1, matchup_period_count + 1)}
    all_periods = sorted(period_to_week.keys())

    if not all_periods:
        print("ERROR: Could not determine scoring periods from schedule.")
        return

    min_period = min(all_periods)
    max_period = max(all_periods)
    total      = max_period - min_period + 1
    print(f"Scoring periods found: {min_period} to {max_period} across {matchup_period_count} weeks")

    all_misses          = []
    team_map            = {}
    skipped             = 0
    all_player_game_pts = defaultdict(list)

    for period in range(min_period, max_period + 1):
        pct = period - min_period + 1
        print(f"  Fetching scoring period {period} ({pct}/{total})...", end="\r")
        try:
            data                             = get_scoring_period_data(period)
            misses, tmap, pgstats            = analyze_scoring_period(period, data)
            all_misses.extend(misses)
            team_map.update(tmap)
            for pname, pts_list in pgstats.items():
                all_player_game_pts[pname].extend(pts_list)
        except requests.HTTPError as e:
            skipped += 1
            if skipped <= 5:
                print(f"\n  WARNING/ERROR:  Period {period} failed: {e}")

    for p in range(min_period, max_period + 1):
        if p not in period_to_week:
            period_to_week[p] = 0
    if 0 not in week_map:
        week_map[0] = "Week ? (unassigned)"

    # Compute each player's season average from their actual game-by-game scores,
    # excluding games where they scored 0 (DNP/injury) - matching ESPN's displayed avg
    player_avgs = {}
    for pname, pts_list in all_player_game_pts.items():
        if len(pts_list) > 0:
            player_avgs[pname] = round(sum(pts_list) / len(pts_list), 2)

    print(f"\nDone! Analyzed {total} game days across {matchup_period_count} weeks.")
    print(f"Found {len(all_misses)} total missed games across all teams.")
    print(f"Computed averages for {len(player_avgs)} players.\n")

    write_excel(all_misses, team_map, week_map, period_to_week, player_avgs,
                "missed_matchups_results.xlsx")

    with open("missed_matchups_results.json", "w") as f:
        json.dump({
            "season":          SEASON,
            "league_id":       LEAGUE_ID,
            "scoring_periods": total,
            "total_misses":    len(all_misses),
            "detail":          all_misses,
        }, f, indent=2)
    print("  Raw data also saved to: missed_matchups_results.json\n")


if __name__ == "__main__":
    main()
