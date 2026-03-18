# ESPN Fantasy Basketball - Missed Game Counter

A Python script that connects to ESPN's internal fantasy basketball API and counts every individual missed game for every rostered player on every team across an entire season.

Built as a personal side project to answer the question: *"How many games did each team's players miss this season, and when?"*, since ESPN does not track it themselves

---

## What It Does

A **missed game** is defined as:
- A player had a NBA game scheduled that day, **AND**
- They scored exactly **0 fantasy points** (due to injury, DNP, coach's decision, etc.)

Players whose NBA team had no game scheduled that day are **not** counted - rest days and off nights are excluded automatically.

The script produces a formatted **Excel workbook** with three sheets:

| Sheet | Contents |

| **Summary** | Leaderboard ranked by total missed games per team |
| **Weekly Breakdown** | Grid of all teams x all weeks with heat-map coloring |
| **Per-Team Detail** | Every individual miss listed by team, week, slot, and player |

---

## How It Works

### Authentication
ESPN's fantasy API requires you to be logged in. The script uses two browser session cookies (`espn_s2` and `SWID`) to authenticate as a real user. Without these, ESPN returns a `403 Forbidden` error.

### The API
This script uses ESPN's **undocumented internal API** - the same one their website uses behind the scenes:
```
https://lm-api-reads.fantasy.espn.com/apis/v3/games/fba/seasons/{SEASON}/segments/0/leagues/{LEAGUE_ID}
```
The `view` query parameter controls what data is returned (`mSettings`, `mRoster`, `mTeam`, `mMatchupScore`).

### Scoring Period Mapping
One of the trickier parts: ESPN numbers game days sequentially through the whole season (e.g. periods 126-132 for week 18), not 1-7 per week. The script discovers the correct mapping by reading `pointsByScoringPeriod` from each matchup in the schedule - the keys of that dictionary are the actual daily scoring period numbers.

### Miss Detection
For each player on each game day, the script looks for a stat entry where:
- `statSourceId == 0` -> actual stats (not projections)
- `statSplitTypeId == 5` -> single scoring period (not season/weekly totals)
- `scoringPeriodId` matches the day being checked

If the entry **exists** and `appliedTotal == 0` -> the player had a game but missed it.
If **no entry exists** -> the player's team had no game that day -> not counted.

---

## Setup

### 1. Install Python
Download from [python.org](https://python.org/downloads). During installation, check **"Add Python to PATH"**.

### 2. Install Dependencies
```bash
pip install requests openpyxl
```

### 3. Get Your ESPN Cookies
Your league must be private, so the script needs your login session cookies:

1. Go to [espn.com/fantasy/basketball](https://espn.com/fantasy/basketball) and log in
2. Open DevTools (`F12`) -> **Application** tab -> **Cookies** -> `https://www.espn.com`
3. Copy the value of `espn_s2` (long encoded string)
4. Copy the value of `SWID` (looks like `{XXXXXXXX-XXXX-XXXX-XXXX-XXXXXXXXXXXX}`)

> **Note:** Cookies expire when you log out. Re-grab them if you get a 403 error.

### 4. Get Your League ID
It's in the URL when viewing your league:
```
https://fantasy.espn.com/basketball/league?leagueId=XXXXXXXX
```

### 5. Edit the Config
Open `espn_missed_matchups.py` in any text editor and fill in the top section:
```python
LEAGUE_ID  = 123456789      # Your league ID (integer)
SEASON     = 2026           # Year the season ENDS (2025-26 = 2026)
ESPN_S2    = "your_value"   # Keep the quotes
SWID       = "{your_value}" # Keep the quotes AND curly braces
```

### 6. Run It
```bash
python espn_missed_matchups.py
```

---

## Output

Two files are created in the same folder as the script:

- **`missed_matchups_results.xlsx`** - The formatted Excel report
- **`missed_matchups_results.json`** - Raw data for further analysis

Runtime is a few minutes since the script makes one API call per game day (~136 calls for a full season).

---

## Notes & Limitations

- **Undocumented API** - ESPN hasn't officially released this API. It could change or break at any time.
- **Current roster snapshot** - The API returns current rosters, not historical ones. Players who were traded or dropped mid-season will show on their current team. Their *stats* are still accurate though, so miss detection is unaffected.
- **Edge case** - A player who played a full game and scored exactly 0 fantasy points across all categories would technically be counted as a miss. This is extremely rare in practice.
- **Season config** - `SEASON` should be the year the season *ends*. The 2025-26 NBA season = `2026`.
- **Works for any year** - Change `SEASON` to pull any past season. Mid-season runs will only include completed weeks.

---

## Project Structure

```
missed_matchups.py     # Main script
missed_matchups_results.xlsx  # Generated Excel report (after running)
missed_matchups_results.json  # Generated raw data (after running)
README.md                   # This file
/screenshots                # folder with screenshots
```

---

## Example Output

```
Fetching league info...
Fetching schedule to map game days to weeks...
Scoring periods found: 1 to 136 across 19 weeks
  Fetching scoring period 136 (136/136)...
Done! Analyzed 136 game days across 19 weeks.
Found 1675 total missed games across all teams.
  Excel report saved to: missed_matchups_results.xlsx
  Raw data also saved to: missed_matchups_results.json
```

---

## Dependencies

| Package | Purpose |
|---|---|
| `requests` | HTTP requests to ESPN's API |
| `openpyxl` | Creating and formatting the Excel output |

---

*Built for personal use with a 10-team private ESPN Fantasy Basketball league. Tested on the 2025-26 NBA season.*
*Utlilized Claude AI for various errors that popped up during project, and some code snippets.*
