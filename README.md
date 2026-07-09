# PickEmStats

Stats and visualizations for an NFL confidence-pick pool. Reads weekly picks straight out of the group's Excel workbook and generates player/team standings plus a set of charts and an animated GIF summarizing the season.

## What it does

`statCalculator.py` opens `PickEm.xlsx` (via `xlwings`) and:

- Parses every `WeekN` sheet, where each row is a player and each column is a matchup (`AWAY @ HOME`), with picks entered as `TEAM (confidence)` and cell fill color (green/red) marking correct/incorrect picks.
- Computes per-player stats (pick accuracy, confidence-weighted accuracy, most/least confident picks) and writes them to a `League Stats` sheet.
- Computes per-team stats (wins, losses, win %, net confidence placed on them by the league) and writes them to a `Team Stats` sheet.
- Builds a player x team confidence pivot (`PlayerTeamConfidence` sheet).
- Generates chart images with team logos overlaid:
  - `Team_Confidence_vs_WinPct.png` — net confidence vs. win percentage
  - `Team_Confidence_Bar.png` — net confidence per team
  - `Top5_Rankings_Over_Time.png` — weekly rank trajectory for the top 5 players
  - `Confidence_Calibration.png` — whether high-confidence picks actually win more, per player
  - `Team_Loyalty_Heatmap.png` — average confidence each player places in each team
  - `Team_Confidence_Animated_Smooth.gif` — animated bar chart race of cumulative team confidence by week

## Requirements

- Python 3 with `xlwings`, `pandas`, `matplotlib`
- Microsoft Excel (xlwings drives a live Excel instance to read the workbook)
- Team logo PNGs in `logos/`, named by team code (e.g. `PHI.png`, `DAL.png`)

## Usage

```
python3 statCalculator.py
```

Set `SKIP_ANIMATION = True` in `statCalculator.py` to skip the (slow) GIF export.

## Files

- `PickEm.xlsx` — the pick pool workbook (weekly picks + generated stats sheets)
- `statCalculator.py` — stats + chart generation script
- `logos/` — NFL team logo images used in the charts
- `*.png`, `*.gif` — generated chart/animation outputs
