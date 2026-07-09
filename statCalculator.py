import xlwings as xw
import pandas as pd
import re
import matplotlib.pyplot as plt
from matplotlib.offsetbox import OffsetImage, AnnotationBbox
from matplotlib.colors import LinearSegmentedColormap, TwoSlopeNorm
import os
from matplotlib.animation import FuncAnimation, PillowWriter

# === CONFIG ===
WORKBOOK_FILE = "PickEm.xlsx"
GREEN_RGB = (0, 128, 0)
RED_RGB = (255, 0, 0)
LOGO_FOLDER = "logos"  # logos named like PHI.png, DAL.png, etc.
CHART_SCATTER_FILE = "Team_Confidence_vs_WinPct.png"
CHART_RANK_FILE = "Top5_Rankings_Over_Time.png"
CHART_BAR_FILE = "Team_Confidence_Bar.png"
CHART_CALIBRATION_FILE = "Confidence_Calibration.png"
CHART_LOYALTY_HEATMAP_FILE = "Team_Loyalty_Heatmap.png"
OUTPUT_GIF = "Team_Confidence_Animated_Smooth.gif"
FRAMES_PER_WEEK = 15  # animation smoothness
PAUSE_FRAMES = 15  # how long to pause after each week
SKIP_ANIMATION = False  # the animated GIF is by far the slowest step; set True to skip it

# Diverging pair used for charts with a positive/negative polarity (trusted vs. faded)
DIVERGING_BLUE = "#2a78d6"
DIVERGING_RED = "#e34948"
DIVERGING_NEUTRAL = "#f0efec"
INK_SECONDARY = "#52514e"
INK_MUTED = "#898781"
GRIDLINE = "#e1e0d9"
BASELINE = "#c3c2b7"

# Categorical palette, fixed hue order (never cycled/reassigned by rank)
CATEGORICAL_PALETTE = [
    "#2a78d6",  # blue
    "#1baf7a",  # aqua
    "#eda100",  # yellow
    "#008300",  # green
    "#4a3aa7",  # violet
    "#e34948",  # red
    "#e87ba4",  # magenta
    "#eb6834",  # orange
]

# Reordered subset for line charts with ~5 series: aqua and green both read as
# "green" at a glance, so this swaps aqua for red to keep every line distinct.
LINE_CHART_PALETTE = [
    CATEGORICAL_PALETTE[0],  # blue
    CATEGORICAL_PALETTE[5],  # red
    CATEGORICAL_PALETTE[2],  # yellow
    CATEGORICAL_PALETTE[3],  # green
    CATEGORICAL_PALETTE[4],  # violet
]


# === PARSING HELPERS ===
def parse_pick(text):
    if pd.isna(text):
        return None, None
    match = re.match(r"(\S+)\s*\((\d+)\)", str(text))
    return (match.group(1), int(match.group(2))) if match else (None, None)


def color_to_result(cell):
    if cell.color == GREEN_RGB:
        return True
    elif cell.color == RED_RGB:
        return False
    return None


def split_matchup(matchup):
    """Return (away, home) team codes from an 'AWAY @ HOME' matchup string."""
    away, home = [x.strip() for x in matchup.split("@")]
    return away, home


# === EXCEL HELPERS ===
def get_or_create_sheet(wb, name, position="after_first", clear_method="clear_contents"):
    existing = {s.name: s for s in wb.sheets}
    if name in existing:
        sheet = existing[name]
        getattr(sheet, clear_method)()
        return sheet
    anchor = wb.sheets[0]
    if position == "before_first":
        return wb.sheets.add(name, before=anchor)
    return wb.sheets.add(name, after=anchor)


def write_dataframe(sheet, df, start_cell="A1"):
    sheet.range(start_cell).value = [df.columns.tolist()] + df.values.tolist()


# === CHART HELPER ===
def add_logo(ax, team, xy, zoom=0.03, xybox=None, xycoords="data",
             boxcoords="data", box_alignment=(0.5, 0.5), fallback=None):
    """Place a team logo at `xy` on `ax`; call `fallback(ax, team, xy)` if no logo image exists."""
    logo_path = os.path.join(LOGO_FOLDER, f"{team}.png")
    if not os.path.exists(logo_path):
        if fallback:
            fallback(ax, team, xy)
        return None
    img = plt.imread(logo_path)
    ab = AnnotationBbox(
        OffsetImage(img, zoom=zoom),
        xy,
        xybox=xybox if xybox is not None else xy,
        xycoords=xycoords,
        boxcoords=boxcoords,
        frameon=False,
        box_alignment=box_alignment,
    )
    ax.add_artist(ab)
    return ab


# === READ PICKS INTO DF ===
def load_picks(wb):
    weekly_sheets = [s for s in wb.sheets if s.name.startswith("Week")]
    all_picks = []
    for sheet in weekly_sheets:
        used_range = sheet.used_range
        headers = used_range.value[0]
        for row_idx, row in enumerate(used_range.value[1:], start=2):
            player_name = row[0]
            if not player_name:
                continue
            for col_idx, cell_value in enumerate(row[1:], start=1):
                if cell_value is None:
                    continue
                team, conf = parse_pick(cell_value)
                if not team:
                    continue
                cell = sheet.range((row_idx, col_idx + 1))
                all_picks.append({
                    "player": player_name,
                    "week": sheet.name,
                    "team": team,
                    "confidence": conf,
                    "correct": color_to_result(cell),
                    "matchup": headers[col_idx],
                })
    return pd.DataFrame(all_picks)


# === BUILD PLAYER->TEAM EFFECTS (POSITIVE/NEGATIVE CONFIDENCE) ===
def build_effects(df_picks):
    all_effects = []
    for _, row in df_picks.iterrows():
        if "@" not in row["matchup"]:
            continue
        away, home = split_matchup(row["matchup"])
        picked_team = row["team"]
        conf = row["confidence"]

        # Positive for picked team
        all_effects.append({
            "player": row["player"],
            "team": picked_team,
            "confidence": conf,
            "week": row["week"],
        })

        # Negative for opponent
        opponent = home if picked_team == away else away
        all_effects.append({
            "player": row["player"],
            "team": opponent,
            "confidence": -conf,
            "week": row["week"],
        })

    return pd.DataFrame(all_effects)


# === ANIMATED CUMULATIVE CONFIDENCE BAR CHART ===
def make_animation(df_effects):
    df = df_effects.copy()
    df["week_num"] = df["week"].str.extract(r"(\d+)").astype(int)

    weekly_team_conf = (
        df.groupby(["team", "week_num"], as_index=False)["confidence"]
        .sum()
        .sort_values(["team", "week_num"])
    )
    weekly_team_conf["cumulative_conf"] = weekly_team_conf.groupby("team")["confidence"].cumsum()

    # Fill bye weeks: every (team, week) combination must exist, forward-filling cumulative confidence
    teams = weekly_team_conf["team"].unique()
    weeks = sorted(weekly_team_conf["week_num"].unique())
    full_index = pd.MultiIndex.from_product([teams, weeks], names=["team", "week_num"])
    weekly_team_conf = (
        weekly_team_conf.set_index(["team", "week_num"])
        .reindex(full_index)
        .sort_index()
    )
    weekly_team_conf["confidence"] = weekly_team_conf["confidence"].fillna(0)
    weekly_team_conf["cumulative_conf"] = weekly_team_conf.groupby(level=0)["cumulative_conf"].ffill().fillna(0)
    weekly_team_conf = weekly_team_conf.reset_index()

    teams = weekly_team_conf["team"].unique().tolist()

    fig, ax = plt.subplots(figsize=(14, 6))
    max_conf = weekly_team_conf["cumulative_conf"].abs().max()
    ax.set_ylim(-1.3 * max_conf, 1.3 * max_conf)
    ax.set_xlim(-0.5, len(teams) - 0.5)
    ax.axhline(0, color="black", linewidth=1)
    ax.set_ylabel("Net Confidence")
    ax.set_title("Cumulative Team Confidence by Week")
    ax.set_xticks([])
    ax.set_xticklabels([])

    initial_week = weeks[0]
    week_data = weekly_team_conf[weekly_team_conf["week_num"] == initial_week]
    ordered_teams = week_data.sort_values("cumulative_conf")["team"].tolist()
    heights = [week_data.loc[week_data["team"] == t, "cumulative_conf"].iloc[0] for t in ordered_teams]

    bars = ax.bar(range(len(ordered_teams)), heights,
                  color=["red" if h < 0 else "green" for h in heights])

    logo_artists = {
        team: add_logo(
            ax, team, (i, heights[i]), zoom=0.03,
            xybox=(i, heights[i] + (0.1 * max_conf if heights[i] >= 0 else -0.1 * max_conf)),
        )
        for i, team in enumerate(ordered_teams)
    }

    week_text = ax.text(
        0.95, 0.95, f"Week {initial_week}",
        transform=ax.transAxes, ha="right", va="top",
        fontsize=16, color="blue", fontweight="bold",
    )

    total_frames = (len(weeks) - 1) * (FRAMES_PER_WEEK + PAUSE_FRAMES) + PAUSE_FRAMES

    def update(frame):
        if frame < PAUSE_FRAMES:
            progress = 1.0  # stay fixed at Week 1's end state
            week_a = week_b = weeks[0]
        else:
            adjusted_frame = frame - PAUSE_FRAMES
            segment_length = FRAMES_PER_WEEK + PAUSE_FRAMES
            week_idx = adjusted_frame // segment_length
            progress_in_segment = adjusted_frame % segment_length

            if week_idx >= len(weeks) - 1:
                week_idx = len(weeks) - 2
                progress_in_segment = segment_length - 1

            week_a = weeks[week_idx]
            week_b = weeks[week_idx + 1]
            # During the pause period, progress stays at 1 (end of the week)
            progress = 1.0 if progress_in_segment >= FRAMES_PER_WEEK else progress_in_segment / FRAMES_PER_WEEK

        data_a = weekly_team_conf[weekly_team_conf["week_num"] == week_a]
        data_b = weekly_team_conf[weekly_team_conf["week_num"] == week_b]

        ordered_a = data_a.sort_values("cumulative_conf")["team"].tolist()
        ordered_b = data_b.sort_values("cumulative_conf")["team"].tolist()

        team_positions = {}
        for team in teams:
            pos_a = ordered_a.index(team) if team in ordered_a else 0
            pos_b = ordered_b.index(team) if team in ordered_b else 0
            y_a = data_a.loc[data_a["team"] == team, "cumulative_conf"].iloc[0] if team in data_a["team"].values else 0
            y_b = data_b.loc[data_b["team"] == team, "cumulative_conf"].iloc[0] if team in data_b["team"].values else 0
            x = pos_a + (pos_b - pos_a) * progress
            y = y_a + (y_b - y_a) * progress
            team_positions[team] = (x, y)

        for bar, team in zip(bars, teams):
            x, y = team_positions[team]
            bar.set_height(y)
            bar.set_color("red" if y < 0 else "green")
            bar.set_x(x - 0.4)  # shift for bar width

            ab = logo_artists.get(team)
            if ab:
                ab.xy = (x, y)
                ab.xybox = (x, y + (0.15 * max_conf if y >= 0 else -0.15 * max_conf))

        week_display = weeks[0] if frame < PAUSE_FRAMES else (week_a if progress < 0.5 else week_b)
        week_text.set_text(f"Week {week_display}")

        return tuple(bars) + tuple(logo_artists.values()) + (week_text,)

    anim = FuncAnimation(fig, update, frames=total_frames, blit=True, repeat=False)
    anim.save(OUTPUT_GIF, writer=PillowWriter(fps=15))
    plt.close(fig)
    print("✅ Smooth animated cumulative bar chart saved as", OUTPUT_GIF)


# === PLAYER STATS ===
def compute_player_stats(df_picks):
    df = df_picks.copy()
    df["correct_confidence"] = df["confidence"].where(df["correct"] == True, 0)

    player_stats = df.groupby("player").agg(
        total_picks=("team", "count"),
        correct_picks=("correct", "sum"),
        total_confidence=("confidence", "sum"),
        correct_confidence=("correct_confidence", "sum"),
        avg_confidence=("confidence", "mean"),
    ).reset_index()

    player_stats["pick_accuracy"] = (player_stats["correct_picks"] / player_stats["total_picks"]).round(3)
    player_stats["confidence_accuracy"] = (player_stats["correct_confidence"] / player_stats["total_confidence"]).round(3)

    # Most/least confident team per player, across all weeks (positive/negative confidence)
    conf_by_player_team = df_picks.groupby(["player", "team"])["confidence"].sum()

    def most_least(player):
        team_conf = conf_by_player_team.loc[player]
        if team_conf.empty:
            return "", ""
        top, bottom = team_conf.idxmax(), team_conf.idxmin()
        return f"{top} ({team_conf[top]})", f"{bottom} ({team_conf[bottom]})"

    most_least_pairs = [most_least(p) for p in player_stats["player"]]
    player_stats["most_confident_pick"] = [m for m, _ in most_least_pairs]
    player_stats["least_confident_pick"] = [l for _, l in most_least_pairs]

    return player_stats


# === TEAM STATS WITH POSITIVE/NEGATIVE CONFIDENCE ===
def compute_team_stats(df_picks):
    team_stats = {}

    for matchup, group in df_picks.groupby("matchup"):
        if "@" not in matchup:
            continue
        away, home = split_matchup(matchup)

        winner_row = group.loc[group["correct"] == True]
        if not winner_row.empty:
            # Normal case: at least one correct pick
            winner_team = winner_row.iloc[0]["team"]
            loser_team = home if winner_team == away else away
        else:
            picked_teams = group["team"].unique()
            if len(picked_teams) == 1:
                # Everyone was wrong - assume the opposite of the picked team won
                loser_team = picked_teams[0]
                winner_team = home if loser_team == away else away
            else:
                # Mixed picks but all wrong (tie) - skip assigning a winner but still count confidence
                winner_team = None
                loser_team = None

        for t in [away, home]:
            team_stats.setdefault(t, {"wins": 0, "losses": 0, "confidence": 0})

        if winner_team and loser_team:
            team_stats[winner_team]["wins"] += 1
            team_stats[loser_team]["losses"] += 1

        for _, row in group.iterrows():
            pick_team = row["team"]
            conf = row["confidence"]
            opponent = home if pick_team == away else away
            team_stats[pick_team]["confidence"] += conf
            team_stats[opponent]["confidence"] -= conf

    df_teams = pd.DataFrame.from_dict(team_stats, orient="index").reset_index().rename(columns={"index": "Team"})
    df_teams["Win %"] = (df_teams["wins"] / (df_teams["wins"] + df_teams["losses"])).round(3)
    return df_teams


# === LOGO SCATTER PLOT: TEAM CONFIDENCE VS WIN % ===
def make_scatter_chart(df_teams):
    fig, ax = plt.subplots(figsize=(14, 8))
    ax.set_xlabel("Net Confidence")
    ax.set_ylabel("Win Percentage")
    ax.set_title("Team Confidence vs Win %")

    for _, row in df_teams.iterrows():
        add_logo(
            ax, row["Team"], (row["confidence"], row["Win %"]), zoom=0.04,
            fallback=lambda ax, team, xy: ax.scatter(xy[0], xy[1], label=team),
        )

    x_vals = df_teams["confidence"]
    max_abs_conf = max(abs(x_vals.min()), abs(x_vals.max()))
    ax.set_xlim(-max_abs_conf * 1.05, max_abs_conf * 1.05)
    ax.set_ylim(0, 1.05)

    ax.axvline(0, color="gray", linestyle="--", linewidth=1)
    ax.axhline(0.5, color="gray", linestyle="--", linewidth=1)

    fig.savefig(CHART_SCATTER_FILE, dpi=300, bbox_inches="tight")
    plt.close(fig)


# === WEEKLY RANKINGS OVER TIME ===
def make_rankings_chart(df_picks):
    df = df_picks.copy()
    df["week_num"] = df["week"].str.extract(r"(\d+)").astype(int)

    weekly_scores = (
        df[df["correct"] == True]
        .groupby(["player", "week_num"])["confidence"]
        .sum()
        .reset_index()
    )

    # Full grid so missing weeks get 0
    players = weekly_scores["player"].unique()
    weeks = sorted(df["week_num"].unique())
    full_index = pd.MultiIndex.from_product([players, weeks], names=["player", "week_num"])
    weekly_scores = weekly_scores.set_index(["player", "week_num"]).reindex(full_index, fill_value=0).reset_index()

    weekly_scores["cumulative"] = weekly_scores.groupby("player")["confidence"].cumsum()
    weekly_scores["rank"] = weekly_scores.groupby("week_num")["cumulative"].rank(ascending=False, method="min")

    final_ranks = weekly_scores.loc[weekly_scores["week_num"] == weekly_scores["week_num"].max()]
    top5_players = final_ranks.sort_values("rank").head(5)["player"].tolist()

    weekly_ranks_top = weekly_scores[weekly_scores["player"].isin(top5_players)]
    pivot_ranks = weekly_ranks_top.pivot(index="week_num", columns="player", values="rank")[top5_players]

    fig, ax = plt.subplots(figsize=(12, 6.5))

    last_week = weeks[-1]
    for i, player in enumerate(top5_players):
        color = LINE_CHART_PALETTE[i % len(LINE_CHART_PALETTE)]
        ax.plot(
            pivot_ranks.index, pivot_ranks[player],
            color=color, linewidth=2.5, zorder=3,
            marker="o", markersize=7, markeredgecolor="white", markeredgewidth=1.2,
            label=player,
        )
        ax.annotate(
            player, (last_week, pivot_ranks[player].iloc[-1]),
            xytext=(8, 0), textcoords="offset points",
            va="center", ha="left", fontsize=9, color=INK_SECONDARY,
        )

    # Zoom the axis to the rank range this top-5 subset actually occupies, not the full league
    min_rank = pivot_ranks.min().min()
    max_rank = pivot_ranks.max().max()
    ax.set_ylim(max_rank + 1, min_rank - 1)  # inverted: rank 1 at the top
    ax.set_yticks(range(int(min_rank), int(max_rank) + 1))

    ax.set_title("Top 5 Player Rankings Over Time")
    ax.set_xlabel("Week")
    ax.set_ylabel("Rank (1 = 1st place)")
    ax.grid(color=GRIDLINE, linewidth=0.8)
    for spine in ["top", "right"]:
        ax.spines[spine].set_visible(False)
    ax.set_xticks(weeks)
    ax.set_xticklabels([f"{w}" for w in weeks])
    ax.set_xlim(weeks[0] - 0.5, last_week + 3.2)  # room for the end-of-line name labels

    ax.legend(title="Player", bbox_to_anchor=(1.06, 0.5), loc="center left", fontsize=9, frameon=False)

    fig.savefig(CHART_RANK_FILE, dpi=300, bbox_inches="tight")
    plt.close(fig)


# === BAR CHART: TEAM CONFIDENCE (NEG LEFT, POS RIGHT) ===
def make_bar_chart(df_teams):
    df_bar = df_teams.sort_values("confidence", ascending=True)  # negatives on left, positives on right

    fig, ax = plt.subplots(figsize=(14, 6))
    ax.bar(df_bar["Team"], df_bar["confidence"],
           color=["red" if v < 0 else "green" for v in df_bar["confidence"]])

    ax.axhline(0, color="black", linewidth=1)
    ax.set_ylabel("Net Confidence")
    ax.set_title("Net Confidence Placed on Teams (Negative = Faded, Positive = Trusted)")
    ax.set_xticks(range(len(df_bar["Team"])))
    ax.set_xticklabels([])  # replaced with logos below

    for idx, team in enumerate(df_bar["Team"]):
        y_val = df_bar["confidence"].iloc[idx]
        if y_val >= 0:
            xybox, box_alignment = (0, 12), (0.5, 0)  # just above positive bar
        else:
            xybox, box_alignment = (0, -12), (0.5, 1)  # just below negative bar

        add_logo(
            ax, team, (idx, y_val), zoom=0.03,
            xybox=xybox, boxcoords="offset points", box_alignment=box_alignment,
            fallback=lambda ax, team, xy: ax.text(xy[0], 0, team, rotation=90, ha="center", va="bottom", fontsize=8),
        )

    y_max = max(abs(df_bar["confidence"].max()), abs(df_bar["confidence"].min()))
    ax.set_ylim(-y_max * 1.3, y_max * 1.3)

    fig.tight_layout()
    fig.savefig(CHART_BAR_FILE, dpi=300, bbox_inches="tight")
    plt.close(fig)


# === CONFIDENCE CALIBRATION: DO HIGH-CONFIDENCE PICKS ACTUALLY WIN MORE? ===
def make_calibration_chart(df_picks):
    df = df_picks.copy()
    week_max_conf = df.groupby("week")["confidence"].transform("max")
    df["norm_confidence"] = df["confidence"] / week_max_conf
    df["tier"] = df.groupby("week")["norm_confidence"].transform(
        lambda s: pd.qcut(s, 3, labels=["Low", "Mid", "High"], duplicates="drop")
    )

    tier_winrate = df.groupby(["player", "tier"], observed=True)["correct"].mean().unstack()
    calibration = (tier_winrate["High"] - tier_winrate["Low"]).rename("calibration_score").reset_index()
    calibration = calibration.sort_values("calibration_score", ascending=True)

    fig, ax = plt.subplots(figsize=(10, max(6, 0.32 * len(calibration))))

    colors = [DIVERGING_BLUE if v >= 0 else DIVERGING_RED for v in calibration["calibration_score"]]
    bars = ax.barh(calibration["player"], calibration["calibration_score"], color=colors, height=0.65, zorder=3)

    ax.axvline(0, color=BASELINE, linewidth=1, zorder=2)
    ax.set_xlabel("Calibration Score  (win % on highest-confidence picks minus win % on lowest-confidence picks)")
    ax.set_title("Confidence Calibration — Do High-Confidence Picks Actually Win More?")
    ax.grid(axis="x", alpha=0.3, color=GRIDLINE, zorder=0)
    for spine in ["top", "right", "left"]:
        ax.spines[spine].set_visible(False)
    ax.tick_params(axis="y", labelsize=8)

    for bar, val in zip(bars, calibration["calibration_score"]):
        x = bar.get_width()
        ha = "left" if x >= 0 else "right"
        offset = 0.005 if x >= 0 else -0.005
        ax.text(x + offset, bar.get_y() + bar.get_height() / 2, f"{val:+.0%}",
                va="center", ha=ha, fontsize=7, color=INK_SECONDARY)

    fig.text(0.5, 0.005,
              "Tiers = bottom/middle/top third of each week's confidence values, per player.",
              ha="center", fontsize=8, color=INK_MUTED)

    fig.tight_layout(rect=[0, 0.02, 1, 1])
    fig.savefig(CHART_CALIBRATION_FILE, dpi=300, bbox_inches="tight")
    plt.close(fig)


# === TEAM LOYALTY HEATMAP: AVERAGE CONFIDENCE BY PLAYER x TEAM ===
def make_loyalty_heatmap(df_effects):
    pivot = pd.pivot_table(df_effects, index="player", columns="team", values="confidence", aggfunc="mean", fill_value=0)
    players = pivot.index.tolist()
    teams = pivot.columns.tolist()
    data = pivot.values

    max_abs = max(abs(data.min()), abs(data.max()))
    norm = TwoSlopeNorm(vmin=-max_abs, vcenter=0, vmax=max_abs)
    cmap = LinearSegmentedColormap.from_list("blue_red_diverging", [DIVERGING_RED, DIVERGING_NEUTRAL, DIVERGING_BLUE])

    fig, ax = plt.subplots(figsize=(max(10, 0.42 * len(teams)), max(8, 0.34 * len(players))))
    im = ax.imshow(data, cmap=cmap, norm=norm, aspect="auto")

    ax.set_yticks(range(len(players)))
    ax.set_yticklabels(players, fontsize=8)
    ax.set_xticks([])
    for spine in ax.spines.values():
        spine.set_visible(False)

    # Team logos below the heatmap, in place of x tick labels
    for col_idx, team in enumerate(teams):
        add_logo(
            ax, team, (col_idx, len(players) - 0.5), zoom=0.018,
            xybox=(col_idx, len(players) + 1.1),
            fallback=lambda ax, team, xy: ax.text(xy[0], xy[1], team, rotation=90, ha="center", va="top", fontsize=6),
        )

    ax.set_ylim(len(players) + 2, -0.5)

    cbar = fig.colorbar(im, ax=ax, fraction=0.025, pad=0.02)
    cbar.set_label("Avg. Confidence  (+ trusted  /  - faded)", color=INK_SECONDARY, fontsize=9)

    ax.set_title("Team Loyalty — Average Confidence by Player", fontsize=14, pad=12)
    fig.tight_layout()
    fig.savefig(CHART_LOYALTY_HEATMAP_FILE, dpi=300, bbox_inches="tight")
    plt.close(fig)


# === PLAYER VS TEAM AVERAGE CONFIDENCE PIVOT (INCLUDING NEGATIVE CONFIDENCE) ===
def build_player_team_pivot(df_effects):
    pivot = pd.pivot_table(
        df_effects,
        index="player",
        columns="team",
        values="confidence",
        aggfunc="mean",
        fill_value=0,
    ).round(1)

    summary_rows = pd.DataFrame({
        "player": ["Average", "Max", "Min"],
        **{team: [pivot[team].mean().round(1), pivot[team].max().round(1), pivot[team].min().round(1)]
           for team in pivot.columns}
    })

    pivot_reset = pivot.reset_index()
    return pd.concat([pivot_reset, summary_rows], ignore_index=True)


def main():
    wb = xw.Book(WORKBOOK_FILE)

    df_picks = load_picks(wb)
    df_effects = build_effects(df_picks)

    if not SKIP_ANIMATION:
        make_animation(df_effects)

    player_stats = compute_player_stats(df_picks)
    league_sheet = get_or_create_sheet(wb, "League Stats", position="before_first")
    write_dataframe(league_sheet, player_stats)

    df_teams = compute_team_stats(df_picks)
    team_sheet = get_or_create_sheet(wb, "Team Stats", position="after_first")
    write_dataframe(team_sheet, df_teams)

    make_scatter_chart(df_teams)
    make_rankings_chart(df_picks)
    make_bar_chart(df_teams)
    make_calibration_chart(df_picks)
    make_loyalty_heatmap(df_effects)

    pivot_with_summary = build_player_team_pivot(df_effects)
    ptc_sheet = get_or_create_sheet(wb, "PlayerTeamConfidence", position="after_first", clear_method="clear")
    write_dataframe(ptc_sheet, pivot_with_summary)

    wb.save()
    wb.close()
    print("✅ League Stats and Team Stats updated with positive/negative confidence and logo scatter plot.")


if __name__ == "__main__":
    main()
