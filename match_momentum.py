"""
Match Momentum Graph Generator
===============================
Reads match shot-event data from an Excel file and produces
a momentum graph (filled area chart) visualizing the ebb and flow
of the match based on xG, xGOT, shot zone, outcome, and temporal decay.

Usage:
    python match_momentum.py sample_match.xlsx [--lambda 0.15] [--smooth 3] [--no-normalize]
"""

from __future__ import annotations

import argparse
import math
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Optional

import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
import matplotlib.ticker as ticker
import numpy as np
import openpyxl

# ---------------------------------------------------------------------------
# Data structures
# ---------------------------------------------------------------------------

@dataclass
class ShotEvent:
    """A single shot event from the match."""
    minute: float           # Parsed numeric minute (e.g., 90+4 → 94)
    minute_raw: str         # Original string from Excel (e.g., "90+4")
    team: str               # Shooting team name
    player: str             # Shooter name 
    xG: float               # Expected Goals value
    xGOT: Optional[float]   # Expected Goals on Target (None if unavailable)
    shot_zone: str          # Zone in English
    outcome: str            # Shot outcome in English
    is_big_chance: bool     # Whether flagged as "Big Chance"
    is_home: bool           # True if shooting team is the home team


@dataclass
class MatchInfo:
    """Match-level metadata."""
    home_team: str
    away_team: str
    home_formation: str
    away_formation: str
    home_xG: float
    away_xG: float
    home_goals: int
    away_goals: int


@dataclass
class GoalEvent:
    """Extracted goal info for annotation."""
    minute: float
    minute_raw: str
    player: str
    team: str
    is_home: bool


# ---------------------------------------------------------------------------
# Weighting constants
# ---------------------------------------------------------------------------

# Zone multipliers applied to base xG
ZONE_MULTIPLIERS = {
    "Six-Yard Box": 1.3,
    "Inside Box": 1.0,
    "Outside Box": 0.8,
    "Long Range": 0.6,
}

# xGOT bonus coefficient (applied as: + coeff * xGOT)
XGOT_COEFFICIENT = 0.5

# Big chance flat bonus
BIG_CHANCE_BONUS = 0.3

# Outcome flat bonuses (additive, on top of the multiplicative xG score)
OUTCOME_BONUSES = {
    "Goal": 1.0,
    "Saved": 0.15,
    "Hit Post": 0.2,
    "Cleared Off Line": 0.2,
    "Blocked": 0.05,
    # All others (missed, off-target variants) → 0
}


# ---------------------------------------------------------------------------
# Parsing helpers
# ---------------------------------------------------------------------------

def parse_minute(raw: object) -> tuple[float, str]:
    """
    Parse a minute value from Excel into (numeric_minute, raw_string).
    Handles integers, floats, and strings like '90+4'.
    """
    if isinstance(raw, (int, float)):
        return float(raw), str(int(raw))

    raw_str = str(raw).strip()
    match = re.match(r"(\d+)\+(\d+)", raw_str)
    if match:
        base, added = int(match.group(1)), int(match.group(2))
        return float(base + added), raw_str

    # Fallback: try converting directly
    return float(raw_str), raw_str


def safe_float(val: object) -> Optional[float]:
    """Convert a cell value to float, returning None for '-' or empty."""
    if val is None or val == "-" or val == "":
        return None
    try:
        return float(val)
    except (ValueError, TypeError):
        return None

# ---------------------------------------------------------------------------
# Excel parsing
# ---------------------------------------------------------------------------

def parse_excel(filepath: str | Path) -> tuple[MatchInfo, list[ShotEvent]]:
    """
    Read the Excel file and return match info + list of shot events.
    Column mapping is based on the reverse-engineered schema from the plan.
    """
    wb = openpyxl.load_workbook(filepath)
    ws = wb.active
    rows = list(ws.iter_rows(min_row=2, max_row=ws.max_row, values_only=True))

    if not rows:
        raise ValueError("Excel file is empty")

    # Extract match-level info from the first row
    first = rows[0]
    match_info = MatchInfo(
        home_team=str(first[3]).strip(),
        away_team=str(first[11]).strip(),
        home_formation=str(first[2]).strip() if first[2] else "",
        away_formation=str(first[10]).strip() if first[10] else "",
        home_xG=float(first[4]) if first[4] else 0.0,
        away_xG=float(first[8]) if first[8] else 0.0,
        home_goals=int(first[6]) if first[6] else 0,
        away_goals=int(first[7]) if first[7] else 0,
    )

    events: list[ShotEvent] = []
    for row in rows:
        raw_minute = row[13]
        if raw_minute is None:
            continue

        minute_num, minute_raw = parse_minute(raw_minute)
        team = str(row[14]).strip()
        is_home = (team == match_info.home_team)

        event = ShotEvent(
            minute=minute_num,
            minute_raw=minute_raw,
            team=team,
            player=str(row[16]).strip() if row[16] else "Unknown",
            xG=float(row[22]) if row[22] else 0.0,
            xGOT=safe_float(row[23]),
            shot_zone=str(row[19]).strip() if row[19] else "",
            outcome=str(row[25]).strip() if row[25] else "",
            is_big_chance=(str(row[24]).strip() == "Big Chance" if row[24] else False),
            is_home=is_home,
        )
        events.append(event)

    # Sort by minute for chronological processing
    events.sort(key=lambda e: e.minute)
    return match_info, events


# ---------------------------------------------------------------------------
# Momentum engine
# ---------------------------------------------------------------------------

def calculate_impulse(event: ShotEvent) -> float:
    """
    Calculate the raw impulse score for a single shot event.

    impulse = base_xG × zone_multiplier × (1 + xGOT_bonus) × (1 + big_chance_bonus) + outcome_bonus
    """
    # Base xG
    base = event.xG

    # Zone multiplier
    zone_mult = ZONE_MULTIPLIERS.get(event.shot_zone, 1.0)

    # xGOT bonus: adds 0.5 × xGOT if available
    xgot_bonus = XGOT_COEFFICIENT * event.xGOT if event.xGOT is not None else 0.0

    # Big chance bonus
    bc_bonus = BIG_CHANCE_BONUS if event.is_big_chance else 0.0

    # Outcome bonus
    outcome_bonus = OUTCOME_BONUSES.get(event.outcome, 0.0)

    # Calculate impulse
    impulse = base * zone_mult * (1 + xgot_bonus) * (1 + bc_bonus) + outcome_bonus

    return impulse


def compute_momentum(
    events: list[ShotEvent],
    decay_lambda: float = 0.15,
) -> tuple[np.ndarray, np.ndarray]:
    """
    Compute minute-by-minute momentum using exponential decay.

    Returns (minutes_array, momentum_array) where positive = home dominance.
    """
    # Determine the last minute of the match
    if events:
        last_minute = max(e.minute for e in events)
    else:
        last_minute = 90
    max_minute = int(max(last_minute, 90)) + 1

    minutes = np.arange(1, max_minute + 1, dtype=float)
    momentum = np.zeros_like(minutes)

    # Pre-compute impulses
    impulses = [(e, calculate_impulse(e)) for e in events]

    for idx, t in enumerate(minutes):
        home_total = 0.0
        away_total = 0.0
        for event, impulse in impulses:
            if event.minute > t:
                continue  # Future event, skip
            dt = t - event.minute
            weight = math.exp(-decay_lambda * dt)
            contribution = impulse * weight
            if event.is_home:
                home_total += contribution
            else:
                away_total += contribution
        momentum[idx] = home_total - away_total

    return minutes, momentum


def smooth_momentum(
    momentum: np.ndarray,
    window: int = 3,
) -> np.ndarray:
    """Apply a simple rolling average to smooth the momentum curve."""
    if window <= 1:
        return momentum.copy()
    kernel = np.ones(window) / window
    smoothed = np.convolve(momentum, kernel, mode="same")
    return smoothed


def normalize_momentum(momentum: np.ndarray) -> np.ndarray:
    """Normalize momentum to [-1, +1] range."""
    abs_max = np.max(np.abs(momentum))
    if abs_max == 0:
        return momentum.copy()
    return momentum / abs_max


# ---------------------------------------------------------------------------
# Goal extraction
# ---------------------------------------------------------------------------

def extract_goals(events: list[ShotEvent]) -> list[GoalEvent]:
    """Extract goal events for annotation."""
    goals = []
    for e in events:
        if e.outcome == "Goal":
            goals.append(GoalEvent(
                minute=e.minute,
                minute_raw=e.minute_raw,
                player=e.player,
                team=e.team,
                is_home=e.is_home,
            ))
    return goals


# ---------------------------------------------------------------------------
# Visualization
# ---------------------------------------------------------------------------

def plot_momentum(
    minutes: np.ndarray,
    momentum: np.ndarray,
    match_info: MatchInfo,
    goals: list[GoalEvent],
    output_path: str | Path = "momentum.png",
) -> None:
    """
    Plot the momentum graph as a filled area chart.
    """
    # -- Color palette --
    HOME_COLOR = "#E63946"       # Deep red for Forest
    AWAY_COLOR = "#457B9D"       # Steel blue for Man Utd
    BG_COLOR = "#0D1117"         # Dark background
    GRID_COLOR = "#21262D"
    TEXT_COLOR = "#E6EDF3"
    SUBTITLE_COLOR = "#8B949E"

    fig, ax = plt.subplots(figsize=(14, 7), facecolor=BG_COLOR)
    ax.set_facecolor(BG_COLOR)

    # -- Filled areas --
    positive = np.where(momentum >= 0, momentum, 0)
    negative = np.where(momentum < 0, momentum, 0)

    ax.fill_between(minutes, positive, 0,
                     color=HOME_COLOR, alpha=0.55, linewidth=0)
    ax.fill_between(minutes, negative, 0,
                     color=AWAY_COLOR, alpha=0.55, linewidth=0)

    # Main line 
    ax.plot(minutes, momentum, color="#FFFFFF", linewidth=1.2, alpha=0.85)

    # Zero line 
    ax.axhline(0, color=GRID_COLOR, linewidth=1.5, zorder=1)

    # Half-time line 
    ax.axvline(45, color=SUBTITLE_COLOR, linewidth=1, linestyle="--", alpha=0.5)
    ax.text(45, ax.get_ylim()[1] * 0.92 if ax.get_ylim()[1] != 0 else 0.9,
            "HT", ha="center", va="top", fontsize=8,
            color=SUBTITLE_COLOR, fontweight="bold")

    # Separate home and away goals for stacking
    home_goals = [g for g in goals if g.is_home]
    away_goals = [g for g in goals if not g.is_home]

    def get_stacking_index(goal_list: list[GoalEvent], idx: int, threshold: float = 5.0) -> int:
        """Count how many preceding goals in the list are within `threshold` minutes."""
        count = 0
        for j in range(idx):
            if abs(goal_list[idx].minute - goal_list[j].minute) < threshold:
                count += 1
        return count

    for goal_list in [home_goals, away_goals]:
        for i, goal in enumerate(goal_list):
            color = HOME_COLOR if goal.is_home else AWAY_COLOR

            # Thin vertical line at goal minute
            ax.axvline(goal.minute, color=color, linewidth=1.2,
                       linestyle="-", alpha=0.35)

            # Get momentum value at goal minute for dot placement
            minute_idx = int(goal.minute) - 1
            if 0 <= minute_idx < len(momentum):
                m_val = momentum[minute_idx]
                ax.plot(goal.minute, m_val, "o",
                        color=color, markersize=6, zorder=5,
                        markeredgecolor="#FFFFFF", markeredgewidth=1.2)
            else:
                m_val = 0

            # Label offset: stack vertically for close goals, use points (not data coords)
            stack_idx = get_stacking_index(goal_list, i)
            base_y_offset = 28 if goal.is_home else -28
            y_offset = base_y_offset + (stack_idx * 22 * (1 if goal.is_home else -1))

            label = f"{goal.player} {goal.minute_raw}'"
            ax.annotate(
                label,
                xy=(goal.minute, m_val),
                xytext=(0, y_offset),
                textcoords="offset points",
                fontsize=7.5, color=color, fontweight="bold",
                ha="center",
                va="bottom" if goal.is_home else "top",
                bbox=dict(boxstyle="round,pad=0.25", facecolor=BG_COLOR,
                          edgecolor=color, alpha=0.85, linewidth=0.6),
                arrowprops=dict(arrowstyle="-|>", color=color, alpha=0.5,
                                lw=0.8, connectionstyle="arc3,rad=0.1"),
                zorder=6,
            )

    # Axis styling 
    ax.set_xlim(0, minutes[-1] + 1)
    ax.set_xlabel("Minute", fontsize=10, color=SUBTITLE_COLOR, labelpad=8)
    ax.set_ylabel("← {} | {} →".format(match_info.away_team, match_info.home_team),
                   fontsize=10, color=SUBTITLE_COLOR, labelpad=8)

    # X-axis ticks every 15 minutes
    x_ticks = list(range(0, int(minutes[-1]) + 1, 15))
    if int(minutes[-1]) not in x_ticks:
        x_ticks.append(int(minutes[-1]))
    ax.set_xticks(x_ticks)
    ax.tick_params(axis="both", colors=SUBTITLE_COLOR, labelsize=9)

    # Remove y-axis tick labels (momentum values are relative, not meaningful in absolute terms)
    ax.set_yticklabels([])
    ax.yaxis.set_major_locator(ticker.NullLocator())

    # Grid
    ax.grid(axis="x", color=GRID_COLOR, linewidth=0.5, alpha=0.5)

    # Spines
    for spine in ax.spines.values():
        spine.set_color(GRID_COLOR)
        spine.set_linewidth(0.5)

    # Title / header 
    score_str = f"{match_info.home_goals} - {match_info.away_goals}"
    title = f"{match_info.home_team}  {score_str}  {match_info.away_team}"
    subtitle_parts = []
    if match_info.home_formation:
        subtitle_parts.append(match_info.home_formation)
    subtitle_parts.append(f"xG: {match_info.home_xG:.2f} - {match_info.away_xG:.2f}")
    if match_info.away_formation:
        subtitle_parts.append(match_info.away_formation)
    subtitle = "  |  ".join(subtitle_parts)

    fig.suptitle(title, fontsize=16, fontweight="bold", color=TEXT_COLOR, y=0.96)
    fig.text(0.5, 0.92, subtitle, ha="center", va="top", fontsize=10, color=SUBTITLE_COLOR)

    # Legend 
    home_patch = mpatches.Patch(color=HOME_COLOR, alpha=0.6, label=match_info.home_team)
    away_patch = mpatches.Patch(color=AWAY_COLOR, alpha=0.6, label=match_info.away_team)
    ax.legend(handles=[home_patch, away_patch], loc="upper right",
              fontsize=8, facecolor=BG_COLOR, edgecolor=GRID_COLOR,
              labelcolor=TEXT_COLOR, framealpha=0.8)

    # Layout and save 
    plt.tight_layout(rect=[0, 0.02, 1, 0.90])

    output_path = Path(output_path)
    fig.savefig(output_path, dpi=200, facecolor=BG_COLOR,
                edgecolor="none", bbox_inches="tight", pad_inches=0.3)
    plt.close(fig)
    print(f"Momentum graph saved to: {output_path.resolve()}")


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description="Generate a match momentum graph from shot event data."
    )
    parser.add_argument(
        "filepath",
        type=str,
        help="Path to the Excel file containing shot events.",
    )
    parser.add_argument(
        "--lambda", "-l",
        dest="decay_lambda",
        type=float,
        default=0.15,
        help="Decay constant λ for exponential time decay (default: 0.15).",
    )
    parser.add_argument(
        "--smooth", "-s",
        type=int,
        default=3,
        help="Rolling average window size for smoothing (default: 3, set 1 to disable).",
    )
    parser.add_argument(
        "--no-normalize",
        action="store_true",
        help="Disable normalization to [-1, +1] range.",
    )
    parser.add_argument(
        "--output", "-o",
        type=str,
        default="momentum.png",
        help="Output file path for the graph (default: momentum.png).",
    )
    args = parser.parse_args()

    # 1. Parse the Excel file
    print(f"Reading: {args.filepath}")
    match_info, events = parse_excel(args.filepath)
    print(f"   Found {len(events)} shot events for "
          f"{match_info.home_team} vs {match_info.away_team}")

    # 2. Print impulse breakdown for transparency
    print(f"\n{'Min':>5}  {'Team':<10} {'Player':<16} {'xG':>5} {'xGOT':>5} "
          f"{'Zone':<16} {'Outcome':<20} {'Impulse':>8}")
    print("─" * 95)
    for e in events:
        imp = calculate_impulse(e)
        xgot_str = f"{e.xGOT:.2f}" if e.xGOT is not None else "  -  "
        print(f"{e.minute_raw:>5}  {e.team:<10} {e.player:<16} {e.xG:>5.2f} {xgot_str:>5} "
              f"{e.shot_zone:<16} {e.outcome:<20} {imp:>8.3f}")

    # 3. Compute momentum
    print(f"\nComputing momentum (λ={args.decay_lambda}, smooth={args.smooth})...")
    minutes, momentum = compute_momentum(events, decay_lambda=args.decay_lambda)

    # 4. Smooth
    if args.smooth > 1:
        momentum = smooth_momentum(momentum, window=args.smooth)

    # 5. Normalize
    if not args.no_normalize:
        momentum = normalize_momentum(momentum)

    # 6. Extract goals for annotation
    goals = extract_goals(events)

    # 7. Plot
    plot_momentum(minutes, momentum, match_info, goals, output_path=args.output)


if __name__ == "__main__":
    main()
