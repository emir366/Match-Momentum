# Match Momentum Indicator

![Match Momentum Graph](momentum.png)

The Match Momentum Indicator provides a data-driven visualization of football match flow. Unlike traditional metrics like possession—which can often misrepresent match dominance due to passive or "sterile" ball retention—this tool focuses entirely on attacking threat and concrete chances created. 

By evaluating expected goals (xG), expected goals on target (xGOT), shot location, shot outcomes, and the temporal decay of attacking pressure, the indicator produces a momentum graph that authentically reflects the ebb and flow of offensive dominance throughout a match.

## How it Works

The script reads match shot-event data from an Excel file and computes minute-by-minute momentum using an exponential decay model. Each shot generates an "impulse" based on:
- **Base xG value**
- **Zone modifiers** (e.g., higher weight for shots inside the six-yard box)
- **Post-shot quality** (xGOT bonus)
- **Shot outcome** (e.g., goals, saves, blocks, hitting the post)

These impulses degrade over time, capturing the lingering effect of sustained attacking pressure rather than just isolated events.

## Usage

```bash
python match_momentum.py match_data.xlsx --lambda 0.15 --smooth 3
```

### Key Options

- `--lambda` (`-l`): Controls the exponential time decay of attacking momentum (default: `0.15`). A higher value means momentum dissipates more quickly after a shot.
- `--smooth` (`-s`): Sets the rolling average window size for smoothing the momentum curve. 
  - **Note on Smoothing**: By default, the script applies a smoothing window (e.g., 3 minutes) for a cleaner, more readable visual flow. Because it is a rolling average, this introduces a slight visual delay (~1 minute) for the momentum peaks. If you prefer the absolute peaks of the momentum spikes to align perfectly with the exact minute a goal is scored, you can disable smoothing by setting `--smooth 1`.
- `--no-normalize`: Disables the default normalization, which otherwise scales the momentum to a `[-1, +1]` range.
- `--output` (`-o`): Specify the output path for the generated PNG (default: `momentum.png`).
