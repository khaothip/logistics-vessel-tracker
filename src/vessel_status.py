"""Vessel-arrival timeline designed for Python in Excel.

Expected Excel range G1:I1000: Date | Commodity | Plot flag.
The plot flag is separate from the raw commodity quantity: values greater than zero
cause a ship icon to be drawn, while zero suppresses the icon.
The chart uses the transformed worksheet table rather than confidential raw data.

Inside Python in Excel the data comes from xl(). Outside Excel the script falls back
to data/sample_calendar.csv so the chart can be reproduced with a standard Python
interpreter: python src/vessel_status.py
"""

from pathlib import Path

import matplotlib.dates as mdates
import matplotlib.patches as patches
import matplotlib.pyplot as plt
import pandas as pd
from matplotlib.transforms import blended_transform_factory

SOURCE_RANGE = "G1:I1000"
SHIP_COLOR = "#4472C4"
ACCENT_COLOR = "#C00000"
GRID_COLOR = "#D9D9D9"
SAMPLE_CSV = "data/sample_calendar.csv"
SAMPLE_TODAY = "2026-09-08"  # fixed date so the sample chart is reproducible


def prepare_data(raw: pd.DataFrame) -> pd.DataFrame:
    """Clean and validate the worksheet table."""
    data = raw.copy()
    data.columns = ["Date", "Commodity", "Plot Flag"]
    data["Date"] = (
        data["Date"].astype(str)
        .str.replace(r"\s*TODAY\s*$", "", regex=True)
    )
    # The TODAY row arrives as text (e.g. "08-Sep-2026 TODAY") while other rows are
    # real dates, so the column holds mixed formats. format="mixed" parses each
    # value on its own; without it pandas infers one format from the first row and
    # silently drops the TODAY row as NaT.
    data["Date"] = pd.to_datetime(
        data["Date"], errors="coerce", format="mixed"
    )
    data["Plot Flag"] = pd.to_numeric(data["Plot Flag"], errors="coerce").fillna(0)
    return data.dropna(subset=["Date"]).sort_values("Date")


def draw_ship(ax, date_value, y, x_size_days=0.7, y_size=0.18):
    """Draw a ship icon at a Matplotlib date coordinate."""
    x = mdates.date2num(date_value)
    hull = patches.Polygon(
        [
            (x - x_size_days, y),
            (x + x_size_days, y),
            (x + x_size_days * 0.7, y - y_size * 0.4),
            (x - x_size_days * 0.7, y - y_size * 0.4),
        ],
        closed=True,
        facecolor=SHIP_COLOR,
        edgecolor="black",
        linewidth=0.8,
        zorder=4,
    )
    ax.add_patch(hull)
    ax.plot([x, x], [y, y + y_size * 1.1], color="black", linewidth=1.2, zorder=4)
    flag = patches.Polygon(
        [
            (x, y + y_size * 1.1),
            (x + x_size_days * 0.9, y + y_size * 0.8),
            (x, y + y_size * 0.5),
        ],
        closed=True,
        facecolor=ACCENT_COLOR,
        zorder=4,
    )
    ax.add_patch(flag)


def build_vessel_chart(data: pd.DataFrame, today=None):
    """Return a vessel-status Matplotlib figure."""
    if data.empty:
        raise ValueError("No valid dates were found in the source range.")

    today = pd.Timestamp.today().normalize() if today is None else pd.Timestamp(today).normalize()
    ship_points = data.loc[data["Plot Flag"] > 0]
    full_range = pd.date_range(data["Date"].min(), data["Date"].max(), freq="D")
    fig, ax = plt.subplots(figsize=(13, 4.5))
    water_level = 0.75

    # Pad one day on each side so a ship on the first or last date is not clipped.
    x_min = mdates.date2num(full_range.min()) - 1
    x_max = mdates.date2num(full_range.max()) + 1
    ax.set_xlim(x_min, x_max)
    ax.set_ylim(-0.55, 1.05)

    for day in full_range:
        ax.axvline(mdates.date2num(day), color=GRID_COLOR, linewidth=0.6, zorder=1)

    for _, row in ship_points.iterrows():
        draw_ship(ax, row["Date"], water_level)
        ax.annotate(
            str(row["Commodity"]),
            xy=(mdates.date2num(row["Date"]), water_level),
            xytext=(0, -22),
            textcoords="offset points",
            rotation=45,
            ha="right",
            va="top",
            fontsize=7,
            zorder=4,
            # White background keeps labels readable where they cross the TODAY line.
            bbox=dict(facecolor="white", edgecolor="none", alpha=0.85, pad=1),
        )

    today_num = mdates.date2num(today)
    ax.axvline(today_num, color=ACCENT_COLOR, linestyle="--", linewidth=1.2, zorder=3)
    # Footer labels follow the TODAY line: x is in data (date) units, y in axes units.
    # The calendar can extend further into the past, so TODAY is not always centred.
    footer_y = -0.08
    footer = blended_transform_factory(ax.transData, ax.transAxes)
    gray_style = dict(transform=footer, ha="center", va="top",
                      fontsize=9, fontstyle="italic", color="gray")
    if x_min < today_num < x_max:
        ax.text((x_min + today_num) / 2, footer_y,
                "ARRIVED + DOING CUSTOMS CLEARANCE...", **gray_style)
        ax.text(today_num, footer_y, "TODAY", transform=footer, ha="center", va="top",
                fontsize=9, fontweight="bold", color=ACCENT_COLOR)
        ax.text((today_num + x_max) / 2, footer_y, "ARRIVING...", **gray_style)

    ax.set_title("VESSEL STATUS", fontweight="bold", fontsize=14, pad=42)
    ax.xaxis.set_ticks_position("top")
    ax.spines["top"].set_position(("data", 1.0))
    ax.set_xticks(mdates.date2num(full_range))
    ax.set_xticklabels(full_range.strftime("%d-%b"), rotation=45, ha="left", fontsize=8)
    ax.set_yticks([])
    for side in ("left", "right", "bottom"):
        ax.spines[side].set_visible(False)

    plt.tight_layout()
    fig.subplots_adjust(top=0.76, bottom=0.18)
    return fig


def load_source():
    """Read the worksheet range in Excel, or the sample CSV elsewhere."""
    try:
        return xl(SOURCE_RANGE, headers=True), None  # noqa: F821 (supplied by Excel)
    except NameError:
        csv_path = Path(__file__).resolve().parent.parent / SAMPLE_CSV
        return pd.read_csv(csv_path), SAMPLE_TODAY


# Entry point
raw, demo_today = load_source()
df = prepare_data(raw)
fig = build_vessel_chart(df, today=demo_today)

if __name__ == "__main__":
    out = Path(__file__).resolve().parent.parent / "assets" / "vessel_status_demo.png"
    out.parent.mkdir(exist_ok=True)
    fig.savefig(out, dpi=150, bbox_inches="tight")
    print(f"Saved {out}")

# Keep fig as the final expression so Excel displays the chart.
fig
