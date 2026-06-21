"""Build a 'shape of the day' chart for NO2:
- One solid day-ahead line per day for the last 7 days (matching Excel chart style)
- Per-day translucent ribbon spanning min/max of (day-ahead, intraday VWAP, imbalance)
  to highlight where intraday and balancing prices deviated from the auction.

Reads the Excel workbook produced by fetch_no2_prices.py, writes a PNG, and embeds
that PNG into the workbook on a new 'Chart' sheet.
"""

from __future__ import annotations

from pathlib import Path

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as XLImage

WORKBOOK = Path(r"C:\Claude\Hist Prices\NO2_prices_20260619.xlsx")
PNG_PATH = WORKBOOK.with_name("NO2_shape_last7days.png")

DA   = pd.read_excel(WORKBOOK, sheet_name="DayAhead")
IDM  = pd.read_excel(WORKBOOK, sheet_name="Intraday")
BAL  = pd.read_excel(WORKBOOK, sheet_name="Balancing")

for df in (DA, IDM, BAL):
    df["hour_start_cet"] = pd.to_datetime(df["hour_start_cet"])
    df["date"] = df["hour_start_cet"].dt.date
    df["hour"] = df["hour_start_cet"].dt.hour + 1   # 1..24 to match the reference chart

# 7 most recent days that have intraday + balancing
days = sorted(set(IDM["date"]) & set(BAL["date"]) & set(DA["date"]))[-7:]

# Colour palette in the order of the reference chart: orange, red, blue, purple, teal, green, navy
PALETTE = ["#ED7D31", "#C0504D", "#4472C4", "#7F4DA0", "#43B0B0", "#70AD47", "#1F3864"]

fig, ax = plt.subplots(figsize=(12, 7.2), dpi=150)
ax.set_facecolor("white")

for d, colour in zip(days, PALETTE):
    da_day  = DA[DA["date"] == d].sort_values("hour")
    idm_day = IDM[IDM["date"] == d].sort_values("hour")
    bal_day = BAL[BAL["date"] == d].sort_values("hour")

    # Build hour-aligned arrays
    hrs = da_day["hour"].to_numpy()
    da_p  = da_day["day_ahead_eur_mwh"].to_numpy(dtype=float)
    idm_p = (idm_day.set_index("hour")["intraday_vwap_eur_mwh"]
                    .reindex(hrs).to_numpy(dtype=float))
    bal_p = (bal_day.set_index("hour")["imbalance_eur_mwh"]
                    .reindex(hrs).to_numpy(dtype=float))

    # Envelope around the auction price
    stack = np.vstack([da_p, idm_p, bal_p])
    lo = np.nanmin(stack, axis=0)
    hi = np.nanmax(stack, axis=0)

    ax.fill_between(hrs, lo, hi, color=colour, alpha=0.15, linewidth=0)
    ax.plot(hrs, da_p, color=colour, linewidth=1.8,
            label=f"{d.strftime('%b %d')} ({d.strftime('%a')})")

ax.set_title("NO2 — last 7 days, hourly shape\n"
             "Solid line: day-ahead • Shaded: range to intraday VWAP & imbalance price",
             fontsize=12, pad=14)
ax.set_xlabel("Hour of day (CET)")
ax.set_ylabel("EUR / MWh")
ax.set_xticks(range(1, 25))
ax.set_xlim(1, 24)
ax.axhline(0, color="#888", linewidth=0.6)
ax.grid(True, axis="y", color="#e3e3e3", linewidth=0.6)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
ax.legend(loc="lower center", bbox_to_anchor=(0.5, -0.16),
          ncol=7, frameon=False, fontsize=9)

fig.tight_layout()
fig.savefig(PNG_PATH, dpi=200, bbox_inches="tight", facecolor="white")
plt.close(fig)
print(f"wrote {PNG_PATH}")

# Embed into workbook
wb = load_workbook(WORKBOOK)
if "Chart" in wb.sheetnames:
    del wb["Chart"]
ws = wb.create_sheet("Chart")
ws["A1"] = "Last 7 days, hourly shape — day-ahead line, intraday/imbalance ribbon"
ws["A1"].font = ws["A1"].font.copy(bold=True)
img = XLImage(str(PNG_PATH))
img.anchor = "A3"
ws.add_image(img)
# Move Chart sheet right after Combined
order = ["README", "Summary", "Combined", "Chart", "DayAhead", "Intraday", "Balancing"]
wb._sheets = [wb[s] for s in order if s in wb.sheetnames]
wb.save(WORKBOOK)
print(f"embedded into {WORKBOOK}")
