"""Synthetic 4-week NO2 forecast visualisation.

- Builds a baseline day-ahead shape from the 28 days of history (day-of-week x hour-of-day mean)
- Projects 28 days forward from the last historical hour
- Draws N_SIMS Monte-Carlo paths around the baseline (daily level shock + hourly noise),
  scaled to the historical residual sigma
- Renders a fan chart with Gaussian-density opacity (darkest at p50, fading at the tails)
- Overlays dashed lines marking +/- typical intraday VWAP and imbalance price spread vs day-ahead,
  estimated from the 7 days of overlap in history

Outputs:
- NO2_forecast_fan.png next to the workbook
- New 'Forecast' sheet in the workbook with the chart embedded and underlying P-tile table
"""

from __future__ import annotations

from pathlib import Path

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as XLImage

RNG = np.random.default_rng(20260620)
WORKBOOK = Path(r"C:\Claude\Hist Prices\NO2_prices_20260619.xlsx")
PNG_PATH = WORKBOOK.with_name("NO2_forecast_fan.png")
N_SIMS   = 100
HORIZON_DAYS = 28

# ---------- 1. Load history ----------
DA  = pd.read_excel(WORKBOOK, sheet_name="DayAhead")
IDM = pd.read_excel(WORKBOOK, sheet_name="Intraday")
BAL = pd.read_excel(WORKBOOK, sheet_name="Balancing")
for df in (DA, IDM, BAL):
    df["hour_start_cet"] = pd.to_datetime(df["hour_start_cet"])

DA["dow"] = DA["hour_start_cet"].dt.dayofweek
DA["hr"]  = DA["hour_start_cet"].dt.hour

# ---------- 2. Baseline shape (DoW x Hour mean) ----------
shape = DA.groupby(["dow", "hr"])["day_ahead_eur_mwh"].mean()

# Historical residual = price - shape value; informs simulation noise
DA["base"] = [shape.loc[(d, h)] for d, h in zip(DA["dow"], DA["hr"])]
DA["resid"] = DA["day_ahead_eur_mwh"] - DA["base"]
sigma_total = DA["resid"].std()              # ~hourly residual sd
# split into a daily-level component and a within-hour component
daily_resid = DA.groupby(DA["hour_start_cet"].dt.date)["resid"].mean()
sigma_day   = daily_resid.std()
sigma_hour  = np.sqrt(max(sigma_total ** 2 - sigma_day ** 2, 1.0))
print(f"sigma_total={sigma_total:.1f}, sigma_day={sigma_day:.1f}, sigma_hour={sigma_hour:.1f}")

# ---------- 3. Forecast horizon ----------
start_fcst = DA["hour_start_cet"].max() + pd.Timedelta(hours=1)
horizon = pd.date_range(start_fcst, periods=HORIZON_DAYS * 24, freq="h")
base = np.array([shape.loc[(t.dayofweek, t.hour)] for t in horizon])

# ---------- 4. Monte-Carlo sims ----------
sims = np.zeros((N_SIMS, len(horizon)))
for i in range(N_SIMS):
    day_shocks  = RNG.normal(0, sigma_day,  HORIZON_DAYS).repeat(24)
    hour_shocks = RNG.normal(0, sigma_hour, len(horizon))
    # mild AR(1) on hourly to give realistic persistence
    rho = 0.55
    for k in range(1, len(hour_shocks)):
        hour_shocks[k] = rho * hour_shocks[k - 1] + np.sqrt(1 - rho ** 2) * hour_shocks[k]
    sims[i] = base + day_shocks + hour_shocks

# ---------- 5. Percentiles for fan chart ----------
pct_levels = np.arange(2, 99)                       # p2..p98 (every percentile)
pct_values = np.percentile(sims, pct_levels, axis=0)
p50 = np.percentile(sims, 50, axis=0)

# ---------- 6. Historical deviations for spread lines ----------
hist = (DA[["hour_start_cet", "day_ahead_eur_mwh"]]
        .merge(IDM[["hour_start_cet", "intraday_vwap_eur_mwh"]], on="hour_start_cet", how="inner")
        .merge(BAL[["hour_start_cet", "imbalance_eur_mwh"]],     on="hour_start_cet", how="inner"))
intraday_spread  = (hist["intraday_vwap_eur_mwh"] - hist["day_ahead_eur_mwh"]).std()
imbalance_spread = (hist["imbalance_eur_mwh"]    - hist["day_ahead_eur_mwh"]).std()
print(f"intraday 1-sigma spread = +/-{intraday_spread:.1f} EUR/MWh, "
      f"imbalance 1-sigma spread = +/-{imbalance_spread:.1f} EUR/MWh")

# ---------- 7. Plot ----------
fig, ax = plt.subplots(figsize=(14, 7), dpi=150)
ax.set_facecolor("white")

# Gaussian-density opacity: alpha for the band between pL and pH proportional to phi(z)
# at the midpoint percentile, so the central bands stack to the deepest colour.
from statistics import NormalDist
_norm = NormalDist()
_pdf0 = _norm.pdf(0.0)
band_color = "#1f5fa8"

for lo_p, hi_p in zip(pct_levels[:48], pct_levels[1:49][::-1]):
    if lo_p >= hi_p:
        break
    z = _norm.inv_cdf(lo_p / 100.0)          # z at lower edge of the band
    alpha = (_norm.pdf(z) / _pdf0) * 0.13     # peak ~0.13 per band; outer bands fade gaussianly
    lo_arr = pct_values[lo_p - pct_levels[0]]
    hi_arr = pct_values[hi_p - pct_levels[0]]
    ax.fill_between(horizon, lo_arr, hi_arr,
                    color=band_color, alpha=alpha, linewidth=0)

# P50 line on top, dark
ax.plot(horizon, p50, color="#0b3870", linewidth=2.4, label="P50 day-ahead forecast", zorder=5)

# Spread lines: dashed, ±1σ around P50, separate colours for intraday and imbalance
ax.plot(horizon, p50 + intraday_spread,  color="#1aa260", linewidth=1.4, linestyle="--",
        label=f"P50 ± intraday 1σ spread (±{intraday_spread:.0f} €/MWh)")
ax.plot(horizon, p50 - intraday_spread,  color="#1aa260", linewidth=1.4, linestyle="--")
ax.plot(horizon, p50 + imbalance_spread, color="#d33b3b", linewidth=1.4, linestyle=":",
        label=f"P50 ± imbalance 1σ spread (±{imbalance_spread:.0f} €/MWh)")
ax.plot(horizon, p50 - imbalance_spread, color="#d33b3b", linewidth=1.4, linestyle=":")

# Mark forecast start
ax.axvline(start_fcst, color="#888", linewidth=0.8, linestyle="-")
ax.text(start_fcst, ax.get_ylim()[1], " forecast →", va="top", ha="left",
        color="#666", fontsize=9)

ax.set_title("NO2 day-ahead price — 4-week synthetic forecast\n"
             "Fan: 100 simulations, Gaussian-weighted opacity • "
             "Dashed/dotted: typical intraday & imbalance spread vs day-ahead",
             fontsize=12, pad=14)
ax.set_xlabel("Delivery hour (CET)")
ax.set_ylabel("EUR / MWh")
ax.axhline(0, color="#888", linewidth=0.6)
ax.grid(True, axis="y", color="#e3e3e3", linewidth=0.6)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
ax.legend(loc="lower center", bbox_to_anchor=(0.5, -0.18), ncol=3, frameon=False, fontsize=10)

# Nicer x-axis: weekly major ticks
import matplotlib.dates as mdates
ax.xaxis.set_major_locator(mdates.DayLocator(interval=2))
ax.xaxis.set_major_formatter(mdates.DateFormatter("%b %d"))
fig.autofmt_xdate(rotation=0, ha="center")

fig.tight_layout()
fig.savefig(PNG_PATH, dpi=200, bbox_inches="tight", facecolor="white")
plt.close(fig)
print(f"wrote {PNG_PATH}")

# ---------- 8. Embed into workbook + add raw P-tile table ----------
ptile_table = pd.DataFrame({
    "hour_start_cet": horizon,
    "p05": np.percentile(sims, 5, axis=0),
    "p10": np.percentile(sims, 10, axis=0),
    "p25": np.percentile(sims, 25, axis=0),
    "p50": p50,
    "p75": np.percentile(sims, 75, axis=0),
    "p90": np.percentile(sims, 90, axis=0),
    "p95": np.percentile(sims, 95, axis=0),
    "intraday_upper": p50 + intraday_spread,
    "intraday_lower": p50 - intraday_spread,
    "imbalance_upper": p50 + imbalance_spread,
    "imbalance_lower": p50 - imbalance_spread,
})

with pd.ExcelWriter(WORKBOOK, engine="openpyxl", mode="a",
                    if_sheet_exists="replace") as xl:
    ptile_table.to_excel(xl, sheet_name="Forecast_data", index=False)

wb = load_workbook(WORKBOOK)
if "Forecast" in wb.sheetnames:
    del wb["Forecast"]
ws = wb.create_sheet("Forecast")
ws["A1"] = "Synthetic 4-week forecast — 100 sims, Gaussian fan + intraday & imbalance spread overlay"
ws["A1"].font = ws["A1"].font.copy(bold=True)
img = XLImage(str(PNG_PATH))
img.anchor = "A3"
ws.add_image(img)

# Sheet order
order = ["README", "Summary", "Combined", "Chart", "Forecast", "Forecast_data",
         "DayAhead", "Intraday", "Balancing"]
wb._sheets = [wb[s] for s in order if s in wb.sheetnames]
wb.save(WORKBOOK)
print(f"embedded into {WORKBOOK}")
