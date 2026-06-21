"""Interactive Plotly version of the NO2 4-week forecast fan chart.

Each layer is a separate trace with its own legend entry; click a legend entry
to toggle that layer on/off. Double-click to isolate a single layer.

Layers:
  - History (day-ahead, last 4 weeks)
  - P50 day-ahead forecast
  - Forecast uncertainty fan (P25-P75 / P10-P90 / P5-P95) -- three bands
  - Intraday 1-sigma spread band around P50
  - Imbalance 1-sigma spread band around P50

Reads the Excel workbook produced by fetch_no2_prices.py and uses the
Forecast_data sheet built by make_forecast_chart.py. Writes a standalone HTML
file that opens in any browser.
"""

from __future__ import annotations

from pathlib import Path

import pandas as pd
import plotly.graph_objects as go

WORKBOOK = Path(r"C:\Claude\Hist Prices\NO2_prices_20260619.xlsx")
HTML_OUT = WORKBOOK.with_name("NO2_forecast_interactive.html")

hist = pd.read_excel(WORKBOOK, sheet_name="DayAhead")
hist["hour_start_cet"] = pd.to_datetime(hist["hour_start_cet"])
fc = pd.read_excel(WORKBOOK, sheet_name="Forecast_data")
fc["hour_start_cet"] = pd.to_datetime(fc["hour_start_cet"])


def band(x, lo, hi, name, fill_color, legendgroup, visible=True):
    """Return two traces forming a translucent band with a single legend entry."""
    upper = go.Scatter(
        x=x, y=hi, mode="lines",
        line=dict(width=0),
        hoverinfo="skip",
        showlegend=False,
        legendgroup=legendgroup,
        visible=visible,
    )
    lower = go.Scatter(
        x=x, y=lo, mode="lines",
        line=dict(width=0),
        fill="tonexty", fillcolor=fill_color,
        name=name,
        legendgroup=legendgroup,
        hovertemplate=f"<b>{name}</b><br>%{{x|%a %b %d, %H:%M}}<br>"
                      "lower=%{y:.1f} EUR/MWh<extra></extra>",
        visible=visible,
    )
    return [upper, lower]


fig = go.Figure()

# ---- History ----
fig.add_trace(go.Scatter(
    x=hist["hour_start_cet"], y=hist["day_ahead_eur_mwh"],
    mode="lines", line=dict(color="#666", width=1.4),
    name="History (day-ahead)",
    legendgroup="history",
    hovertemplate="<b>History</b><br>%{x|%a %b %d, %H:%M}<br>%{y:.1f} EUR/MWh<extra></extra>",
))

# ---- Forecast uncertainty fan (outer to inner, drawn in that order) ----
fig.add_traces(band(fc["hour_start_cet"], fc["p05"], fc["p95"],
                    "Forecast P5-P95", "rgba(31,95,168,0.12)", "fan_outer"))
fig.add_traces(band(fc["hour_start_cet"], fc["p10"], fc["p90"],
                    "Forecast P10-P90", "rgba(31,95,168,0.18)", "fan_mid"))
fig.add_traces(band(fc["hour_start_cet"], fc["p25"], fc["p75"],
                    "Forecast P25-P75", "rgba(31,95,168,0.28)", "fan_inner"))

# ---- P50 line ----
fig.add_trace(go.Scatter(
    x=fc["hour_start_cet"], y=fc["p50"],
    mode="lines", line=dict(color="#0b3870", width=2.6),
    name="P50 day-ahead forecast",
    legendgroup="p50",
    hovertemplate="<b>P50</b><br>%{x|%a %b %d, %H:%M}<br>%{y:.1f} EUR/MWh<extra></extra>",
))

# ---- Spread bands around P50 ----
fig.add_traces(band(fc["hour_start_cet"], fc["intraday_lower"], fc["intraday_upper"],
                    "Intraday 1σ spread (±10 €/MWh)",
                    "rgba(26,162,96,0.18)", "intraday", visible="legendonly"))
fig.add_traces(band(fc["hour_start_cet"], fc["imbalance_lower"], fc["imbalance_upper"],
                    "Imbalance 1σ spread (±29 €/MWh)",
                    "rgba(211,59,59,0.18)", "imbalance", visible="legendonly"))

# Spread outlines (so they're visible when band is off)
fig.add_trace(go.Scatter(
    x=fc["hour_start_cet"], y=fc["intraday_upper"],
    mode="lines", line=dict(color="#1aa260", width=1.4, dash="dash"),
    name="Intraday upper / lower",
    legendgroup="intraday_lines",
    hovertemplate="<b>Intraday upper</b><br>%{x|%a %b %d, %H:%M}<br>%{y:.1f} EUR/MWh<extra></extra>",
))
fig.add_trace(go.Scatter(
    x=fc["hour_start_cet"], y=fc["intraday_lower"],
    mode="lines", line=dict(color="#1aa260", width=1.4, dash="dash"),
    showlegend=False, legendgroup="intraday_lines",
    hovertemplate="<b>Intraday lower</b><br>%{x|%a %b %d, %H:%M}<br>%{y:.1f} EUR/MWh<extra></extra>",
))
fig.add_trace(go.Scatter(
    x=fc["hour_start_cet"], y=fc["imbalance_upper"],
    mode="lines", line=dict(color="#d33b3b", width=1.4, dash="dot"),
    name="Imbalance upper / lower",
    legendgroup="imbalance_lines",
    hovertemplate="<b>Imbalance upper</b><br>%{x|%a %b %d, %H:%M}<br>%{y:.1f} EUR/MWh<extra></extra>",
))
fig.add_trace(go.Scatter(
    x=fc["hour_start_cet"], y=fc["imbalance_lower"],
    mode="lines", line=dict(color="#d33b3b", width=1.4, dash="dot"),
    showlegend=False, legendgroup="imbalance_lines",
    hovertemplate="<b>Imbalance lower</b><br>%{x|%a %b %d, %H:%M}<br>%{y:.1f} EUR/MWh<extra></extra>",
))

# Forecast-start divider
forecast_start = fc["hour_start_cet"].min()
fig.add_vline(x=forecast_start, line=dict(color="#888", width=1, dash="solid"))
fig.add_annotation(x=forecast_start, y=1.02, xref="x", yref="paper",
                   text=" forecast →", showarrow=False,
                   font=dict(color="#666", size=11), xanchor="left")

fig.update_layout(
    title=dict(
        text=("<b>NO2 day-ahead price - 4-week synthetic forecast</b><br>"
              "<span style='font-size:12px;color:#555'>"
              "Click legend items to toggle layers. Double-click to isolate.</span>"),
        x=0.5, xanchor="center"),
    xaxis=dict(title="Delivery hour (CET)", showgrid=True, gridcolor="#eee"),
    yaxis=dict(title="EUR / MWh", showgrid=True, gridcolor="#eee", zeroline=True,
               zerolinecolor="#888", zerolinewidth=0.6),
    hovermode="x unified",
    legend=dict(orientation="v", yanchor="top", y=1.0, xanchor="left", x=1.02,
                bgcolor="rgba(255,255,255,0.85)", bordercolor="#ccc", borderwidth=1,
                groupclick="togglegroup"),
    plot_bgcolor="white",
    paper_bgcolor="white",
    margin=dict(l=70, r=240, t=90, b=60),
    height=620,
)

fig.write_html(HTML_OUT, include_plotlyjs="cdn",
               config={"displaylogo": False, "toImageButtonOptions":
                       {"format": "png", "filename": "NO2_forecast",
                        "height": 720, "width": 1400, "scale": 2}})
print(f"wrote {HTML_OUT}")
