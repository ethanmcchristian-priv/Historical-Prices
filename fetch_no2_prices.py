"""Fetch NO2 hourly day-ahead, intraday and balancing prices from Nord Pool's
public Data Portal API for the past 4 weeks and write an Excel workbook.

Source: https://dataportal-api.nordpoolgroup.com (public, no API key).
Day-ahead and mFRR/imbalance are published at 15-minute MTU and aggregated
to hourly here. Intraday hourly statistics come pre-aggregated.

Known limitation: without a paid Nord Pool subscription, the intraday and
mFRR endpoints only expose ~10 days of history; older days are blank.
"""

from __future__ import annotations

import sys
import time
from datetime import date, datetime, timedelta, timezone

import pandas as pd
import requests

AREA = "NO2"
CURRENCY = "EUR"
BASE = "https://dataportal-api.nordpoolgroup.com"
HEADERS = {"User-Agent": "Mozilla/5.0"}
END_DATE = date.today() - timedelta(days=1)          # last full delivery day
START_DATE = END_DATE - timedelta(days=27)           # 28 days inclusive = 4 weeks
OUT_PATH = rf"C:\Claude\Hist Prices\NO2_prices_{END_DATE:%Y%m%d}.xlsx"


def daterange(start: date, end: date):
    d = start
    while d <= end:
        yield d
        d += timedelta(days=1)


def get(url: str, params: dict):
    for _ in range(3):
        try:
            r = requests.get(url, params=params, headers=HEADERS, timeout=30)
        except requests.RequestException as e:
            print(f"  network error ({e}); retrying", file=sys.stderr)
            time.sleep(1.5)
            continue
        if r.status_code == 200:
            return r.json()
        if r.status_code in (401, 403, 404):
            return None
        time.sleep(1.5)
    return None


def parse_utc(ts: str) -> datetime:
    return datetime.fromisoformat(ts.replace("Z", "+00:00")).astimezone(timezone.utc)


def fetch_day_ahead(d: date) -> list[dict]:
    js = get(f"{BASE}/api/DayAheadPrices",
             {"date": d.isoformat(), "market": "DayAhead",
              "deliveryArea": AREA, "currency": CURRENCY})
    if not js:
        return []
    out = []
    for row in js.get("multiAreaEntries", []):
        p = row.get("entryPerArea", {}).get(AREA)
        if p is None:
            continue
        out.append({"start_utc": parse_utc(row["deliveryStart"]),
                    "price": float(p)})
    return out


def fetch_intraday_hourly(d: date) -> list[dict]:
    js = get(f"{BASE}/api/IntradayMarketStatistics/hourly",
             {"date": d.isoformat(), "deliveryArea": AREA})
    if not js:
        return []
    out = []
    for row in js.get("hourlyStatistics", []):
        out.append({
            "start_utc": parse_utc(row["deliveryStart"]),
            "vwap": row.get("averagePrice"),
            "high": row.get("highPrice"),
            "low": row.get("lowPrice"),
            "open": row.get("openPrice"),
            "close": row.get("closePrice"),
            "volume_mwh": row.get("volume"),
        })
    return out


def fetch_balancing(d: date) -> list[dict]:
    js = get(f"{BASE}/ManualFrequencyRestorationReserve/multiple",
             {"date": d.isoformat(), "deliveryAreas": AREA})
    if not js:
        return []
    out = []
    for row in js.get("contentPerArea", []):
        e = row.get("entryPerArea", {}).get(AREA)
        if e is None:
            continue
        out.append({
            "start_utc": parse_utc(row["deliveryStart"]),
            "imbalance_price": e.get("imbalancePrice"),
            "up_price": e.get("upPrice"),
            "down_price": e.get("downPrice"),
            "activated_up_mwh": e.get("activatedUpVolume"),
            "activated_down_mwh": e.get("activatedDownVolume"),
            "dominating_direction": e.get("dominatingDirection"),
        })
    return out


def to_hourly_prices(rows: list[dict], price_cols: list[str],
                     volume_cols: list[str] | None = None,
                     mode_cols: list[str] | None = None) -> pd.DataFrame:
    """Aggregate sub-hourly rows to hourly: mean for prices, sum for volumes,
    mode for categorical columns. Rows already hourly pass through unchanged."""
    if not rows:
        return pd.DataFrame()
    df = pd.DataFrame(rows)
    df["start_utc"] = pd.to_datetime(df["start_utc"], utc=True)
    df = df.drop_duplicates(subset=["start_utc"]).sort_values("start_utc")
    df["hour_utc"] = df["start_utc"].dt.floor("h")

    agg = {c: "mean" for c in price_cols if c in df.columns}
    for c in (volume_cols or []):
        if c in df.columns:
            agg[c] = "sum"
    for c in (mode_cols or []):
        if c in df.columns:
            agg[c] = lambda s: s.mode().iat[0] if not s.mode().empty else None

    h = df.groupby("hour_utc", as_index=False).agg(agg)
    h = h.rename(columns={"hour_utc": "hour_start_utc"})
    h["hour_start_cet"] = (h["hour_start_utc"].dt.tz_convert("Europe/Oslo")
                             .dt.tz_localize(None))
    h["hour_start_utc"] = h["hour_start_utc"].dt.tz_localize(None)
    cols = ["hour_start_cet", "hour_start_utc"] + [c for c in h.columns
                                                   if c not in {"hour_start_cet", "hour_start_utc"}]
    return h[cols].reset_index(drop=True)


def main() -> None:
    print(f"Fetching NO2 prices {START_DATE} -> {END_DATE} "
          f"({(END_DATE - START_DATE).days + 1} days)")
    da, idm, bal = [], [], []
    da_days = idm_days = bal_days = 0
    for d in daterange(START_DATE, END_DATE):
        a = fetch_day_ahead(d);       da  += a; da_days  += bool(a)
        b = fetch_intraday_hourly(d); idm += b; idm_days += bool(b)
        c = fetch_balancing(d);       bal += c; bal_days += bool(c)
        print(f"  {d}: DA={'ok' if a else '-':>2}  IDM={'ok' if b else '-':>2}  BAL={'ok' if c else '-':>2}")
        time.sleep(0.2)

    da_df = to_hourly_prices(da, ["price"])
    da_df = da_df.rename(columns={"price": "day_ahead_eur_mwh"})
    print(f"\nday-ahead   hourly rows: {len(da_df)} ({da_days} days)")

    idm_df = to_hourly_prices(idm, ["vwap","high","low","open","close"], ["volume_mwh"])
    idm_df = idm_df.rename(columns={
        "vwap":  "intraday_vwap_eur_mwh",
        "high":  "intraday_high_eur_mwh",
        "low":   "intraday_low_eur_mwh",
        "open":  "intraday_open_eur_mwh",
        "close": "intraday_close_eur_mwh",
        "volume_mwh": "intraday_volume_mwh",
    })
    print(f"intraday    hourly rows: {len(idm_df)} ({idm_days} days)")

    bal_df = to_hourly_prices(
        bal,
        ["imbalance_price","up_price","down_price"],
        ["activated_up_mwh","activated_down_mwh"],
        ["dominating_direction"],
    )
    bal_df = bal_df.rename(columns={
        "imbalance_price":      "imbalance_eur_mwh",
        "up_price":             "mfrr_up_eur_mwh",
        "down_price":           "mfrr_down_eur_mwh",
        "activated_up_mwh":     "activated_up_mwh",
        "activated_down_mwh":   "activated_down_mwh",
        "dominating_direction": "dominating_direction",
    })
    print(f"balancing   hourly rows: {len(bal_df)} ({bal_days} days)")

    # Combined comparison sheet
    combined = None
    for df, keep in [
        (da_df,  ["day_ahead_eur_mwh"]),
        (idm_df, ["intraday_vwap_eur_mwh", "intraday_volume_mwh"]),
        (bal_df, ["imbalance_eur_mwh", "mfrr_up_eur_mwh", "mfrr_down_eur_mwh"]),
    ]:
        if df.empty:
            continue
        slim = df[["hour_start_cet"] + keep]
        combined = slim if combined is None else combined.merge(slim, on="hour_start_cet", how="outer")
    if combined is not None:
        combined = combined.sort_values("hour_start_cet").reset_index(drop=True)

    n_days = (END_DATE - START_DATE).days + 1
    summary = pd.DataFrame({
        "dataset": ["Day-ahead", "Intraday (hourly VWAP)", "Balancing (mFRR + imbalance)"],
        "hourly_rows": [len(da_df), len(idm_df), len(bal_df)],
        "days_with_data": [da_days, idm_days, bal_days],
        "expected_days": [n_days] * 3,
        "source_endpoint": [
            "GET /api/DayAheadPrices (15-min, aggregated mean to hourly)",
            "GET /api/IntradayMarketStatistics/hourly (native hourly VWAP)",
            "GET /ManualFrequencyRestorationReserve/multiple (15-min, mean for prices/sum for volumes)",
        ],
        "notes": [
            "Auction clearing price, EUR/MWh, CET delivery date",
            "Volume-weighted avg of continuous-intraday trades; older days require Nord Pool subscription",
            "imbalance_eur_mwh = settlement price; up/down = mFRR regulation prices; volumes = activated MWh. Older days paywalled.",
        ],
    })

    readme = pd.DataFrame({
        "Field": [
            "Bidding zone", "Currency", "Date range (CET)", "Resolution",
            "Source", "Generated (local time)",
            "Day-ahead history depth (free tier)",
            "Intraday history depth (free tier)",
            "Balancing history depth (free tier)",
            "How to extend further back",
        ],
        "Value": [
            AREA, f"{CURRENCY}/MWh", f"{START_DATE} to {END_DATE}", "Hourly (CET)",
            "Nord Pool Data Portal (dataportal-api.nordpoolgroup.com) — same prices ENTSO-E republishes",
            datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "~50 days",
            "~10 days",
            "~10 days",
            "Use ENTSO-E Transparency Platform API for full 4-week intraday & balancing history "
            "(register at transparency.entsoe.eu and email transparency@entsoe.eu to request API access).",
        ],
    })

    with pd.ExcelWriter(OUT_PATH, engine="openpyxl") as xl:
        readme.to_excel(xl, sheet_name="README", index=False)
        summary.to_excel(xl, sheet_name="Summary", index=False)
        (combined if combined is not None else pd.DataFrame({"info":["no data"]})
            ).to_excel(xl, sheet_name="Combined", index=False)
        (da_df if not da_df.empty else pd.DataFrame({"info":["no data returned"]})
            ).to_excel(xl, sheet_name="DayAhead", index=False)
        (idm_df if not idm_df.empty else pd.DataFrame({"info":["no data returned"]})
            ).to_excel(xl, sheet_name="Intraday", index=False)
        (bal_df if not bal_df.empty else pd.DataFrame({"info":["no data returned"]})
            ).to_excel(xl, sheet_name="Balancing", index=False)

    print(f"\nWrote {OUT_PATH}")


if __name__ == "__main__":
    main()
