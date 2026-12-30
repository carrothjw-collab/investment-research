#!/usr/bin/env python3
"""yfinance 3년 주봉 OHLCV 기반 네이버 증권 스타일 고해상도 주봉 캔들차트 생성기.

사용 예:
  python3 scripts/capture_global_chart.py --ticker HUBB --name "Hubbell (HUBB)" --currency USD --out out.png
"""
from __future__ import annotations

import argparse
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
from matplotlib.patches import Rectangle
import numpy as np
import pandas as pd
import yfinance as yf


def _fmt_price(val: float, currency: str) -> str:
    sym = {"USD": "$", "EUR": "€", "KRW": "₩", "GBP": "£"}.get(currency.upper(), f"{currency} ")
    if currency.upper() == "KRW":
        return f"{val:,.0f}원"
    return f"{sym}{val:,.2f}"


def build_chart(ticker: str, name: str, currency: str, out_path: Path, period: str = "3y") -> None:
    df = yf.download(ticker, period=period, interval="1wk", progress=False, auto_adjust=False)
    if df is None or df.empty:
        raise RuntimeError(f"yfinance returned empty data for {ticker}")

    # Flatten MultiIndex columns if present
    if isinstance(df.columns, pd.MultiIndex):
        df.columns = [c[0] for c in df.columns]

    df = df[["Open", "High", "Low", "Close", "Volume"]].copy()
    df = df.dropna(subset=["Open", "High", "Low", "Close"])
    df["Volume"] = df["Volume"].fillna(0)
    if len(df) < 10:
        raise RuntimeError(f"Insufficient weekly rows ({len(df)}) for {ticker}")

    df["MA20"] = df["Close"].rolling(20).mean()
    df["MA60"] = df["Close"].rolling(60).mean()

    # Korean font
    plt.rcParams["font.family"] = ["AppleGothic", "DejaVu Sans"]
    plt.rcParams["axes.unicode_minus"] = False

    n = len(df)
    x = np.arange(n)
    opens = df["Open"].to_numpy(dtype=float)
    highs = df["High"].to_numpy(dtype=float)
    lows = df["Low"].to_numpy(dtype=float)
    closes = df["Close"].to_numpy(dtype=float)
    vols = df["Volume"].to_numpy(dtype=float)
    dates = df.index

    first_close = closes[0]
    last_close = closes[-1]
    pct_3y = (last_close / first_close - 1.0) * 100.0
    hi_3y = float(np.max(highs))
    lo_3y = float(np.min(lows))

    fig, (ax1, ax2) = plt.subplots(
        2, 1, figsize=(11.2, 6.2), dpi=200,
        gridspec_kw={"height_ratios": [3.5, 1.0], "hspace": 0.06},
        sharex=True,
    )
    fig.patch.set_facecolor("#ffffff")
    for ax in (ax1, ax2):
        ax.set_facecolor("#ffffff")
        ax.grid(True, linestyle="-", linewidth=0.5, color="#e8edf2", zorder=0)
        ax.spines["top"].set_visible(False)
        ax.spines["left"].set_color("#d5dde5")
        ax.spines["right"].set_color("#d5dde5")
        ax.spines["bottom"].set_color("#d5dde5")

    up_color = "#e53935"
    down_color = "#1e88e5"
    width = 0.62

    for i in range(n):
        c = up_color if closes[i] >= opens[i] else down_color
        # Wick
        ax1.plot([x[i], x[i]], [lows[i], highs[i]], color=c, linewidth=0.9, zorder=2)
        # Body
        body_bottom = min(opens[i], closes[i])
        body_height = max(abs(closes[i] - opens[i]), (hi_3y - lo_3y) * 0.002)
        rect = Rectangle(
            (x[i] - width / 2, body_bottom), width, body_height,
            facecolor=c, edgecolor=c, linewidth=0.6, zorder=3,
        )
        ax1.add_patch(rect)
        # Volume bar
        ax2.bar(x[i], vols[i], width=width, color=c, alpha=0.65, linewidth=0, zorder=2)

    # Moving averages
    ax1.plot(x, df["MA20"].to_numpy(dtype=float), color="#fb8c00", linewidth=1.25, label="20주선", zorder=4)
    ax1.plot(x, df["MA60"].to_numpy(dtype=float), color="#43a047", linewidth=1.25, label="60주선", zorder=4)

    # Current price dashed line
    ax1.axhline(last_close, color="#37474f", linestyle="--", linewidth=0.8, alpha=0.7, zorder=1)
    ax1.yaxis.tick_right()
    ax2.yaxis.tick_right()
    ax1.tick_params(axis="y", labelsize=8.5, colors="#333333")
    ax2.tick_params(axis="y", labelsize=8, colors="#555555")

    # Mark 3Y High / Low
    hi_idx = int(np.argmax(highs))
    lo_idx = int(np.argmin(lows))
    ax1.annotate(
        f"최고 {_fmt_price(hi_3y, currency)}",
        xy=(hi_idx, hi_3y), xytext=(0, 9), textcoords="offset points",
        ha="center", fontsize=8, color=up_color, fontweight="bold",
    )
    ax1.annotate(
        f"최저 {_fmt_price(lo_3y, currency)}",
        xy=(lo_idx, lo_3y), xytext=(0, -13), textcoords="offset points",
        ha="center", fontsize=8, color=down_color, fontweight="bold",
    )

    # Padding y-limits so annotations don't clip
    y_span = max(hi_3y - lo_3y, last_close * 0.1)
    ax1.set_ylim(lo_3y - y_span * 0.12, hi_3y + y_span * 0.14)

    # Title bar
    start_str = pd.Timestamp(dates[0]).strftime("%Y-%m-%d")
    end_str = pd.Timestamp(dates[-1]).strftime("%Y-%m-%d")
    sign = "+" if pct_3y >= 0 else ""
    pct_color = up_color if pct_3y >= 0 else down_color
    fig.text(
        0.045, 0.945,
        f"{name}  3년 주봉 차트",
        fontsize=13.5, fontweight="bold", color="#1a1a1a", va="center",
    )
    fig.text(
        0.045, 0.905,
        f"기간: {start_str} ~ {end_str} ({n}주)  |  최근 종가: {_fmt_price(last_close, currency)}  |  ",
        fontsize=9.2, color="#4a5568", va="center",
    )
    fig.text(
        0.545, 0.905,
        f"3년 등락: {sign}{pct_3y:.1f}%",
        fontsize=9.2, fontweight="bold", color=pct_color, va="center",
    )
    ax1.legend(loc="upper left", frameon=True, facecolor="#ffffff", edgecolor="#e0e6ec", fontsize=8.3, ncol=2)

    # Format volume axis
    vmax = float(np.max(vols)) if len(vols) else 1.0
    if vmax >= 1e6:
        ax2.yaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda v, _: f"{v/1e6:.1f}M"))
    elif vmax >= 1e3:
        ax2.yaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda v, _: f"{v/1e3:.0f}K"))
    ax2.set_ylabel("거래량", fontsize=8.2, color="#555555")
    ax2.yaxis.set_label_position("left")

    # X-axis date ticks (roughly quarterly)
    step = max(1, n // 12)
    tick_idx = list(range(0, n, step))
    if tick_idx[-1] != n - 1 and (n - 1 - tick_idx[-1]) >= max(3, step // 2):
        tick_idx.append(n - 1)
    ax2.set_xticks(tick_idx)
    ax2.set_xticklabels([pd.Timestamp(dates[i]).strftime("%y.%m") for i in tick_idx], fontsize=8.2, color="#444444")
    ax2.set_xlim(-1.5, n + 1.0)

    fig.text(
        0.955, 0.015,
        f"출처: Yahoo Finance ({ticker}, 1주봉 OHLCV, 미수정주가 기준)",
        fontsize=7.6, color="#718096", ha="right", va="bottom",
    )

    out_path.parent.mkdir(parents=True, exist_ok=True)
    fig.subplots_adjust(left=0.045, right=0.915, top=0.865, bottom=0.075)
    fig.savefig(out_path, dpi=200, facecolor="#ffffff")
    plt.close(fig)

    size_kb = out_path.stat().st_size / 1024
    print(f"[OK] {out_path.name} | {ticker} {start_str}~{end_str} ({n}w) | last={_fmt_price(last_close, currency)} ({sign}{pct_3y:.1f}%) | {size_kb:.1f}KB")


def main() -> int:
    parser = argparse.ArgumentParser(description="Generate crisp 3Y weekly candlestick PNG from yfinance.")
    parser.add_argument("--ticker", required=True)
    parser.add_argument("--name", required=True)
    parser.add_argument("--currency", default="USD")
    parser.add_argument("--period", default="3y")
    parser.add_argument("--out", required=True)
    args = parser.parse_args()
    build_chart(args.ticker, args.name, args.currency, Path(args.out), args.period)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
