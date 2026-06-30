BANKNIFTY Short Strangle Backtesting Engine

A Python-based backtesting engine for systematic short strangle strategies on BANKNIFTY options. Built to evaluate strategy performance across historical data with detailed risk and return analytics.

Overview

This engine simulates a short strangle options strategy on BANKNIFTY, processing historical price/options data through a vectorized pipeline to generate performance statistics and Excel-based reporting suitable for strategy review and investor-style summaries.

Features


Vectorized backtesting core built on pandas and NumPy for fast processing of historical data
Short strangle strategy logic — configurable strike selection, entry/exit rules, and position sizing
Performance analytics, including CAGR, maximum drawdown, win rate, and other risk-adjusted return metrics
Automated Excel reporting via openpyxl, with embedded charts for equity curve, drawdown, and trade-level breakdowns
Timing/execution breakdown reporting for pipeline performance diagnostics


Tech Stack


Python 3.x.
pandas, NumPy — data processing and vectorized calculations.
openpyxl — Excel report generation with embedded charts.


