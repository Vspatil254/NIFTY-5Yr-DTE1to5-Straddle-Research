# NSE F&O 09:20 AM Intraday Options Quant Research & Dynamic Excel Suite

High-frequency (1-minute) intraday options backtesting and dynamic Excel reporting across NSE F&O stocks (`Gainer 1`, `Gainer 2`, `Loser 1`, `Loser 2`) built with **Python**, **DuckDB**, and **OpenPyXL**.

## Repository Structure

- `strategies/` — Python backtesting engines and dynamic interconnected Excel workbook builders.
- `reports/workbooks/` — Backtest `.xlsx` reports, monthly/yearly matrices, trade logs, and dynamic dashboards.
- `reports/dashboards/` — Visual `.png` equity, drawdown, monthly PnL, and CE/PE split charts.
- `docs/ARCHITECTURE.md` — End-to-end research & reporting pipeline architecture.
- `RESEARCH_SUMMARY.md` — Comparative quant study across tested buying, selling, straddle, and risk-sized variants.
- `scripts/push_to_github.ps1` — PowerShell push helper using GitHub CLI or Personal Access Token (PAT).

## Strategy Comparison Snapshot

| Strategy Variant | Capital | Net PnL (INR) | CAGR | Max Drawdown | MAR / Calmar | Sharpe | Green Months |
| :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: |
| `+30%` Buy \| `+100%` Tgt \| `-50%` SL \| `INR 40k-50k` Risk (1/Day) | INR 10.0L | INR 22,38,227 | 39.37% | -20.01% | 1.97 | 1.30 | 30 / 49 |
| `-30%` Drop Short \| `+50%` SL \| `INR 25k-35k` Risk (Multi-Stock) | INR 15.0L | INR 10,53,919 | 14.24% | -11.71% | 1.22 | 1.58 | 34 / 49 |
| `-30%` Drop Short \| `+50%` SL \| 1 Leg/Stock | INR 10.0L | INR 10,25,226 | 19.31% | -14.82% | 1.30 | 1.48 | 34 / 49 |
| `+30%` Buy \| `+100%` Tgt \| No SL \| All 4 Slots | INR 5.0L | INR 6,36,580 | 24.42% | -51.30% | 0.48 | 0.67 | 25 / 49 |
| `+30%` Buy \| `+100%` Tgt \| `-50%` SL \| 1 Lot (1/Day) | INR 5.0L | INR 2,49,268 | 11.36% | -35.99% | 0.32 | 0.50 | 27 / 49 |
| `+30%` Buy \| No Tgt \| `-50%` SL \| 1 Lot (1/Day) | INR 5.0L | INR 49,796 | 2.56% | -53.10% | 0.05 | 0.25 | 25 / 49 |
| `09:20` ATM Long Straddle (No SL) | INR 5.0L | -INR 34,60,910 | -100.00% | -635.65% | -0.16 | 0.65 | 8 / 49 |
