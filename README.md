# FII, DII and Retail daily turnover pipeline

This repository maintains a daily Indian cash-market dataset and produces two clean Excel files after each run:

1. `FII_DII_Retail_Gross_Daily.xlsx` — exchange turnover plus FII, DII and modeled Retail buy, sell and net values in INR crore.
2. `FII_DII_Retail_Turnover_Shares.xlsx` — FII, DII and modeled Retail buy, sell and net values as percentages of market turnover.

There are no charts. The workbooks are designed as clean numeric tables for analysis and for a future Codex harness.

## Modeling contract

- FII and DII gross buy/sell values come from the NSE combined cash-market report.
- Daily turnover comes from official NSE, BSE and MSEI cash-market reports.
- For every date, buy turnover and sell turnover are treated as the same total traded value.
- `Retail buy = total turnover - FII buy - DII buy`.
- `Retail sell = total turnover - FII sell - DII sell`.
- Net equals buy minus sell.
- Buy shares sum to 100%, sell shares sum to 100%, and the three net shares sum to zero.
- “Retail” is a deliberate residual assumption. It is not a directly observed retail series.
- Historical baseline rows retain their original `NSE+BSE` scope. Newly collected rows require `NSE+BSE+MSEI`; missing exchanges remain unavailable rather than being treated as zero.

## Daily workflow

Requires Python 3.10 or newer on Windows.

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\setup.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\run_daily.ps1
```

The normal job refreshes the latest ten calendar dates, captures the latest published FII/DII values under their actual trade date, validates source dates and schemas, merges complete observations into the historical baseline, and regenerates both workbooks.

Rerunning is safe: dates are keys, so successful observations replace the same date instead of being duplicated. Raw downloads are cached with hashes under `data/runtime/`; this runtime cache and generated workbooks are intentionally excluded from Git.

To install an optional Windows scheduled task for 20:30 local time:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\install_daily_task.ps1
```

The installer is provided but never activated automatically.

For an export-only offline run:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\run_daily.ps1 -SkipFetch
```

## Data reliability

The exchange collector validates internal report dates, quantities and control totals. HTML block pages are not accepted as market data. Failed refreshes retain the last valid dated snapshot. Missing values remain blank. The source URLs and collection attempts are preserved in the runtime reports.

The latest institutional endpoint publishes actual data after the market session; this pipeline is an after-close data pipeline, not an intraday predictor.

## Testing

```powershell
.\.venv\Scripts\python.exe -m pip install -r .\requirements-dev.txt
.\.venv\Scripts\python.exe -m pytest -q
```

Tests cover exchange parsers, date validation, source-cache behavior, residual calculations, the 100% identities, and the presence of net fields in both workbooks.

## Historical recovery

This branch reconstructs exchange turnover from official NSE, BSE and MSEI archives and gross institutional history from Moneycontrol's monthly cash-market archive. It uses the same canonical schema, calculations and workbook validation as the daily branch.

Historical reconstruction is intentionally explicit because it can take hours and public archives can throttle or revise files:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\run_historical_recovery.ps1 -Start 2016-11-07 -End 2026-11-30
```

Outputs are written below `outputs/recovery/`. Missing or blocked reports remain unavailable; the recovery job never converts an absent source into zero.
