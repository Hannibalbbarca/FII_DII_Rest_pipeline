"""Daily FII/DII/retail turnover pipeline and clean Excel exporter.

The production command appends official daily exchange and institutional data to
an existing historical baseline. It creates two workbooks: gross INR-crore data
and turnover-share percentages. "Retail" is an explicit model assumption: the
residual after reported FII and DII activity on each side of market turnover.
"""

from __future__ import annotations

import argparse
import csv
import math
from collections import defaultdict
from datetime import date, datetime
from pathlib import Path
from typing import Iterable

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

import marketpipe


CRORE = 10_000_000
GROSS_FILE = "FII_DII_Retail_Gross_Daily.xlsx"
PERCENT_FILE = "FII_DII_Retail_Turnover_Shares.xlsx"
CANONICAL_FILE = "daily_dataset.csv"

BASE_FIELDS = [
    "trade_date",
    "nse_turnover_crore",
    "bse_turnover_crore",
    "msei_turnover_crore",
    "total_turnover_crore",
    "fii_buy_crore",
    "fii_sell_crore",
    "dii_buy_crore",
    "dii_sell_crore",
    "turnover_scope",
    "flow_source",
    "turnover_source",
    "data_status",
]


def number(value):
    if value in (None, ""):
        return None
    result = float(value)
    if not math.isfinite(result):
        return None
    return result


def load_csv(path: Path) -> list[dict]:
    if not path.exists():
        return []
    with path.open(encoding="utf-8-sig", newline="") as stream:
        return list(csv.DictReader(stream))


def load_baseline(path: Path) -> dict[str, dict]:
    rows = {}
    for raw in load_csv(path):
        row = {field: raw.get(field, "") for field in BASE_FIELDS}
        if not row["trade_date"]:
            continue
        rows[row["trade_date"]] = row
    return rows


def runtime_rows(data_dir: Path) -> dict[str, dict]:
    reports = data_dir / "reports"
    exchange_rows = load_csv(reports / "exchange_daily.csv")
    institution_rows = load_csv(reports / "institutions.csv")
    attempts = load_csv(reports / "source_attempts.csv")

    by_day: dict[str, dict[str, float]] = defaultdict(dict)
    for row in exchange_rows:
        turnover = number(row.get("turnover_inr"))
        if turnover is not None:
            by_day[row["day"]][row["exchange"]] = turnover / CRORE

    source_by_day: dict[str, list[str]] = defaultdict(list)
    for row in attempts:
        if row.get("status") == "ok" and row.get("url"):
            source_by_day[row["day"]].append(row["url"])

    result = {}
    for inst in institution_rows:
        day = inst["day"]
        exchanges = by_day.get(day, {})
        complete_turnover = all(name in exchanges for name in ("NSE", "BSE", "MSEI"))
        total = sum(exchanges.values()) if complete_turnover else None
        values = [number(inst.get(name)) for name in ("fii_buy", "fii_sell", "dii_buy", "dii_sell")]
        complete_flow = all(value is not None for value in values)
        result[day] = {
            "trade_date": day,
            "nse_turnover_crore": exchanges.get("NSE", ""),
            "bse_turnover_crore": exchanges.get("BSE", ""),
            "msei_turnover_crore": exchanges.get("MSEI", ""),
            "total_turnover_crore": total if total is not None else "",
            "fii_buy_crore": values[0] if values[0] is not None else "",
            "fii_sell_crore": values[1] if values[1] is not None else "",
            "dii_buy_crore": values[2] if values[2] is not None else "",
            "dii_sell_crore": values[3] if values[3] is not None else "",
            "turnover_scope": "NSE+BSE+MSEI",
            "flow_source": inst.get("source", ""),
            "turnover_source": " | ".join(dict.fromkeys(source_by_day.get(day, []))),
            "data_status": "complete" if complete_turnover and complete_flow else "incomplete",
        }
    return result


def merge_rows(baseline: dict[str, dict], updates: dict[str, dict]) -> list[dict]:
    merged = dict(baseline)
    for day, row in updates.items():
        if row["data_status"] == "complete" or day not in merged:
            merged[day] = row
    return [merged[day] for day in sorted(merged)]


def enriched(row: dict) -> dict:
    out = dict(row)
    total, fb, fs, db, ds = [
        number(row.get(name))
        for name in (
            "total_turnover_crore",
            "fii_buy_crore",
            "fii_sell_crore",
            "dii_buy_crore",
            "dii_sell_crore",
        )
    ]
    complete = total is not None and total > 0 and all(v is not None for v in (fb, fs, db, ds))
    calculated = {
        "fii_net_crore": None,
        "dii_net_crore": None,
        "retail_buy_crore": None,
        "retail_sell_crore": None,
        "retail_net_crore": None,
        "fii_buy_share": None,
        "fii_sell_share": None,
        "fii_net_share": None,
        "dii_buy_share": None,
        "dii_sell_share": None,
        "dii_net_share": None,
        "retail_buy_share": None,
        "retail_sell_share": None,
        "retail_net_share": None,
    }
    if complete:
        fii_net = fb - fs
        dii_net = db - ds
        retail_buy = total - fb - db
        retail_sell = total - fs - ds
        retail_net = retail_buy - retail_sell
        values = {
            "fii_net_crore": fii_net,
            "dii_net_crore": dii_net,
            "retail_buy_crore": retail_buy,
            "retail_sell_crore": retail_sell,
            "retail_net_crore": retail_net,
            "fii_buy_share": fb / total,
            "fii_sell_share": fs / total,
            "fii_net_share": fii_net / total,
            "dii_buy_share": db / total,
            "dii_sell_share": ds / total,
            "dii_net_share": dii_net / total,
            "retail_buy_share": retail_buy / total,
            "retail_sell_share": retail_sell / total,
            "retail_net_share": retail_net / total,
        }
        calculated.update(values)
        invalid = retail_buy < -0.01 or retail_sell < -0.01
        if invalid:
            out["data_status"] = "scope_mismatch_negative_retail"
    out.update(calculated)
    return out


def validate(rows: Iterable[dict]) -> None:
    for row in rows:
        if row.get("fii_buy_share") is None:
            continue
        buy_sum = row["fii_buy_share"] + row["dii_buy_share"] + row["retail_buy_share"]
        sell_sum = row["fii_sell_share"] + row["dii_sell_share"] + row["retail_sell_share"]
        net_sum = row["fii_net_share"] + row["dii_net_share"] + row["retail_net_share"]
        if not math.isclose(buy_sum, 1.0, abs_tol=1e-10):
            raise ValueError(f"Buy shares do not sum to 100% on {row['trade_date']}")
        if not math.isclose(sell_sum, 1.0, abs_tol=1e-10):
            raise ValueError(f"Sell shares do not sum to 100% on {row['trade_date']}")
        if not math.isclose(net_sum, 0.0, abs_tol=1e-10):
            raise ValueError(f"Net shares do not sum to zero on {row['trade_date']}")


def apply_sheet_style(sheet, title: str, subtitle: str, headers: list[str], widths: list[int]) -> None:
    navy = "203A5C"
    green = "245F55"
    purple = "514A70"
    light = "E9EFF6"
    sheet.sheet_view.showGridLines = False
    sheet.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(headers))
    sheet["A2"] = title
    sheet["A2"].font = Font(name="Aptos Display", size=20, bold=True, color=navy)
    sheet.merge_cells(start_row=3, start_column=1, end_row=3, end_column=len(headers))
    sheet["A3"] = subtitle
    sheet["A3"].font = Font(name="Aptos", size=11, color="526B89")
    sheet.merge_cells(start_row=4, start_column=1, end_row=4, end_column=len(headers))
    sheet["A4"] = "Retail is the residual after FII and DII on each side of total market turnover."
    sheet["A4"].font = Font(name="Aptos", size=10, italic=True, color="526B89")
    sheet.freeze_panes = "A8"
    sheet.auto_filter.ref = f"A7:{get_column_letter(len(headers))}7"
    thin = Side(style="thin", color="D4DCE7")
    for column, header in enumerate(headers, 1):
        cell = sheet.cell(7, column, header)
        if "FII" in header or column <= 2:
            fill = navy
        elif "DII" in header:
            fill = green
        elif "Retail" in header:
            fill = purple
        else:
            fill = navy
        cell.fill = PatternFill("solid", fgColor=fill)
        cell.font = Font(name="Aptos", size=10, bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(left=thin, right=thin, bottom=thin)
        sheet.column_dimensions[get_column_letter(column)].width = widths[column - 1]
    sheet.row_dimensions[7].height = 34
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0


def write_gross_workbook(rows: list[dict], path: Path) -> None:
    headers = [
        "Trade date", "Turnover scope", "NSE turnover", "BSE turnover", "MSEI turnover",
        "Total market turnover", "FII buy", "FII sell", "FII net", "DII buy", "DII sell",
        "DII net", "Retail buy", "Retail sell", "Retail net", "Data status", "Flow source",
        "Turnover source",
    ]
    keys = [
        "trade_date", "turnover_scope", "nse_turnover_crore", "bse_turnover_crore",
        "msei_turnover_crore", "total_turnover_crore", "fii_buy_crore", "fii_sell_crore",
        "fii_net_crore", "dii_buy_crore", "dii_sell_crore", "dii_net_crore",
        "retail_buy_crore", "retail_sell_crore", "retail_net_crore", "data_status",
        "flow_source", "turnover_source",
    ]
    book = Workbook()
    sheet = book.active
    sheet.title = "Gross daily data"
    apply_sheet_style(
        sheet,
        "Daily FII, DII and Retail gross activity",
        "Monetary values are INR crore. Net equals buy minus sell.",
        headers,
        [14, 18, 16, 16, 16, 20, 14, 14, 14, 14, 14, 14, 16, 16, 16, 24, 44, 44],
    )
    for row_number, row in enumerate(rows, 8):
        for column, key in enumerate(keys, 1):
            value = row.get(key)
            if key == "trade_date" and value:
                value = date.fromisoformat(str(value))
            cell = sheet.cell(row_number, column, value)
            cell.font = Font(name="Aptos", size=10, color="203A5C")
            if row_number % 2 == 0:
                cell.fill = PatternFill("solid", fgColor="E7E7E7")
            if key == "trade_date":
                cell.number_format = "dd-mmm-yyyy"
            elif key.endswith("_crore") or "turnover" in key and key not in ("turnover_scope", "turnover_source"):
                cell.number_format = '#,##0.00;[Red]-#,##0.00'
            cell.alignment = Alignment(vertical="top", wrap_text=column >= 16)
    sheet.auto_filter.ref = f"A7:R{max(7, sheet.max_row)}"
    path.parent.mkdir(parents=True, exist_ok=True)
    book.save(path)


def write_percentage_workbook(rows: list[dict], path: Path) -> None:
    headers = [
        "Trade date", "Turnover scope", "FII buy %", "FII sell %", "FII net %",
        "DII buy %", "DII sell %", "DII net %", "Retail buy %", "Retail sell %",
        "Retail net %", "Data status",
    ]
    keys = [
        "trade_date", "turnover_scope", "fii_buy_share", "fii_sell_share", "fii_net_share",
        "dii_buy_share", "dii_sell_share", "dii_net_share", "retail_buy_share",
        "retail_sell_share", "retail_net_share", "data_status",
    ]
    book = Workbook()
    sheet = book.active
    sheet.title = "Turnover shares"
    apply_sheet_style(
        sheet,
        "Daily FII, DII and Retail activity as a share of turnover",
        "Buy and sell shares each sum to 100%; net shares sum to zero.",
        headers,
        [14, 18, 14, 14, 14, 14, 14, 14, 16, 16, 16, 28],
    )
    for row_number, row in enumerate(rows, 8):
        for column, key in enumerate(keys, 1):
            value = row.get(key)
            if key == "trade_date" and value:
                value = date.fromisoformat(str(value))
            cell = sheet.cell(row_number, column, value)
            cell.font = Font(name="Aptos", size=10, color="203A5C")
            if row_number % 2 == 0:
                cell.fill = PatternFill("solid", fgColor="E7E7E7")
            if key == "trade_date":
                cell.number_format = "dd-mmm-yyyy"
            elif key.endswith("_share"):
                cell.number_format = '0.00%;[Red]-0.00%'
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    sheet.auto_filter.ref = f"A7:L{max(7, sheet.max_row)}"
    path.parent.mkdir(parents=True, exist_ok=True)
    book.save(path)


def write_canonical(rows: list[dict], path: Path) -> None:
    fields = list(dict.fromkeys(key for row in rows for key in row))
    with path.open("w", encoding="utf-8-sig", newline="") as stream:
        writer = csv.DictWriter(stream, fieldnames=fields)
        writer.writeheader()
        writer.writerows(rows)


def build_outputs(baseline: Path, data_dir: Path, output_dir: Path) -> list[dict]:
    rows = [enriched(row) for row in merge_rows(load_baseline(baseline), runtime_rows(data_dir))]
    validate(rows)
    output_dir.mkdir(parents=True, exist_ok=True)
    write_gross_workbook(rows, output_dir / GROSS_FILE)
    write_percentage_workbook(rows, output_dir / PERCENT_FILE)
    write_canonical(rows, output_dir / CANONICAL_FILE)
    return rows


def run_daily(args) -> None:
    if not args.skip_fetch:
        market_args = ["--data-dir", str(args.data_dir)]
        if args.offline:
            market_args.append("--offline")
        market_args += ["update", "--lookback", str(args.lookback), "--report-every", "1"]
        if args.refresh:
            market_args.append("--refresh")
        marketpipe.main(market_args)
    rows = build_outputs(args.baseline, args.data_dir, args.output_dir)
    complete = sum(row.get("fii_buy_share") is not None for row in rows)
    latest = rows[-1]["trade_date"] if rows else None
    print(f"Built {len(rows):,} rows ({complete:,} complete); latest date: {latest}")
    print(args.output_dir / GROSS_FILE)
    print(args.output_dir / PERCENT_FILE)


def parser() -> argparse.ArgumentParser:
    root = Path(__file__).resolve().parents[1]
    result = argparse.ArgumentParser(description=__doc__)
    commands = result.add_subparsers(dest="command", required=True)
    daily = commands.add_parser("daily", help="Fetch recent actuals, merge, validate and export")
    daily.add_argument("--lookback", type=int, default=10)
    daily.add_argument("--baseline", type=Path, default=root / "data" / "baseline" / "historical_daily.csv")
    daily.add_argument("--data-dir", type=Path, default=root / "data" / "runtime")
    daily.add_argument("--output-dir", type=Path, default=root / "outputs")
    daily.add_argument("--offline", action="store_true")
    daily.add_argument("--skip-fetch", action="store_true")
    daily.add_argument("--refresh", action="store_true")
    return result


def main(argv=None) -> None:
    args = parser().parse_args(argv)
    if args.command == "daily":
        if args.lookback < 1:
            raise ValueError("lookback must be positive")
        run_daily(args)


if __name__ == "__main__":
    main()
