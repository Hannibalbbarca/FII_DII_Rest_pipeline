"""Convert the existing turnover-share workbook into the canonical baseline CSV."""

from __future__ import annotations

import argparse
import csv
from pathlib import Path

from openpyxl import load_workbook


FIELDS = [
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


def text(value):
    return "" if value is None else value


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("workbook", type=Path)
    parser.add_argument("output", type=Path)
    args = parser.parse_args()

    book = load_workbook(args.workbook, data_only=True, read_only=True)
    sheet = book["Daily inputs"]
    rows = []
    for values in sheet.iter_rows(min_row=8, values_only=True):
        if not values[0]:
            continue
        day = values[0]
        if hasattr(day, "date"):
            day = day.date()
        rows.append(
            {
                "trade_date": day.isoformat(),
                "nse_turnover_crore": text(values[1]),
                "bse_turnover_crore": text(values[2]),
                "msei_turnover_crore": "",
                "total_turnover_crore": text(values[3]),
                "fii_buy_crore": text(values[4]),
                "fii_sell_crore": text(values[5]),
                "dii_buy_crore": text(values[6]),
                "dii_sell_crore": text(values[7]),
                "turnover_scope": "NSE+BSE",
                "flow_source": text(values[11]),
                "turnover_source": "Existing verified exchange-turnover baseline",
                "data_status": "complete" if all(values[i] is not None for i in range(1, 8)) else "incomplete",
            }
        )

    args.output.parent.mkdir(parents=True, exist_ok=True)
    with args.output.open("w", newline="", encoding="utf-8-sig") as stream:
        writer = csv.DictWriter(stream, fieldnames=FIELDS)
        writer.writeheader()
        writer.writerows(rows)
    print(f"Wrote {len(rows):,} baseline rows to {args.output}")


if __name__ == "__main__":
    main()
