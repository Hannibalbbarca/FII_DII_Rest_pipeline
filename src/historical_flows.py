"""Fetch archived monthly gross FII/DII cash-market activity."""

from __future__ import annotations

import argparse
import csv
from datetime import date, datetime
from html.parser import HTMLParser
from pathlib import Path
import time
import urllib.request


URL = (
    "https://www.moneycontrol.com/techmvc/responsive/fiidii/monthly"
    "?month={month}&year={year}&section=cash&sub_section="
)

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/141.0.0.0 Safari/537.36",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9",
    "Referer": "https://www.moneycontrol.com/stocks/marketstats/fii_dii_activity/index.php",
    "Sec-Fetch-Dest": "document",
    "Sec-Fetch-Mode": "navigate",
    "Sec-Fetch-Site": "same-origin",
}


class TableParser(HTMLParser):
    def __init__(self):
        super().__init__()
        self.rows: list[list[str]] = []
        self.row: list[str] | None = None
        self.cell: list[str] | None = None

    def handle_starttag(self, tag, attrs):
        if tag == "tr":
            self.row = []
        elif tag in ("td", "th") and self.row is not None:
            self.cell = []

    def handle_data(self, data):
        if self.cell is not None:
            self.cell.append(data)

    def handle_endtag(self, tag):
        if tag in ("td", "th") and self.cell is not None and self.row is not None:
            self.row.append(" ".join("".join(self.cell).split()))
            self.cell = None
        elif tag == "tr" and self.row is not None:
            self.rows.append(self.row)
            self.row = None


def amount(value: str) -> float:
    return float(value.replace(",", "").strip())


def parse_month(content: str) -> list[dict]:
    parser = TableParser()
    parser.feed(content)
    result = []
    for cells in parser.rows:
        if len(cells) != 7:
            continue
        try:
            day = datetime.strptime(cells[0], "%d-%b-%Y").date()
            fb, fs, fn, db, ds, dn = map(amount, cells[1:])
        except ValueError:
            continue
        if abs((fb - fs) - fn) > 0.051 or abs((db - ds) - dn) > 0.051:
            raise ValueError(f"Gross/net reconciliation failed on {day}")
        result.append(
            {
                "date": day.isoformat(),
                "fii_buy": fb,
                "fii_sell": fs,
                "dii_buy": db,
                "dii_sell": ds,
            }
        )
    if not result:
        raise ValueError("No dated FII/DII rows found in monthly response")
    return result


def fetch_month(year: int, month: int, timeout: float = 30) -> tuple[list[dict], str]:
    url = URL.format(year=year, month=month)
    request = urllib.request.Request(url, headers=HEADERS)
    with urllib.request.urlopen(request, timeout=timeout) as response:
        raw = response.read(2_000_001)
        if response.status != 200:
            raise ValueError(f"HTTP {response.status} for {year}-{month:02d}")
        content_type = response.headers.get("content-type", "")
        if "html" not in content_type.lower():
            raise ValueError(f"Unexpected content type for {year}-{month:02d}: {content_type}")
    return parse_month(raw.decode("utf-8", "replace")), url


def months(start: date, end: date):
    year, month = start.year, start.month
    while (year, month) <= (end.year, end.month):
        yield year, month
        if month == 12:
            year, month = year + 1, 1
        else:
            month += 1


def fetch_range(start: date, end: date, delay: float = 1.0) -> list[dict]:
    if start > end:
        raise ValueError("start must not exceed end")
    collected: dict[str, dict] = {}
    for index, (year, month) in enumerate(months(start, end)):
        if index:
            time.sleep(delay)
        rows, source = fetch_month(year, month)
        for row in rows:
            day = date.fromisoformat(row["date"])
            if start <= day <= end:
                candidate = {**row, "source": source}
                previous = collected.get(row["date"])
                if previous and any(previous[key] != candidate[key] for key in ("fii_buy", "fii_sell", "dii_buy", "dii_sell")):
                    raise ValueError(f"Conflicting duplicate institutional row: {row['date']}")
                collected[row["date"]] = candidate
    return [collected[key] for key in sorted(collected)]


def write_csv(rows: list[dict], path: Path) -> None:
    fields = ["date", "fii_buy", "fii_sell", "dii_buy", "dii_sell", "source"]
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_suffix(path.suffix + ".tmp")
    with temporary.open("w", encoding="utf-8-sig", newline="") as stream:
        writer = csv.DictWriter(stream, fieldnames=fields)
        writer.writeheader()
        writer.writerows(rows)
    temporary.replace(path)


def main(argv=None) -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--start", type=date.fromisoformat, required=True)
    parser.add_argument("--end", type=date.fromisoformat, required=True)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--delay", type=float, default=1.0)
    args = parser.parse_args(argv)
    rows = fetch_range(args.start, args.end, args.delay)
    write_csv(rows, args.output)
    print(f"Fetched {len(rows):,} institutional dates to {args.output}")


if __name__ == "__main__":
    main()
