"""Reconstruct historical exchange turnover and institutional flows."""

from __future__ import annotations

import argparse
from datetime import date
from pathlib import Path

from fii_dii_pipeline import build_outputs
from historical_flows import fetch_range, write_csv
import marketpipe


def main(argv=None) -> None:
    root = Path(__file__).resolve().parents[1]
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--start", type=date.fromisoformat, required=True)
    parser.add_argument("--end", type=date.fromisoformat, required=True)
    parser.add_argument("--data-dir", type=Path, default=root / "data" / "recovery")
    parser.add_argument("--output-dir", type=Path, default=root / "outputs" / "recovery")
    parser.add_argument("--delay", type=float, default=1.0)
    args = parser.parse_args(argv)
    if args.start > args.end:
        raise ValueError("start must not exceed end")

    flow_file = args.data_dir / "historical_fii_dii.csv"
    flows = fetch_range(args.start, args.end, args.delay)
    write_csv(flows, flow_file)

    marketpipe.main(
        [
            "--data-dir", str(args.data_dir),
            "backfill", "--start", args.start.isoformat(), "--end", args.end.isoformat(),
            "--report-every", "20", "--probe-all",
        ]
    )
    marketpipe.main(
        [
            "--data-dir", str(args.data_dir),
            "import-institutions", str(flow_file),
            "--source", "Moneycontrol monthly FII/DII cash archive",
        ]
    )
    rows = build_outputs(args.data_dir / "no-baseline.csv", args.data_dir, args.output_dir)
    complete = sum(row.get("fii_buy_share") is not None for row in rows)
    print(f"Recovery build complete: {len(rows):,} rows, {complete:,} complete")


if __name__ == "__main__":
    main()
