# Purpose: command-line export of the fictional RTR or interval snapshot (Windows-1252, like the CMS export)
# Version: v03
import argparse
from pathlib import Path

from reports import exportIntervalCsv, exportRtrCsv, runIntervalSnapshot, runSnapshot

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Write a fictional CMS export CSV.")
    parser.add_argument("output", type=Path, help="CSV file to write (overwritten if it exists)")
    parser.add_argument("--report", choices=("rtr", "interval"), default="rtr",
                        help="rtr = day so far per split (default); interval = per 30-minute interval")
    parser.add_argument("--seed", type=int, default=42, help="repeatable random seed (default 42)")
    parser.add_argument("--time", default="10:15:00", help="snapshot time HH:MM:SS, 08:00:00 to 20:00:00")
    parser.add_argument("--date", default="2026-06-01", help="ROW_DATE for the interval report, YYYY-MM-DD")
    parser.add_argument("--splits", help='SPLIT(S) property, for example "1053;1324" (default: all splits)')
    args = parser.parse_args()
    properties = {"SPLIT(S)": args.splits} if args.splits is not None else None
    try:
        if args.report == "interval":
            rows = runIntervalSnapshot(args.seed, args.time, args.date, properties)
            text = exportIntervalCsv(rows)
        else:
            rows = runSnapshot(args.seed, args.time, properties)
            text = exportRtrCsv(rows)
    except ValueError as error:
        parser.error(str(error))
    args.output.write_bytes(text.encode("cp1252"))
    print(f"Wrote {len(rows)} {args.report} rows at {args.time} (seed {args.seed}) to {args.output}")
