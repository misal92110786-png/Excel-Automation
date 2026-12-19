"""Apply a saved recipe to every Excel/CSV file in a folder.

Examples
  python run_batch.py recipes\monthly.json --input incoming --output done
  python run_batch.py recipes\monthly.json --input incoming --output done --merge
  python run_batch.py recipes\monthly.json --input incoming --output done --watch
"""
import argparse
import sys
import time
from pathlib import Path

import core

EXT = {".xlsx", ".xls", ".csv"}


def candidates(folder):
    return [p for p in sorted(Path(folder).iterdir())
            if p.suffix.lower() in EXT and not p.name.startswith("~$") and not p.stem.endswith("_processed")]


def run(files, steps, out_dir, args):
    out_dir.mkdir(parents=True, exist_ok=True)
    sheet = args.sheet if args.sheet is not None else 0
    res = core.process_files([(p.name, p) for p in files], steps, args.merge, args.header_row - 1,
                             sheet, args.totals)
    for r in res:
        if r["ok"]:
            (out_dir / r["output_name"]).write_bytes(r["data"])
            print(f"OK    {r['name']} -> {r['output_name']} ({r['rows']:,} rows)", flush=True)
        else:
            print(f"FAIL  {r['name']}: {r['message']}", file=sys.stderr, flush=True)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("recipe")
    ap.add_argument("--input", required=True)
    ap.add_argument("--output", required=True)
    ap.add_argument("--merge", action="store_true", help="combine all files into one result")
    ap.add_argument("--totals", action="store_true", help="add a Total row with formulas")
    ap.add_argument("--watch", action="store_true", help="keep running and process new files")
    ap.add_argument("--interval", type=int, default=10, help="seconds between checks in --watch mode")
    ap.add_argument("--sheet", default=None, help="sheet name (default: first sheet)")
    ap.add_argument("--header-row", type=int, default=1)
    args = ap.parse_args()

    steps = core.load_recipe_file(args.recipe)
    in_dir, out_dir = Path(args.input), Path(args.output)
    if not in_dir.is_dir():
        sys.exit(f"Input folder not found: {in_dir}")

    if not args.watch:
        files = candidates(in_dir)
        if not files:
            sys.exit("No Excel/CSV files found in the input folder.")
        run(files, steps, out_dir, args)
        return

    print(f"Watching {in_dir} every {args.interval}s. Press Ctrl+C to stop.", flush=True)
    seen = {}
    while True:
        new = [p for p in candidates(in_dir) if seen.get(p) != p.stat().st_mtime]
        stable = []
        for p in new:                       # wait until a file stops changing (finished copying)
            m1 = p.stat().st_mtime
            time.sleep(1)
            if p.exists() and p.stat().st_mtime == m1:
                stable.append(p)
        if stable:
            run(candidates(in_dir) if args.merge else stable, steps, out_dir, args)
            for p in stable:
                seen[p] = p.stat().st_mtime
        time.sleep(args.interval)


if __name__ == "__main__":
    main()