"""Command-line entry point for garmin-export-visualizer."""

import argparse
from datetime import datetime
from pathlib import Path
import sqlite3
import sys
from tempfile import TemporaryDirectory
from time import perf_counter
import zipfile
from zoneinfo import ZoneInfo, ZoneInfoNotFoundError

import fitdecode

from . import PROJECT_NAME
from .fit import decode
from .heart import HeartStore
from .metrics import DeviceClock, Metrics, UTC
from .sources import Report, discover

INPUT_ERRORS = (OSError, ValueError, EOFError, RuntimeError, NotImplementedError, zipfile.BadZipFile)
FIT_ERRORS = INPUT_ERRORS + (fitdecode.FitError, AssertionError, IndexError, TypeError)


def parse_args(argv):
    parser = argparse.ArgumentParser(
        prog="python -m garmin_health_export",
        description=f"{PROJECT_NAME} creates an editable Excel workbook from a local Garmin Connect export.",
    )
    parser.add_argument("--input", required=True, type=Path, help="Garmin export folder or original ZIP")
    parser.add_argument("--output", type=Path, default=Path("garmin_health.xlsx"),
                        help="output workbook (default: ./garmin_health.xlsx)")
    parser.add_argument("--timezone", metavar="IANA", help="display timestamps in this zone, e.g. America/Chicago")
    parser.add_argument("--hr-detail-days", type=int, default=30,
                        help="latest 24-hour periods of raw heart rate to include (default: 30, 0 disables)")
    args = parser.parse_args(argv)
    if not args.input.exists() or not (args.input.is_dir() or args.input.is_file()):
        parser.error("--input must be an existing directory or Garmin ZIP")
    if args.input.is_file() and not zipfile.is_zipfile(args.input):
        parser.error("a file supplied to --input must be a readable ZIP")
    if args.output.suffix.lower() != ".xlsx":
        parser.error("--output must end in .xlsx")
    if args.input.resolve() == args.output.resolve():
        parser.error("--input and --output must be different files")
    if not 0 <= args.hr_detail_days <= 36500:
        parser.error("--hr-detail-days must be between 0 and 36500")
    try:
        args.zone = ZoneInfo(args.timezone) if args.timezone else None
    except (ZoneInfoNotFoundError, ValueError):
        parser.error("unknown IANA time zone: use a name such as America/Chicago")
    return args


def scan(root, output, scratch, store, report):
    metrics = Metrics()
    seen = set()
    for source in discover(root, scratch, report, {output}):
        if source.kind == "fit":
            report.counts["fit_inspected"] += 1
            try:
                blocks = decode(source, seen, report)
            except FIT_ERRORS as error:
                report.failed(source, error)
                continue
            for block in blocks:
                store.add(block)
            if report.counts["fit_inspected"] % 2000 == 0:
                print(f"Inspected {report.counts['fit_inspected']:,} FIT files …", flush=True)
        else:
            report.counts[f"{source.kind}_chunks"] += 1
            try:
                metrics.import_source(source, report)
            except INPUT_ERRORS as error:
                report.failed(source, error)
    return metrics


def diagnostics(report, store):
    c = report.counts
    print(f"Read {c['archives']:,} ZIP archives and {c['fit_inspected']:,} FIT files "
          f"({c['fit_with_hr']:,} heart-rate bearing).")
    print(f"Selected {c['Workout_selected']:,} workout and {c['Non-workout_selected']:,} non-workout HR samples.")
    for category, bounds in store.bounds.items():
        first, last = (datetime.fromtimestamp(t, UTC).strftime("%Y-%m-%d") for t in bounds)
        common = ", ".join(f"{gap}s ({count:,})" for gap, count in store.cadence(category).most_common(3))
        print(f"{category} HR UTC coverage {first} to {last}. Most common eligible gaps {common or 'none'}.")
    for warning in report.notices:
        print(f"Warning: {warning}", file=sys.stderr)
    for sample in report.examples:
        print(f"Skipped {sample}", file=sys.stderr)
    total = sum(count for name, count in c.items() if name.endswith("_errors"))
    if total > len(report.examples):
        print(f"Additional skipped items: {total - len(report.examples):,}", file=sys.stderr)


def main(argv=None):
    args = parse_args(argv)
    start = perf_counter()
    report = Report()
    output = args.output.resolve()
    print("Scanning the local Garmin export. Large FIT archives can take a few minutes.", flush=True)
    try:
        output.parent.mkdir(parents=True, exist_ok=True)
        with TemporaryDirectory(prefix=".garmin-", dir=output.parent) as scratch:
            store = HeartStore(Path(scratch) / "samples.sqlite", report)
            try:
                metrics = scan(args.input.resolve(), output, scratch, store, report)
                print("Merging timestamps and calculating daily coverage …", flush=True)
                clock = DeviceClock(args.zone, metrics.offset_windows)
                store.summarize(metrics, clock)
                from .workbook import write_workbook
                write_workbook(output, scratch, metrics, clock, store, report, args.hr_detail_days)
                diagnostics(report, store)
            finally:
                store.close()
    except (OSError, sqlite3.Error, ValueError) as error:
        print(f"Export failed: {error}", file=sys.stderr)
        return 1
    print(f"Wrote {output} ({output.stat().st_size / 1024**2:.2f} MiB, {perf_counter() - start:.1f}s).")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
