"""Excel-backed weekly timetable optimizer for MOD.ETU.CAS."""

from __future__ import annotations

import argparse
from pathlib import Path

from optimizer import (
    build_and_solve_timetable,
    default_excel_path,
    export_csv,
    inspect_excel_workbook,
    load_from_excel,
    print_schedule,
)


def main() -> None:
    parser = argparse.ArgumentParser(
        description="MOD.ETU.CAS weekly timetable optimizer (Excel input)."
    )
    parser.add_argument(
        "--excel",
        type=Path,
        default=default_excel_path(),
        help="Path to the Excel input workbook (default: project master workbook).",
    )
    parser.add_argument(
        "--inspect",
        action="store_true",
        help="Print workbook sheets, row counts, and column headers.",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Load and validate workbook inputs without invoking the optimizer.",
    )
    parser.add_argument(
        "--specialty",
        type=str,
        default=None,
        help="Filter to one specialty-year ID (e.g., 2MIR-M1).",
    )
    parser.add_argument(
        "--no-saturday",
        action="store_true",
        help="Exclude Saturday from available weekly time slots.",
    )
    parser.add_argument(
        "--time-limit",
        type=int,
        default=60,
        help="Solver time limit in seconds (default: 60).",
    )
    parser.add_argument(
        "--solver",
        choices=("cbc", "gurobi"),
        default="cbc",
        help="Optimization solver (default: cbc).",
    )
    parser.add_argument(
        "--export-csv",
        type=Path,
        default=None,
        help="Write the solved timetable to a CSV file.",
    )
    args = parser.parse_args()

    if args.inspect:
        inspect_excel_workbook(args.excel)
        return

    data = load_from_excel(
        args.excel,
        specialty_filter=args.specialty,
        include_saturday=not args.no_saturday,
    )
    print(f"Mode: {data.mode}")
    print(
        f"Loaded: {len(data.sessions)} sessions, {len(data.rooms)} rooms, "
        f"{len(data.teachers)} teachers, {len(data.groups)} groups, "
        f"{len(data.timeslots)} weekly slots"
    )
    for warning in data.warnings:
        print(f"[warning] {warning}")

    if args.dry_run:
        return

    schedule = build_and_solve_timetable(
        data,
        time_limit_sec=args.time_limit,
        solver=args.solver,
    )
    print_schedule(schedule)
    if args.export_csv is not None:
        export_csv(schedule, args.export_csv)


if __name__ == "__main__":
    main()
