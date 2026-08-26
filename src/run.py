"""
run.py -- CLI entry point for the pipeline.

Usage examples:
    python src/run.py                           # defaults: 180s limit, outputs/
    python src/run.py --time-limit 1800         # 30-minute solve
    python src/run.py --output-dir results/     # custom output folder
    python src/run.py --relax                   # LP relaxation (no integers)
    python src/run.py --quiet                   # suppress solver log
"""

import argparse
import os
import sys

import pulp
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from data_io import load_instance, write_output
from model import solve


def main():
    parser = argparse.ArgumentParser(
        description="Solve the production-planning MILP and export Master_Production_Plan.xlsx",
    )
    parser.add_argument(
        "--time-limit", type=int, default=180,
        help="Solver time limit in seconds (default: 180)",
    )
    parser.add_argument(
        "--data-dir", type=str, default=None,
        help="Path to data/ directory (default: ../data relative to src/)",
    )
    parser.add_argument(
        "--output-dir", type=str, default=None,
        help="Path to output directory (default: ../outputs relative to src/)",
    )
    parser.add_argument(
        "--relax", action="store_true",
        help="Solve the LP relaxation instead of the full MILP",
    )
    parser.add_argument(
        "--quiet", action="store_true",
        help="Suppress solver log output",
    )
    args = parser.parse_args()

    data_kwargs = {}
    if args.data_dir:
        data_kwargs["data_dir"] = args.data_dir
    data = load_instance(**data_kwargs)
    print(f"Loaded instance: {len(data.ITEMS)} items, {len(data.STATIONS)} stations, T={data.T} weeks")

    prob, variables, data = solve(
        data=data, 
        time_limit=args.time_limit,
        verbose=not args.quiet,
        relax=args.relax 
    )

    output_kwargs = {}
    if args.output_dir:
        output_kwargs["output_dir"] = args.output_dir

    if prob.status in (pulp.LpStatusOptimal, pulp.LpStatusNotSolved) and prob.objective is not None:
        write_output(prob, variables, data, **output_kwargs)
    else:
        print(f"[ERROR] Cannot write output. Solver finished with status: {pulp.LpStatus[prob.status]}")


if __name__ == "__main__":
    main()