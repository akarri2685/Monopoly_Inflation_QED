"""Run the experiment: N games per scenario, same seeds in every scenario.

Examples:
    python run_experiments.py                                # 250 games x 4 scenarios -> results/
    python run_experiments.py --games 50 --scenarios normal,hyperinflation
    python run_experiments.py --verbose --scenario stagflation --seed 3

Outputs (in --out):
    games.csv       one row per game per scenario
    timeseries.csv  one row per player per month checkpoint (long format)
    config.json     the exact settings used, for reproducibility
    all_games.xlsx  readable workbook: every game per scenario + averages
"""
from __future__ import annotations

import argparse
import json
import os
import sys
import time
from concurrent.futures import ProcessPoolExecutor
from dataclasses import asdict
from typing import Iterable, List, Sequence, Tuple

import pandas as pd

from config import SCENARIOS, Config
from export_workbook import build_workbook
from game import Game, GameResult


def _run_one(args: Tuple[str, int, Config]) -> GameResult:
    scenario, seed, cfg = args
    return Game(scenario, seed, cfg).run()


def run_games(scenarios: Sequence[str], seeds: Iterable[int], cfg: Config,
              workers: int | None = None) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """Run every (scenario, seed) pair, in parallel. Each game depends only on
    its own seed, so results are identical however the work is split."""
    tasks = [(sc, s, cfg) for sc in scenarios for s in seeds]
    if workers == 1:
        results: List[GameResult] = [_run_one(t) for t in tasks]
    else:
        with ProcessPoolExecutor(max_workers=workers) as pool:
            results = list(pool.map(_run_one, tasks, chunksize=8))
    games = pd.DataFrame([r.summary for r in results])
    ts = pd.DataFrame([row for r in results for row in r.timeseries])
    return games, ts


def parse_scenarios(text: str) -> List[str]:
    if text == "all":
        return list(SCENARIOS)
    names = [s.strip() for s in text.split(",") if s.strip()]
    bad = [s for s in names if s not in SCENARIOS]
    if bad:
        sys.exit(f"Unknown scenario(s): {bad}. Choose from {list(SCENARIOS)} or 'all'.")
    return names


def config_from_args(args: argparse.Namespace) -> Config:
    changes = {}
    for field in ("rounds_per_month", "max_rounds", "build_rule"):
        value = getattr(args, field)
        if value is not None:
            changes[field] = value
    return Config(**changes)


def print_overview(games: pd.DataFrame, cfg: Config) -> None:
    pd.set_option("display.width", 200)
    cols = {"bankruptcy_rate": "bankr_end", "final_gini": "gini_end",
            "final_mean_real_net_worth": "realNW_end", "rounds_played": "rounds"}
    for m in cfg.horizon_months:
        cols.update({f"bankruptcy_rate_m{m}": f"bankr_m{m}",
                     f"mean_real_net_worth_m{m}": f"realNW_m{m}",
                     f"gini_m{m}": f"gini_m{m}"})
    cols = {k: v for k, v in cols.items() if k in games}
    table = games.groupby("scenario", sort=False)[list(cols)].mean().rename(columns=cols)
    table["timeouts"] = games.groupby("scenario", sort=False)["end_reason"].apply(
        lambda s: (s == "timeout").mean())
    print("\nMeans by scenario (full statistics come from analysis.py):")
    print(table.round(3).to_string())

    if "normal" in set(games["scenario"]):
        lap = games.loc[games["scenario"] == "normal", "avg_rounds_per_lap"].mean()
        print(f"\nMeasured average rounds per lap (Normal): {lap:.2f} "
              f"(ROUNDS_PER_MONTH = {cfg.rounds_per_month})")


def main(argv: Sequence[str] | None = None) -> None:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--games", type=int, default=250, help="games per scenario (seeds 0..N-1)")
    ap.add_argument("--scenarios", default="all", help="'all' or a comma list")
    ap.add_argument("--out", default="results", help="output folder")
    ap.add_argument("--workers", type=int, default=None, help="parallel processes (default: all cores)")
    ap.add_argument("--rounds-per-month", dest="rounds_per_month", type=int)
    ap.add_argument("--max-rounds", dest="max_rounds", type=int)
    ap.add_argument("--build-rule", dest="build_rule", choices=["any_owned", "full_set"])
    ap.add_argument("--verbose", action="store_true", help="play ONE game with a turn-by-turn log")
    ap.add_argument("--scenario", default="normal", help="scenario for --verbose")
    ap.add_argument("--seed", type=int, default=0, help="seed for --verbose")
    args = ap.parse_args(argv)
    cfg = config_from_args(args)

    if args.verbose:
        res = Game(args.scenario, args.seed, cfg, verbose=True, check_invariants=True).run()
        print()
        for k, v in res.summary.items():
            print(f"{k:>30}: {v}")
        return

    scenarios = parse_scenarios(args.scenarios)
    t0 = time.time()
    print(f"Running {args.games} games x {len(scenarios)} scenarios ...", flush=True)
    games, ts = run_games(scenarios, range(args.games), cfg, args.workers)
    print(f"Done in {time.time() - t0:.1f}s")

    os.makedirs(args.out, exist_ok=True)
    games.to_csv(os.path.join(args.out, "games.csv"), index=False)
    ts.to_csv(os.path.join(args.out, "timeseries.csv"), index=False)
    with open(os.path.join(args.out, "config.json"), "w") as f:
        json.dump({"config": asdict(cfg), "scenarios": scenarios, "games": args.games}, f, indent=2)
    print(f"Wrote {len(games)} games and {len(ts)} time-series rows to {args.out}/")
    print(f"Wrote {build_workbook(args.out)}")
    print_overview(games, cfg)


if __name__ == "__main__":
    main()
