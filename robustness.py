"""Robustness checks (spec section 10): do the conclusions survive when the
model's assumptions change?

Each check re-runs all four scenarios (seeds 0..N-1) with ONE setting changed
from the default, and compares against a baseline run with the same seeds.

Usage:
    python robustness.py                    # 100 games per setting, all checks
    python robustness.py --games 50 --checks reserve_factor,players

Writes to results/robustness/:
    metrics.csv    mean of each key metric per check / setting / scenario
    rankings.csv   scenario ranking per metric, and whether it matches baseline
    claims.csv     whether each headline conclusion still holds (Mann-Whitney)
    games.csv      every game of every setting (per-game results)
"""
from __future__ import annotations

import argparse
import os
import warnings
from typing import Dict, List, Tuple

import pandas as pd
from scipy.stats import mannwhitneyu

from config import SCENARIOS, Config
from run_experiments import run_games

# (check, setting label, config changes). The default value of each parameter
# is covered by the shared baseline run, so only the alternatives are listed.
CHECKS: List[Tuple[str, str, Dict]] = [
    ("reserve_factor", "RESERVE_FACTOR = 0.5", {"reserve_factor": 0.5}),
    ("reserve_factor", "RESERVE_FACTOR = 1.5", {"reserve_factor": 1.5}),
    ("min_reserve", "MIN_RESERVE = 75", {"min_reserve": 75.0}),
    ("min_reserve", "MIN_RESERVE = 300", {"min_reserve": 300.0}),
    ("players", "2 players", {"n_players": 2}),
    ("players", "6 players", {"n_players": 6}),
    ("starting_cash", "Starting cash $750", {"starting_cash": 750}),
    ("starting_cash", "Starting cash $3,000", {"starting_cash": 3000}),
    ("stagflation", "Stagflation 13.5%/yr (1980 peak)", {"stag_annual_rate": 0.135}),
    ("stagflation", "Stagflation unemployment 20%", {"stag_unemployment": 0.20}),
    ("stagflation", "Stagflation 13.5%/yr + 20% unemployment",
     {"stag_annual_rate": 0.135, "stag_unemployment": 0.20}),
    ("hyperinflation", "Hyperinflation 100%/month", {"hyper_monthly_rate": 1.0}),
    ("adjust_speed", "ADJUST_SPEED = 0.05", {"adjust_speed": 0.05}),
    ("adjust_speed", "ADJUST_SPEED = 0.25", {"adjust_speed": 0.25}),
    ("board", "No railroads/utilities (23 spaces)", {"include_rail_util": False}),
    ("build_rule", "BUILD_RULE = full_set", {"build_rule": "full_set"}),
]
BASELINE = ("baseline", "Default settings", {})

# Metrics used for rankings. End-of-game bankruptcy rate and Gini are 0.75 in
# every scenario (one winner of 4), so month 6 is used for those two.
# Every ranking lists the HIGHEST value first, so ">" always means "more than".
RANK_METRICS = [
    ("bankruptcy_rate_m6", "Bankruptcy rate (month 6)"),
    ("final_mean_real_net_worth", "Final real net worth"),
    ("gini_m6", "Gini (month 6)"),
]
SUMMARY_METRICS = ["bankruptcy_rate_m6", "bankruptcy_rate_m12", "mean_real_net_worth_m6",
                   "mean_real_net_worth_m12", "final_mean_real_net_worth", "gini_m6", "gini_m12",
                   "rounds_played"]

# Headline conclusions: (id, wording, metric, scenario, direction vs normal)
CLAIMS = [
    ("C1", "Hyperinflation lowers real net worth", "final_mean_real_net_worth", "hyperinflation", "lower"),
    ("C2", "Monetary expansion raises real net worth", "final_mean_real_net_worth", "expansion", "higher"),
    ("C3", "Stagflation lowers real net worth", "final_mean_real_net_worth", "stagflation", "lower"),
    ("C4", "Hyperinflation raises bankruptcy by month 6", "bankruptcy_rate_m6", "hyperinflation", "higher"),
    ("C5", "Hyperinflation raises inequality by month 6", "gini_m6", "hyperinflation", "higher"),
]
SHORT = {"normal": "N", "expansion": "E", "stagflation": "S", "hyperinflation": "H"}


def measured_rounds_per_lap(cfg: Config, games: int) -> int:
    """For a changed board, measure rounds per lap in Normal and round it."""
    g, _ = run_games(["normal"], range(games), cfg)
    return max(1, int(round(g["avg_rounds_per_lap"].mean())))


def ranking(means: pd.Series) -> str:
    """Highest first, e.g. 'E > N > S > H'. Scenarios with equal means get '='."""
    s = means.sort_values(ascending=False, kind="stable")
    parts = [SHORT[s.index[0]]]
    for prev, cur in zip(s.index[:-1], s.index[1:]):
        parts.append(("= " if abs(s[prev] - s[cur]) < 1e-12 else "> ") + SHORT[cur])
    return " ".join(parts)


def claim_status(games: pd.DataFrame, metric: str, scenario: str, direction: str) -> Tuple[str, float, float, float]:
    x = games.loc[games["scenario"] == scenario, metric].astype(float)
    n = games.loc[games["scenario"] == "normal", metric].astype(float)
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        p = mannwhitneyu(x, n, alternative="two-sided").pvalue if x.nunique() + n.nunique() > 2 else 1.0
    diff = x.mean() - n.mean()
    right_way = diff < 0 if direction == "lower" else diff > 0
    if right_way and p < 0.05:
        status = "Holds"
    elif right_way:
        status = "Same direction, not significant"
    elif diff == 0:
        status = "No difference"
    else:
        status = "Reversed" if p < 0.05 else "Reversed, not significant"
    return status, x.mean(), n.mean(), p


def run(n_games: int, which: List[str] | None, out_dir: str) -> None:
    checks = [BASELINE] + [c for c in CHECKS if which is None or c[0] in which]
    metric_rows, rank_rows, claim_rows, all_games = [], [], [], []
    baseline_rank: Dict[str, str] = {}

    for check, label, changes in checks:
        cfg = Config(**changes)
        if changes.get("include_rail_util") is False:
            rpm = measured_rounds_per_lap(cfg, n_games)
            cfg = cfg.with_changes(rounds_per_month=rpm)
            label = f"{label}, {rpm} rounds/month (measured)"
        print(f"  {label} ...", flush=True)
        games, _ = run_games(SCENARIOS, range(n_games), cfg)
        all_games.append(games.assign(check=check, setting=label,
                                      rounds_per_month=cfg.rounds_per_month))

        means = games.groupby("scenario")[SUMMARY_METRICS].mean()
        for sc in SCENARIOS:
            metric_rows.append({"check": check, "setting": label, "scenario": sc,
                                **means.loc[sc].to_dict()})

        row = {"check": check, "setting": label}
        for key, name in RANK_METRICS:
            r = ranking(means[key])
            row[name] = r
            if check == "baseline":
                baseline_rank[name] = r
            row[f"{name}: same as baseline?"] = "Yes" if r == baseline_rank[name] else "No"
        rank_rows.append(row)

        for cid, text, metric, sc, direction in CLAIMS:
            status, m_sc, m_n, p = claim_status(games, metric, sc, direction)
            claim_rows.append({"check": check, "setting": label, "claim_id": cid, "claim": text,
                               "metric": metric, "scenario_mean": m_sc, "normal_mean": m_n,
                               "p_value": p, "status": status})

    os.makedirs(out_dir, exist_ok=True)
    metrics = pd.DataFrame(metric_rows)
    ranks = pd.DataFrame(rank_rows)
    claims = pd.DataFrame(claim_rows)
    metrics.to_csv(os.path.join(out_dir, "metrics.csv"), index=False)
    ranks.to_csv(os.path.join(out_dir, "rankings.csv"), index=False)
    claims.to_csv(os.path.join(out_dir, "claims.csv"), index=False)
    pd.concat(all_games, ignore_index=True).to_csv(os.path.join(out_dir, "games.csv"), index=False)

    pd.set_option("display.width", 250)
    pd.set_option("display.max_colwidth", 60)
    print("\nScenario rankings, highest value first (N=Normal, E=Expansion, S=Stagflation, H=Hyperinflation)")
    print(ranks.drop(columns="check").to_string(index=False))
    print("\nDo the headline conclusions hold?")
    table = claims.pivot(index="setting", columns="claim_id", values="status")
    table = table.reindex(ranks["setting"])
    print(table.to_string())
    print("\n" + "\n".join(f"  {cid}: {text}" for cid, text, *_ in CLAIMS))
    print(f"\nWrote metrics.csv, rankings.csv, claims.csv to {out_dir}/")


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--games", type=int, default=100, help="games per scenario per setting")
    ap.add_argument("--checks", default="all",
                    help="'all' or comma list of: " + ", ".join(sorted({c[0] for c in CHECKS})))
    ap.add_argument("--out", default=os.path.join("results", "robustness"))
    args = ap.parse_args()
    which = None if args.checks == "all" else [c.strip() for c in args.checks.split(",")]
    run(args.games, which, args.out)
