"""Statistics and graphs from a finished experiment (spec section 9).

Usage:
    python analysis.py                      # reads results/, writes into results/
    python analysis.py --results other_dir --max-month 36

Writes:
    summary.csv       per scenario x metric: n, mean, std, median, 95% bootstrap CI
    stats_tests.csv   Kruskal-Wallis across scenarios + Mann-Whitney vs Normal
    figures/*.png     the six graphs (200 dpi)
"""
from __future__ import annotations

import argparse
import json
import os
import warnings
from typing import Dict, List, Sequence, Tuple

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
import numpy as np  # noqa: E402
import pandas as pd  # noqa: E402
from matplotlib.ticker import FuncFormatter, LogLocator  # noqa: E402
from scipy.stats import kruskal, mannwhitneyu  # noqa: E402

from config import Config, next_price_index, scenario_params  # noqa: E402

N_BOOT = 2000
# Graphs are written for a middle-school audience by default: no confidence
# bands or error bars. `python analysis.py --show-ci` draws them.
SHOW_CI = False
BOOT_SEED = 12345
SCENARIOS = ["normal", "expansion", "stagflation", "hyperinflation"]
LABEL = {"normal": "Normal", "expansion": "Expansion",
         "stagflation": "Stagflation", "hyperinflation": "Hyperinflation"}
# Categorical slots 1-4 of the validated reference palette, fixed order (one
# colour per scenario in every graph). Three sit below 3:1 contrast on white,
# so every line/bar is also direct-labelled or in a legend.
COLOR = {"normal": "#257de0", "expansion": "#f47230",
         "stagflation": "#00b894", "hyperinflation": "#f2a600"}
TEXT = "#191919"
TEXT2 = "#666666"
GRID = "#e6e6e6"

# (column, label) - metrics summarised and tested
METRICS: List[Tuple[str, str]] = [
    ("bankruptcy_rate_m3", "Bankruptcy rate, month 3"),
    ("bankruptcy_rate_m6", "Bankruptcy rate, month 6"),
    ("bankruptcy_rate_m12", "Bankruptcy rate, month 12"),
    ("bankruptcy_rate", "Bankruptcy rate, game end"),
    ("mean_real_net_worth_m3", "Real net worth, month 3"),
    ("mean_real_net_worth_m6", "Real net worth, month 6"),
    ("mean_real_net_worth_m12", "Real net worth, month 12"),
    ("final_mean_real_net_worth", "Real net worth, game end"),
    ("final_mean_nominal_net_worth", "Nominal net worth, game end"),
    ("gini_m3", "Gini, month 3"),
    ("gini_m6", "Gini, month 6"),
    ("gini_m12", "Gini, month 12"),
    ("final_gini", "Gini, game end"),
    ("first_bankruptcy_round", "First bankruptcy (round)"),
    ("rounds_played", "Game duration (rounds)"),
    ("timed_out", "Share of games timed out"),
]


# ----------------------------------------------------------------- statistics

def bootstrap_ci(x: np.ndarray, n_boot: int = N_BOOT, seed: int = BOOT_SEED) -> Tuple[float, float]:
    """95% percentile bootstrap CI of the mean (fixed seed -> reproducible)."""
    x = np.asarray(x, dtype=float)
    if len(x) == 0:
        return (np.nan, np.nan)
    rng = np.random.default_rng(seed)
    means = x[rng.integers(0, len(x), size=(n_boot, len(x)))].mean(axis=1)
    lo, hi = np.percentile(means, [2.5, 97.5])
    return float(lo), float(hi)


def bootstrap_band(matrix: np.ndarray, n_boot: int = N_BOOT, seed: int = BOOT_SEED):
    """Mean and 95% CI per column of a (games x time) matrix. Uses one set of
    resamples (as multinomial weights) for every time point."""
    n = matrix.shape[0]
    rng = np.random.default_rng(seed)
    weights = rng.multinomial(n, np.full(n, 1 / n), size=n_boot) / n  # (n_boot, n)
    boots = weights @ matrix                                          # (n_boot, T)
    lo, hi = np.percentile(boots, [2.5, 97.5], axis=0)
    return matrix.mean(axis=0), lo, hi


def summarise(games: pd.DataFrame) -> pd.DataFrame:
    rows = []
    for key, label in METRICS:
        if key not in games:
            continue
        for sc in SCENARIOS:
            x = games.loc[games["scenario"] == sc, key].dropna().astype(float).to_numpy()
            if len(x) == 0:
                continue
            lo, hi = bootstrap_ci(x)
            rows.append({"metric": key, "label": label, "scenario": sc, "n": len(x),
                         "mean": x.mean(), "std": x.std(ddof=1) if len(x) > 1 else 0.0,
                         "median": float(np.median(x)), "ci_low": lo, "ci_high": hi})
    return pd.DataFrame(rows)


def holm(pvalues: Sequence[float]) -> List[float]:
    """Holm-Bonferroni adjustment (controls false positives across comparisons)."""
    p = np.asarray(pvalues, dtype=float)
    order = np.argsort(p)
    adj = np.empty_like(p)
    running = 0.0
    for rank, i in enumerate(order):
        running = max(running, (len(p) - rank) * p[i])
        adj[i] = min(1.0, running)
    return adj.tolist()


def significance_tests(games: pd.DataFrame, metrics=None) -> pd.DataFrame:
    rows = []
    for key, label in (metrics or METRICS):
        if key not in games or key == "timed_out":
            continue
        groups = {sc: games.loc[games["scenario"] == sc, key].dropna().astype(float).to_numpy()
                  for sc in SCENARIOS}
        if len(np.unique(np.concatenate(list(groups.values())))) <= 1:
            rows.append({"metric": key, "label": label, "test": "Kruskal-Wallis",
                         "comparison": "all 4 scenarios", "statistic": np.nan, "p_value": np.nan,
                         "p_holm": np.nan, "significant": False,
                         "note": "identical values in every scenario - no test possible"})
            continue
        stat, p = kruskal(*groups.values())
        rows.append({"metric": key, "label": label, "test": "Kruskal-Wallis",
                     "comparison": "all 4 scenarios", "statistic": stat, "p_value": p,
                     "p_holm": p, "significant": p < 0.05, "note": ""})
        pair_rows = []
        for sc in SCENARIOS[1:]:
            with warnings.catch_warnings():
                warnings.simplefilter("ignore")
                u, pu = mannwhitneyu(groups[sc], groups["normal"], alternative="two-sided")
            pair_rows.append({"metric": key, "label": label, "test": "Mann-Whitney U",
                              "comparison": f"{sc} vs normal", "statistic": u, "p_value": pu,
                              "note": ""})
        for r, padj in zip(pair_rows, holm([r["p_value"] for r in pair_rows])):
            r["p_holm"] = padj
            r["significant"] = padj < 0.05
        rows.extend(pair_rows)
    return pd.DataFrame(rows)


# ------------------------------------------------------------------- figures

def _style(ax, title: str, xlabel: str, ylabel: str, pad: float = 12) -> None:
    ax.set_title(title, loc="left", fontsize=13, color=TEXT, pad=pad, fontweight="bold")
    ax.set_xlabel(xlabel, color=TEXT2)
    ax.set_ylabel(ylabel, color=TEXT2)
    ax.grid(axis="y", color=GRID, linewidth=0.8)
    ax.set_axisbelow(True)
    for side in ("top", "right"):
        ax.spines[side].set_visible(False)
    for side in ("left", "bottom"):
        ax.spines[side].set_color("#bbbbbb")
    ax.tick_params(colors=TEXT2)


def _subtitle(fig, text: str) -> None:
    fig.text(0.01, 0.005, text, fontsize=8.5, color=TEXT2, ha="left", va="bottom", wrap=True)


def _legend_above(ax) -> None:
    """One-row legend between the title and the plot, clear of the data."""
    ax.legend(frameon=False, ncol=len(ax.get_lines()), loc="lower left",
              bbox_to_anchor=(0, 1.0), borderaxespad=0.2, handlelength=1.6)


def _direct_labels(ax, ends: Dict[str, float], x: float, log: bool = False) -> None:
    """Label each line at its right end. Labels are spread apart so they don't
    collide (kept inside the plot height); a thin leader joins a label to its
    line whenever it had to move."""
    items = sorted(ends.items(), key=lambda kv: kv[1])
    lo, hi = ax.get_ylim()
    to = np.log10 if log else (lambda v: v)
    frm = (lambda v: 10 ** v) if log else (lambda v: v)
    lo, hi = to(lo), to(hi)
    min_gap = (hi - lo) * 0.045
    ys = [to(y) for _, y in items]
    placed: List[float] = []
    for yy in ys:
        placed.append(max(yy, placed[-1] + min_gap) if placed else yy)
    overflow = placed[-1] - hi
    if overflow > 0:
        placed = [p - overflow for p in placed]
        for i in range(len(placed) - 2, -1, -1):  # keep the gaps after shifting down
            placed[i] = min(placed[i], placed[i + 1] - min_gap)
    x_text = x + (ax.get_xlim()[1] - ax.get_xlim()[0]) * 0.03
    for (sc, y), yy in zip(items, placed):
        moved = abs(yy - to(y)) > min_gap * 0.2
        ax.annotate(LABEL[sc], xy=(x, y), xytext=(x_text, frm(yy)), fontsize=9,
                    color=TEXT, va="center", annotation_clip=False,
                    arrowprops={"arrowstyle": "-", "color": "#999999", "lw": 0.7,
                                "shrinkA": 0, "shrinkB": 0} if moved else None)


def _money(v, _pos=None) -> str:
    return f"${v:,.0f}"


def per_game_series(ts: pd.DataFrame, value: str, how: str = "mean") -> Dict[str, pd.DataFrame]:
    """{scenario: games x months matrix} of the per-game mean (or the game-level value)."""
    if how == "mean":
        per_game = ts.groupby(["scenario", "seed", "month"])[value].mean()
    else:
        per_game = ts.groupby(["scenario", "seed", "month"])[value].first()
    out = {}
    for sc in SCENARIOS:
        if sc in per_game.index.get_level_values(0):
            out[sc] = per_game.loc[sc].unstack("month").sort_index(axis=1)
    return out


def fig_bankruptcy(summary: pd.DataFrame, horizons: List[int], path: str) -> None:
    fig, ax = plt.subplots(figsize=(9, 5.5))
    width = 0.8 / len(SCENARIOS)
    xs = np.arange(len(horizons))
    for k, sc in enumerate(SCENARIOS):
        sub = summary[(summary["scenario"] == sc)].set_index("metric")
        keys = [f"bankruptcy_rate_m{m}" for m in horizons]
        mean = sub.loc[keys, "mean"].to_numpy()
        err = (np.vstack([mean - sub.loc[keys, "ci_low"], sub.loc[keys, "ci_high"] - mean])
               if SHOW_CI else None)
        bars = ax.bar(xs + (k - 1.5) * width, mean, width, color=COLOR[sc], label=LABEL[sc],
                      edgecolor="white", linewidth=2, yerr=err, capsize=3,
                      error_kw={"ecolor": TEXT, "elinewidth": 1})
        if not SHOW_CI:
            ax.bar_label(bars, labels=[f"{v:.0%}" for v in mean], fontsize=8, color=TEXT2,
                         padding=2)
    ax.set_xticks(xs, [f"Month {m}" for m in horizons])
    ax.yaxis.set_major_formatter(FuncFormatter(lambda v, _: f"{v:.0%}"))
    _style(ax, "Share of players who went broke, by scenario", "",
           "Players bankrupt" + (" (95% CI)" if SHOW_CI else ""))
    ax.legend(frameon=False, ncol=4, loc="upper left")
    ax.set_ylim(0, max(0.8, ax.get_ylim()[1]))
    _subtitle(fig, "Average of 250 games per scenario, same dice in every scenario. At the end of "
                   "every game 3 of 4 players are broke, so we compare at months 3, 6 and 12.")
    fig.tight_layout(rect=(0, 0.03, 1, 1))
    fig.savefig(path, dpi=200)
    plt.close(fig)


def fig_over_time(series: Dict[str, pd.DataFrame], max_month: float, title: str,
                  ylabel: str, path: str, money: bool = False) -> None:
    fig, ax = plt.subplots(figsize=(9, 5.5))
    ends = {}
    for sc, mat in series.items():
        mat = mat.loc[:, mat.columns <= max_month]
        mean, lo, hi = bootstrap_band(mat.to_numpy(dtype=float))
        months = mat.columns.to_numpy(dtype=float)
        if SHOW_CI:
            ax.fill_between(months, lo, hi, color=COLOR[sc], alpha=0.18, linewidth=0)
        ax.plot(months, mean, color=COLOR[sc], linewidth=2, label=LABEL[sc])
        ends[sc] = mean[-1]
    ax.set_xlim(0, max_month)
    if money:
        ax.yaxis.set_major_formatter(FuncFormatter(_money))
    _style(ax, title, "Game month (4 rounds = 1 month)", ylabel, pad=30)
    _legend_above(ax)
    _direct_labels(ax, ends, max_month)
    _subtitle(fig, "Each line is the average of 250 games"
                   + ("; band = 95% bootstrap CI" if SHOW_CI else "")
                   + ". After a game ends, its final values are kept for the later months.")
    fig.tight_layout(rect=(0, 0.03, 0.9, 1))
    fig.savefig(path, dpi=200)
    plt.close(fig)


def fig_duration(games: pd.DataFrame, rpm: int, path: str) -> None:
    fig, ax = plt.subplots(figsize=(9, 5.5))
    data = [games.loc[games["scenario"] == sc, "rounds_played"].to_numpy() / rpm for sc in SCENARIOS]
    bp = ax.boxplot(data, patch_artist=True, widths=0.55, showfliers=True,
                    medianprops={"color": TEXT, "linewidth": 1.5},
                    flierprops={"marker": "o", "markersize": 4, "markerfacecolor": "none",
                                "markeredgecolor": TEXT2})
    ax.set_xticks(range(1, len(SCENARIOS) + 1), [LABEL[s] for s in SCENARIOS])
    for patch, sc in zip(bp["boxes"], SCENARIOS):
        patch.set_facecolor(COLOR[sc])
        patch.set_alpha(0.85)
        patch.set_edgecolor(TEXT2)
    for i, sc in enumerate(SCENARIOS, start=1):
        sub = games[games["scenario"] == sc]
        n_to = int((sub["end_reason"] == "timeout").sum())
        timeouts = sub.loc[sub["end_reason"] == "timeout", "rounds_played"] / rpm
        if len(timeouts):
            ax.scatter(np.full(len(timeouts), i), timeouts, marker="x", color=TEXT, zorder=3)
        ax.annotate(f"timeouts: {n_to}", xy=(i, 0), xytext=(0, -34), textcoords="offset points",
                    ha="center", fontsize=8.5, color=TEXT2, annotation_clip=False)
    _style(ax, "How long games last, by scenario", "", "Game length (months)")
    _subtitle(fig, "Box = middle 50% of games, line = median, circles = unusually long games. "
                   "Timeouts (300 rounds) would be marked x.")
    fig.tight_layout(rect=(0, 0.06, 1, 1))
    fig.savefig(path, dpi=200)
    plt.close(fig)


def fig_nominal_vs_real(nominal: Dict[str, pd.DataFrame], real: Dict[str, pd.DataFrame],
                        max_month: float, path: str) -> None:
    fig, axes = plt.subplots(2, 2, figsize=(11, 7.5))
    for ax, sc in zip(axes.flat, SCENARIOS):
        nom = nominal[sc].loc[:, nominal[sc].columns <= max_month]
        rea = real[sc].loc[:, real[sc].columns <= max_month]
        months = nom.columns.to_numpy(dtype=float)
        ax.plot(months, nom.mean().to_numpy(), color=COLOR[sc], linewidth=2,
                label="Dollars held (nominal)")
        ax.plot(months, rea.mean().to_numpy(), color=TEXT, linewidth=2, linestyle="--",
                label="What it can buy (real)")
        log = sc == "hyperinflation"
        if log:
            ax.plot(months, nom.median().to_numpy(), color=COLOR[sc], linewidth=1.2,
                    linestyle=":", label="Dollars held, median game")
            ax.set_yscale("log")
            ax.yaxis.set_major_locator(LogLocator(base=10))
        ax.yaxis.set_major_formatter(FuncFormatter(_money))
        _style(ax, LABEL[sc] + (" (log scale)" if log else ""), "Game month", "Average net worth")
        ax.set_xlim(0, max_month)
        if not log:
            ax.set_ylim(bottom=0)
        if sc == "normal":
            ax.annotate("Prices are fixed, so nominal = real", xy=(0.97, 0.06),
                        xycoords="axes fraction", ha="right", fontsize=8.5, color=TEXT2)
        ax.legend(frameon=False, fontsize=8.5, loc="upper left" if log else "lower right",
                  bbox_to_anchor=None if log else (1.0, 0.12))
    fig.suptitle("More money is not more wealth: nominal vs real net worth",
                 x=0.01, ha="left", fontsize=14, fontweight="bold", color=TEXT)
    _subtitle(fig, "Average of 250 games per scenario (broke players count as $0). Real wealth = "
                   "dollars held / price level = what the money can buy at starting prices.\n"
                   "Hyperinflation uses a log scale (each grid line is 10x the one below); one very "
                   "long game pulls its average up, so the median game is also shown.")
    fig.tight_layout(rect=(0, 0.05, 1, 0.96))
    fig.savefig(path, dpi=200)
    plt.close(fig)


def fig_price_index(cfg: Config, max_month: float, path: str) -> None:
    """The scheduled price-index path (identical in every game while it runs)."""
    rpm = cfg.rounds_per_month
    rounds = np.arange(0, int(max_month * rpm) + 1)
    fig, ax = plt.subplots(figsize=(9, 5.5))
    ends = {}
    for sc in SCENARIOS:
        sp = scenario_params(sc, cfg)
        pi, path_vals = 1.0, [1.0]
        for r in rounds[1:]:
            pi = next_price_index(pi, int(r), sp, cfg)
            path_vals.append(pi)
        vals = np.array(path_vals) * 100
        ax.plot(rounds / rpm, vals, color=COLOR[sc], linewidth=2, label=LABEL[sc])
        ends[sc] = vals[-1]
    ax.set_yscale("log")
    ax.yaxis.set_major_formatter(FuncFormatter(lambda v, _: f"{v:,.0f}"))
    ax.set_xlim(0, max_month)
    _style(ax, "Price level over time (log scale)", "Game month", "Price index (start = 100)", pad=30)
    _legend_above(ax)
    _direct_labels(ax, ends, max_month, log=True)
    _subtitle(fig, "Normal: fixed. Expansion: closes 10% of the gap to 2x each month. "
                   "Stagflation: +9%/year. Hyperinflation: +50%/month.")
    fig.tight_layout(rect=(0, 0.03, 0.9, 1))
    fig.savefig(path, dpi=200)
    plt.close(fig)


# --------------------------------------------------------------------- main

def load_config(results_dir: str) -> Config:
    path = os.path.join(results_dir, "config.json")
    if not os.path.exists(path):
        return Config()
    with open(path) as f:
        raw = json.load(f)["config"]
    for k, v in list(raw.items()):
        if isinstance(v, list):
            raw[k] = tuple(v)
    return Config(**raw)


def run(results_dir: str, max_month: float, show_ci: bool = False) -> None:
    global SHOW_CI
    SHOW_CI = show_ci
    cfg = load_config(results_dir)
    games = pd.read_csv(os.path.join(results_dir, "games.csv"))
    games["timed_out"] = (games["end_reason"] == "timeout").astype(float)
    ts = pd.read_csv(os.path.join(results_dir, "timeseries.csv"))
    horizons = [m for m in cfg.horizon_months if f"bankruptcy_rate_m{m}" in games]

    summary = summarise(games)
    summary.to_csv(os.path.join(results_dir, "summary.csv"), index=False)
    tests = significance_tests(games)
    tests.to_csv(os.path.join(results_dir, "stats_tests.csv"), index=False)

    fig_dir = os.path.join(results_dir, "figures")
    os.makedirs(fig_dir, exist_ok=True)
    real = per_game_series(ts, "real_net_worth")
    nominal = per_game_series(ts, "net_worth")
    gini = per_game_series(ts, "gini", how="first")
    fig_bankruptcy(summary, horizons, os.path.join(fig_dir, "1_bankruptcy_rate.png"))
    fig_over_time(real, max_month, "Average real net worth over time",
                  "Real net worth (starting-price $)",
                  os.path.join(fig_dir, "2_real_net_worth.png"), money=True)
    fig_over_time(gini, max_month, "Wealth inequality (Gini) over time",
                  "Gini coefficient (0 = equal, 0.75 = one player has all)",
                  os.path.join(fig_dir, "3_gini.png"))
    fig_duration(games, cfg.rounds_per_month, os.path.join(fig_dir, "4_game_duration.png"))
    fig_nominal_vs_real(nominal, real, max_month, os.path.join(fig_dir, "5_nominal_vs_real.png"))
    fig_price_index(cfg, max_month, os.path.join(fig_dir, "6_price_index.png"))

    print_report(summary, tests)
    print(f"\nWrote summary.csv, stats_tests.csv and 6 figures to {results_dir}/")


def print_report(summary: pd.DataFrame, tests: pd.DataFrame) -> None:
    pd.set_option("display.width", 200)
    view = summary.copy()
    view["value"] = view.apply(
        lambda r: f"{r['mean']:,.3f} [{r['ci_low']:,.3f}, {r['ci_high']:,.3f}]", axis=1)
    table = view.pivot(index="label", columns="scenario", values="value")
    table = table.reindex([lbl for _, lbl in METRICS if lbl in table.index])[SCENARIOS]
    print("Mean [95% bootstrap CI] by scenario")
    print(table.to_string())
    print("\nSignificance (Holm-adjusted p for comparisons with Normal)")
    t = tests.copy()
    t["p"] = t["p_holm"].map(lambda p: "n/a" if pd.isna(p) else f"{p:.2g}")
    print(t.pivot(index="label", columns="comparison", values="p")
           .reindex([lbl for _, lbl in METRICS if lbl in set(t["label"])]).to_string())


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--results", default="results")
    ap.add_argument("--max-month", type=float, default=24,
                    help="right edge of the over-time graphs (95%% of games end by ~month 21)")
    ap.add_argument("--show-ci", action="store_true",
                    help="draw 95%% confidence bands/error bars on the graphs")
    args = ap.parse_args()
    run(args.results, args.max_month, args.show_ci)
