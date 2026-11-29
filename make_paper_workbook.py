"""Build QED_Results.xlsx: one workbook with every result the paper needs.

Run after run_experiments.py, analysis.py and robustness.py:
    python make_paper_workbook.py

Sheets
    Read Me                   what the experiment is, how to read each sheet
    Question & Conclusions    research question, hypotheses, conclusions, limitations
    Key Results               averages per scenario (Excel formulas over 'Game Data'),
                              % difference vs Normal, 95% CIs, medians
    Full Statistics           every measure x scenario: N, mean, median, SD, min, max, 95% CI
    Significance              every test: Kruskal-Wallis + Mann-Whitney vs Normal, plain English
    Over Time                 month-by-month averages (months 0-75) + chart
    Graphs                    the six figures from analysis.py
    Robustness Summary        do the conclusions hold? rankings, claim details
    Robustness Averages       averages for every robustness setting (formulas over 'Robustness Data')
    Game Data                 all 1,000 main-experiment games, every column
    Robustness Data           all 6,800 robustness games, every column
    Settings                  exact parameters, and the list of robustness changes
"""
from __future__ import annotations

import json
import os
from typing import Dict, List, Tuple

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.drawing.image import Image
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from analysis import bootstrap_ci, load_config, significance_tests

RESULTS = "results"
OUT = "QED_Results.xlsx"

RESEARCH_QUESTION = ("How do monetary expansion, stagflation, and hyperinflation affect real "
                     "household net worth, insolvency, and wealth inequality relative to a "
                     "stable-price economy?")

FONT = "Arial"
SCEN = ["normal", "expansion", "stagflation", "hyperinflation"]
NAME = {"normal": "Normal", "expansion": "Monetary Expansion",
        "stagflation": "Stagflation", "hyperinflation": "Hyperinflation"}
MONEY = '$#,##0;-$#,##0;"-"'
PCT = "0.0%"
PCT_SIGNED = '+0.0%;-0.0%;0.0%'
DEC1 = "#,##0.0"
DEC2 = "#,##0.00"
DEC3 = "0.000"
INT = "#,##0"
TEXT = "@"

F_BODY = Font(name=FONT, size=10)
F_BOLD = Font(name=FONT, size=10, bold=True)
F_TITLE = Font(name=FONT, size=14, bold=True)
F_SECTION = Font(name=FONT, size=11, bold=True, color="1F3864")
F_NOTE = Font(name=FONT, size=9, italic=True, color="555555")
F_HEAD = Font(name=FONT, size=10, bold=True, color="FFFFFF")
FILL_HEAD = PatternFill("solid", fgColor="1F3864")
FILL_SUB = PatternFill("solid", fgColor="D9E1F2")
FILL_OK = PatternFill("solid", fgColor="E2EFDA")
FILL_MID = PatternFill("solid", fgColor="FFF2CC")
FILL_BAD = PatternFill("solid", fgColor="FCE4D6")
LINE = Border(bottom=Side(style="thin", color="BFBFBF"))
WRAP = Alignment(wrap_text=True, vertical="top")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
RIGHT = Alignment(horizontal="right")


# ------------------------------------------------------------------ helpers

def put(ws, row, col, value, font=F_BODY, fmt=None, fill=None, align=None, border=None):
    c = ws.cell(row=row, column=col, value=value)
    c.font = font
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    if align:
        c.alignment = align
    if border:
        c.border = border
    return c


def header_row(ws, row, labels, start_col=1, height=30):
    for i, lab in enumerate(labels):
        put(ws, row, start_col + i, lab, F_HEAD, fill=FILL_HEAD, align=CENTER)
    ws.row_dimensions[row].height = height


def widths(ws, values):
    for i, w in enumerate(values, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def py(v):
    if v is None or (isinstance(v, float) and np.isnan(v)):
        return None
    if isinstance(v, (bool, np.bool_)):
        return "Yes" if v else "No"
    return v.item() if hasattr(v, "item") else v


def fmt_p(p) -> str:
    if p is None or pd.isna(p):
        return "n/a"
    return "< 0.001" if p < 0.001 else f"{p:.3f}"


def wrap_paragraph(ws, row, text, font=F_BODY, col=1, span=2, chars=115):
    if span > 1:
        ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + span - 1)
    put(ws, row, col, text, font, align=WRAP)
    ws.row_dimensions[row].height = 14 * max(1, -(-len(text) // chars))
    return row + 1


# ------------------------------------------------------------ column catalog

def game_columns(horizons: List[int]) -> List[Tuple[str, str, str]]:
    """(data column, readable header, number format) for per-game sheets."""
    cols = [
        ("scenario_name", "Scenario", TEXT),
        ("seed", "Game #", INT),
        ("end_reason", "How it ended", TEXT),
        ("rounds_played", "Rounds played", INT),
        ("months_played", "Game length (months)", DEC2),
        ("winner_id", "Winner (player #)", "0"),
        ("n_bankrupt", "Players bankrupt", INT),
        ("bankruptcy_rate", "% bankrupt, game end", PCT),
        ("first_bankruptcy_round", "First bankruptcy (round)", INT),
        ("first_bankruptcy_month", "First bankruptcy (month)", DEC2),
        ("final_price_index", "Price index, game end", DEC2),
        ("final_total_cash", "Total cash, game end ($)", MONEY),
        ("final_mean_nominal_net_worth", "Nominal net worth, game end ($)", MONEY),
        ("final_mean_real_net_worth", "Real net worth, game end ($)", MONEY),
        ("final_gini", "Gini, game end", DEC3),
        ("properties_bought", "Properties bought", INT),
        ("houses_built", "Houses built", INT),
        ("unemployment_events", "Unemployment events", INT),
        ("avg_rounds_per_lap", "Rounds per lap", DEC2),
    ]
    for m in horizons:
        cols += [
            (f"bankruptcy_rate_m{m}", f"% bankrupt, month {m}", PCT),
            (f"mean_real_net_worth_m{m}", f"Real net worth, month {m} ($)", MONEY),
            (f"gini_m{m}", f"Gini, month {m}", DEC3),
            (f"price_index_m{m}", f"Price index, month {m}", DEC2),
            (f"game_over_m{m}", f"Game over by month {m}?", TEXT),
        ]
    return cols


def prepare_games(df: pd.DataFrame, rpm) -> pd.DataFrame:
    g = df.copy()
    g["scenario_name"] = g["scenario"].map(NAME)
    rpm_series = g["rounds_per_month"] if "rounds_per_month" in g else rpm
    g["months_played"] = g["rounds_played"] / rpm_series
    g["first_bankruptcy_month"] = g["first_bankruptcy_round"] / rpm_series
    g["order"] = g["scenario"].map({s: i for i, s in enumerate(SCEN)})
    return g


def write_table_sheet(ws, df: pd.DataFrame, cols) -> Dict[str, str]:
    header_row(ws, 1, [h for _, h, _ in cols], height=44)
    for r, row in enumerate(df.itertuples(index=False), start=2):
        rec = row._asdict()
        for c, (key, _, fmt) in enumerate(cols, start=1):
            put(ws, r, c, py(rec[key]), fmt=fmt)
    ws.freeze_panes = ws.cell(row=2, column=3)
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{len(df) + 1}"
    return {key: get_column_letter(i) for i, (key, _, _) in enumerate(cols, start=1)}


# --------------------------------------------------------------- data sheets

def sheet_game_data(wb, games, rpm, horizons):
    ws = wb.create_sheet("Game Data")
    g = prepare_games(games, rpm).sort_values(["order", "seed"])
    cols = game_columns(horizons)
    letters = write_table_sheet(ws, g, cols)
    widths(ws, [18, 8] + [13] * (len(cols) - 2))
    return letters, len(g) + 1


def sheet_robustness_data(wb, rgames, horizons):
    ws = wb.create_sheet("Robustness Data")
    g = prepare_games(rgames, None)
    setting_order = {s: i for i, s in enumerate(dict.fromkeys(rgames["setting"]))}
    g["setting_order"] = g["setting"].map(setting_order)
    g = g.sort_values(["setting_order", "order", "seed"])
    cols = [("setting", "Setting changed", TEXT)] + game_columns(horizons)
    letters = write_table_sheet(ws, g, cols)
    ws.freeze_panes = "D2"
    widths(ws, [34, 18, 8] + [13] * (len(cols) - 3))
    return letters, len(g) + 1, list(setting_order)


# ------------------------------------------------------------- Key Results

KEY_ROWS = [  # (label, data column, format)
    ("Real net worth, month 3 ($, starting prices)", "mean_real_net_worth_m3", MONEY),
    ("Real net worth, month 6", "mean_real_net_worth_m6", MONEY),
    ("Real net worth, month 12", "mean_real_net_worth_m12", MONEY),
    ("Real net worth, game end", "final_mean_real_net_worth", MONEY),
    ("Nominal net worth, game end ($ held)", "final_mean_nominal_net_worth", MONEY),
    ("% of players bankrupt, month 3", "bankruptcy_rate_m3", PCT),
    ("% of players bankrupt, month 6", "bankruptcy_rate_m6", PCT),
    ("% of players bankrupt, month 12", "bankruptcy_rate_m12", PCT),
    ("% of players bankrupt, game end", "bankruptcy_rate", PCT),
    ("First bankruptcy (month)", "first_bankruptcy_month", DEC2),
    ("Gini (inequality), month 3", "gini_m3", DEC3),
    ("Gini (inequality), month 6", "gini_m6", DEC3),
    ("Gini (inequality), month 12", "gini_m12", DEC3),
    ("Gini (inequality), game end", "final_gini", DEC3),
    ("Game length (months)", "months_played", DEC2),
    ("Price index, month 3 (start = 1)", "price_index_m3", DEC2),
    ("Price index, month 6", "price_index_m6", DEC2),
    ("Price index, month 12", "price_index_m12", DEC2),
    ("Properties bought per game", "properties_bought", DEC1),
    ("Houses built per game", "houses_built", DEC1),
    ("Unemployment events per game", "unemployment_events", DEC1),
    ("Rounds per lap", "avg_rounds_per_lap", DEC2),
]
PCT_DIFF_KEYS = ["mean_real_net_worth_m3", "mean_real_net_worth_m6", "mean_real_net_worth_m12",
                 "final_mean_real_net_worth", "final_mean_nominal_net_worth", "bankruptcy_rate_m6",
                 "bankruptcy_rate_m12", "gini_m6", "properties_bought", "houses_built"]


def sheet_key_results(wb, letters, last_row, games, rpm):
    ws = wb.create_sheet("Key Results")
    put(ws, 1, 1, "Key results by scenario", F_TITLE)
    put(ws, 2, 1, "250 games per scenario; every scenario uses the same dice (games 0-249). "
                  "Real net worth = net worth / price index, in starting-economy dollars.", F_NOTE)
    cols = ["Measure"] + [NAME[s] for s in SCEN]
    rng_scen = f"'Game Data'!${letters['scenario_name']}$2:${letters['scenario_name']}${last_row}"

    r = 4
    put(ws, r, 1, "A. Averages (mean of 250 games) - Excel formulas over the 'Game Data' sheet",
        F_SECTION)
    r += 1
    header_row(ws, r, cols)
    r += 1
    put(ws, r, 1, "Games played", border=LINE)
    for c, sc in enumerate(SCEN, start=2):
        put(ws, r, c, f"=COUNTIF({rng_scen},\"{NAME[sc]}\")", fmt=INT, border=LINE)
    row_of = {}
    for label, key, fmt in KEY_ROWS:
        r += 1
        row_of[key] = r
        bold = F_BOLD if label.startswith("Real") else F_BODY
        put(ws, r, 1, label, bold, border=LINE)
        L = letters[key]
        for c, sc in enumerate(SCEN, start=2):
            put(ws, r, c, f"=AVERAGEIFS('Game Data'!${L}$2:${L}${last_row},{rng_scen},\"{NAME[sc]}\")",
                bold, fmt=fmt, border=LINE)

    r += 2
    put(ws, r, 1, "B. Difference from Normal (%) - formulas from table A", F_SECTION)
    r += 1
    header_row(ws, r, cols)
    labels = {k: lab for lab, k, _ in KEY_ROWS}
    for key in PCT_DIFF_KEYS:
        r += 1
        put(ws, r, 1, labels[key], border=LINE)
        base = f"$B${row_of[key]}"
        for c in range(2, 6):
            col = get_column_letter(c)
            put(ws, r, c, f"=IF({base}=0,\"-\",({col}{row_of[key]}-{base})/{base})",
                fmt=PCT_SIGNED, border=LINE)

    r += 2
    put(ws, r, 1, "C. 95% confidence intervals for the average [low - high]", F_SECTION)
    r += 1
    put(ws, r, 1, "Bootstrap, 2,000 resamples, fixed seed (computed in Python). If two scenarios' "
                  "ranges don't overlap, the difference is very unlikely to be luck.", F_NOTE)
    r += 1
    header_row(ws, r, cols)
    g = prepare_games(games, rpm)
    for label, key, fmt in KEY_ROWS:
        if key in ("bankruptcy_rate", "final_gini"):
            continue
        r += 1
        put(ws, r, 1, label, border=LINE)
        for c, sc in enumerate(SCEN, start=2):
            x = g.loc[g.scenario == sc, key].dropna().astype(float).to_numpy()
            lo, hi = bootstrap_ci(x)
            put(ws, r, c, f"{_fmt(lo, fmt)} - {_fmt(hi, fmt)}", border=LINE, align=RIGHT)

    r += 2
    put(ws, r, 1, "D. The typical game (median) - computed in Python", F_SECTION)
    r += 1
    put(ws, r, 1, "Medians are shown because a few very long hyperinflation games make the "
                  "nominal averages misleading (one game reached $773 billion).", F_NOTE)
    r += 1
    header_row(ws, r, cols)
    for label, key, fmt in [("Nominal net worth, game end ($ held)", "final_mean_nominal_net_worth", MONEY),
                            ("Real net worth, game end", "final_mean_real_net_worth", MONEY),
                            ("Price index, game end (start = 1)", "final_price_index", DEC2),
                            ("Game length (months)", "months_played", DEC2),
                            ("First bankruptcy (month)", "first_bankruptcy_month", DEC2)]:
        r += 1
        put(ws, r, 1, label, border=LINE)
        for c, sc in enumerate(SCEN, start=2):
            put(ws, r, c, float(g.loc[g.scenario == sc, key].median()), fmt=fmt, border=LINE)
    widths(ws, [46, 20, 20, 20, 20])


def _fmt(v, fmt):
    if fmt == MONEY:
        return f"${v:,.0f}"
    if fmt == PCT:
        return f"{v:.1%}"
    if fmt == DEC3:
        return f"{v:.3f}"
    return f"{v:,.2f}"


# --------------------------------------------------------- Full Statistics

def stat_metrics(horizons):
    return [(k, h, f) for k, h, f in game_columns(horizons)
            if f not in (TEXT,) and k not in ("seed", "winner_id")]


def sheet_full_statistics(wb, games, rpm, horizons):
    ws = wb.create_sheet("Full Statistics")
    put(ws, 1, 1, "Full statistics: every measure, every scenario", F_TITLE)
    put(ws, 2, 1, "N = games with a value (e.g. first bankruptcy only counts games that had one). "
                  "95% CI = bootstrap confidence interval for the mean (2,000 resamples). "
                  "Filter column A or B to find a measure.", F_NOTE)
    header_row(ws, 4, ["Measure", "Scenario", "N", "Mean", "Median", "Std. deviation",
                       "Min", "Max", "95% CI low", "95% CI high"])
    g = prepare_games(games, rpm)
    r = 4
    for key, label, fmt in stat_metrics(horizons):
        for sc in SCEN:
            x = g.loc[g.scenario == sc, key].dropna().astype(float).to_numpy()
            if len(x) == 0:
                continue
            lo, hi = bootstrap_ci(x)
            r += 1
            put(ws, r, 1, label, border=LINE)
            put(ws, r, 2, NAME[sc], border=LINE)
            put(ws, r, 3, len(x), fmt=INT, border=LINE)
            for c, v in enumerate([x.mean(), np.median(x), x.std(ddof=1) if len(x) > 1 else 0.0,
                                   x.min(), x.max(), lo, hi], start=4):
                put(ws, r, c, float(v), fmt=fmt, border=LINE)
    ws.freeze_panes = "C5"
    ws.auto_filter.ref = f"A4:J{r}"
    widths(ws, [32, 20, 7, 14, 14, 14, 14, 16, 14, 14])


# ------------------------------------------------------------- Significance

def sheet_significance(wb, games, rpm, horizons):
    ws = wb.create_sheet("Significance")
    put(ws, 1, 1, "Are the differences real, or just luck?  (every measure)", F_TITLE)
    put(ws, 2, 1, "Kruskal-Wallis: do the 4 scenarios differ at all?  Mann-Whitney U: is this "
                  "scenario different from Normal?  Holm p-values are corrected for making 3 "
                  "comparisons - use them. p < 0.05 = statistically significant.", F_NOTE)
    g = prepare_games(games, rpm)
    metrics = [(k, h) for k, h, _ in stat_metrics(horizons)
               if not k.startswith("price_index") and k != "final_price_index"]
    tests = significance_tests(g, metrics)
    means = g.groupby("scenario")[[k for k, _ in metrics]].mean()
    header_row(ws, 4, ["Measure", "Comparison", "Test", "Test statistic", "p-value (raw)",
                       "p-value (Holm)", "Significant?", "In plain English"])
    r = 4
    for _, t in tests.iterrows():
        r += 1
        no_test = pd.isna(t.p_holm)
        sig = bool(t.significant) if not no_test else False
        if t.test == "Kruskal-Wallis":
            comp = "All 4 scenarios"
            plain = (t.note if no_test else
                     "The scenarios differ" if sig else "No clear difference between scenarios")
        else:
            sc = t.comparison.split(" vs ")[0]
            comp = f"{NAME[sc]} vs Normal"
            m_sc, m_n = means.loc[sc, t.metric], means.loc["normal", t.metric]
            way = "higher" if m_sc > m_n else "lower" if m_sc < m_n else "equal"
            plain = (f"{NAME[sc]} is {way} than Normal" if sig
                     else f"No clear difference ({NAME[sc]} slightly {way}; could be luck)")
        fill = None if no_test else (FILL_OK if sig else FILL_MID)
        bold = F_BOLD if t.test == "Kruskal-Wallis" else F_BODY
        put(ws, r, 1, t.label, bold, border=LINE)
        put(ws, r, 2, comp, border=LINE)
        put(ws, r, 3, t.test, border=LINE)
        put(ws, r, 4, None if pd.isna(t.statistic) else float(t.statistic), fmt=DEC2, border=LINE)
        put(ws, r, 5, fmt_p(t.p_value), border=LINE, align=RIGHT)
        put(ws, r, 6, fmt_p(t.p_holm), border=LINE, align=RIGHT)
        put(ws, r, 7, "n/a" if no_test else ("Yes" if sig else "No"), fill=fill, border=LINE,
            align=CENTER)
        put(ws, r, 8, plain, border=LINE)
    ws.freeze_panes = "A5"
    ws.auto_filter.ref = f"A4:H{r}"
    widths(ws, [30, 30, 16, 13, 13, 13, 12, 62])
    return tests


# ---------------------------------------------------------------- Over Time

def sheet_over_time(wb, ts, cfg_obj):
    from config import next_price_index, scenario_params
    rpm = cfg_obj.rounds_per_month
    ws = wb.create_sheet("Over Time")
    put(ws, 1, 1, "Month-by-month averages (250 games per scenario)", F_TITLE)
    put(ws, 2, 1, "After a game ends, its final values are carried forward. Computed in Python "
                  "from timeseries.csv. Price index = the scheduled path (start = 100). "
                  "95% of games are over by about month 21.", F_NOTE)
    per_game = ts.groupby(["scenario", "seed", "month"]).agg(
        real=("real_net_worth", "mean"), nominal=("net_worth", "mean"),
        bankrupt=("bankrupt", "mean"), gini=("gini", "first"), over=("game_over", "first"))
    by_month = per_game.groupby(["scenario", "month"]).agg(
        real=("real", "mean"), nominal=("nominal", "mean"), nominal_median=("nominal", "median"),
        bankrupt=("bankrupt", "mean"), gini=("gini", "mean"), over=("over", "mean"))
    months = sorted(ts["month"].unique())
    prices = {}
    for sc in SCEN:
        sp = scenario_params(sc, cfg_obj)
        pi, vals = 1.0, {0.0: 100.0}
        for rnd in range(1, int(max(months) * rpm) + 1):
            pi = next_price_index(pi, rnd, sp, cfg_obj)
            vals[rnd / rpm] = pi * 100
        prices[sc] = vals

    blocks = [("Real net worth, mean ($)", "real", MONEY),
              ("Nominal net worth, mean ($)", "nominal", MONEY),
              ("Nominal net worth, median game ($)", "nominal_median", MONEY),
              ("% of players bankrupt", "bankrupt", PCT),
              ("Gini (inequality), mean", "gini", DEC3),
              ("% of games already over", "over", PCT),
              ("Price index (start = 100)", "price", "#,##0")]
    head_r, sub_r = 4, 5
    put(ws, sub_r, 1, "Month", F_HEAD, fill=FILL_HEAD, align=CENTER)
    col, block_cols = 2, {}
    for title, key, _ in blocks:
        ws.merge_cells(start_row=head_r, start_column=col, end_row=head_r, end_column=col + 3)
        put(ws, head_r, col, title, F_BOLD, fill=FILL_SUB, align=CENTER)
        block_cols[key] = col
        for i, sc in enumerate(SCEN):
            put(ws, sub_r, col + i, NAME[sc], F_HEAD, fill=FILL_HEAD, align=CENTER)
        col += 4
    ws.row_dimensions[sub_r].height = 30
    for j, m in enumerate(months):
        r = sub_r + 1 + j
        put(ws, r, 1, float(m), fmt="0")
        for _, key, fmt in blocks:
            for i, sc in enumerate(SCEN):
                v = prices[sc][float(m)] if key == "price" else by_month.loc[(sc, m), key]
                put(ws, r, block_cols[key] + i, float(v), fmt=fmt)
    last = sub_r + len(months)
    widths(ws, [8] + [14] * (len(blocks) * 4))
    ws.freeze_panes = ws.cell(row=sub_r + 1, column=2)

    chart_last = min(last, sub_r + 1 + 24)  # months 0-24
    chart = LineChart()
    chart.title = "Average real net worth, months 0-24"
    chart.y_axis.title = "Real net worth (starting-price $)"
    chart.x_axis.title = "Game month"
    chart.height, chart.width = 9, 18
    chart.add_data(Reference(ws, min_col=block_cols["real"], max_col=block_cols["real"] + 3,
                             min_row=sub_r, max_row=chart_last), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=1, min_row=sub_r + 1, max_row=chart_last))
    for s, color in zip(chart.series, ["257DE0", "F47230", "00B894", "F2A600"]):
        s.graphicalProperties.line.solidFill = color
        s.graphicalProperties.line.width = 22000
        s.smooth = False
    chart.roundedCorners = False
    chart.legend.position = "b"
    chart.legend.overlay = False
    chart.title.overlay = False
    chart.x_axis.title.overlay = False
    chart.y_axis.title.overlay = False
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    chart.y_axis.numFmt = "$#,##0"
    ws.add_chart(chart, f"B{last + 3}")


# ------------------------------------------------------------------ Graphs

FIGURES = [
    ("1_bankruptcy_rate.png", "Figure 1. Share of players bankrupt at months 3, 6 and 12 (95% CI)."),
    ("2_real_net_worth.png", "Figure 2. Average real net worth over time (95% CI bands)."),
    ("3_gini.png", "Figure 3. Wealth inequality (Gini) over time."),
    ("4_game_duration.png", "Figure 4. Game length by scenario."),
    ("5_nominal_vs_real.png", "Figure 5. Nominal vs real net worth: more money is not more wealth."),
    ("6_price_index.png", "Figure 6. Price level over time (log scale)."),
]


def sheet_graphs(wb, results):
    ws = wb.create_sheet("Graphs")
    put(ws, 1, 1, "Graphs (also saved as PNG files in results/figures/)", F_TITLE)
    r = 3
    for fname, caption in FIGURES:
        path = os.path.join(results, "figures", fname)
        if not os.path.exists(path):
            continue
        put(ws, r, 1, caption, F_BOLD)
        img = Image(path)
        scale = 860 / img.width
        img.width, img.height = int(img.width * scale), int(img.height * scale)
        ws.add_image(img, f"A{r + 1}")
        r += int(img.height / 20) + 4
    widths(ws, [16] * 12)


# ------------------------------------------------------------- Robustness

ROB_METRICS = [  # (label, data column, format)
    ("Real net worth, month 6", "mean_real_net_worth_m6", MONEY),
    ("Real net worth, month 12", "mean_real_net_worth_m12", MONEY),
    ("Real net worth, game end", "final_mean_real_net_worth", MONEY),
    ("Nominal net worth, game end", "final_mean_nominal_net_worth", MONEY),
    ("% bankrupt, month 3", "bankruptcy_rate_m3", PCT),
    ("% bankrupt, month 6", "bankruptcy_rate_m6", PCT),
    ("% bankrupt, month 12", "bankruptcy_rate_m12", PCT),
    ("First bankruptcy (month)", "first_bankruptcy_month", DEC2),
    ("Gini, month 6", "gini_m6", DEC3),
    ("Gini, month 12", "gini_m12", DEC3),
    ("Game length (months)", "months_played", DEC2),
    ("Properties bought", "properties_bought", DEC1),
    ("Houses built", "houses_built", DEC1),
    ("Price index, month 12", "price_index_m12", DEC2),
]


def sheet_robustness_summary(wb, claims, ranks):
    ws = wb.create_sheet("Robustness Summary")
    put(ws, 1, 1, "Robustness: do the conclusions survive when the assumptions change?", F_TITLE)
    put(ws, 2, 1, "Each row re-runs all 4 scenarios (100 games each, same dice) with ONE setting "
                  "changed. 'Holds' = same direction as the main result AND significant "
                  "(Mann-Whitney p < 0.05).", F_NOTE)
    ids = list(dict.fromkeys(claims.claim_id))
    texts = dict(zip(claims.claim_id, claims.claim))
    r = 4
    put(ws, r, 1, "Conclusions tested", F_SECTION)
    for cid in ids:
        r += 1
        put(ws, r, 1, f"{cid}: {texts[cid]}")
    r += 2
    put(ws, r, 1, "A. Does each conclusion hold?", F_SECTION)
    r += 1
    header_row(ws, r, ["Setting changed"] + ids, height=24)
    settings = list(dict.fromkeys(claims.setting))
    counts = {cid: 0 for cid in ids}
    for s in settings:
        r += 1
        put(ws, r, 1, s, border=LINE)
        for j, cid in enumerate(ids, start=2):
            status = claims[(claims.setting == s) & (claims.claim_id == cid)].status.iloc[0]
            counts[cid] += status == "Holds"
            fill = (FILL_OK if status == "Holds" else
                    FILL_BAD if status.startswith("Reversed") or status == "No difference" else FILL_MID)
            put(ws, r, j, status, fill=fill, border=LINE, align=CENTER)
        ws.row_dimensions[r].height = 26
    r += 1
    put(ws, r, 1, "Settings where it holds", F_BOLD)
    for j, cid in enumerate(ids, start=2):
        put(ws, r, j, f"{counts[cid]} of {len(settings)}", F_BOLD, align=CENTER)

    r += 3
    put(ws, r, 1, "B. Scenario rankings (highest value first). N = Normal, E = Monetary Expansion, "
                  "S = Stagflation, H = Hyperinflation", F_SECTION)
    r += 1
    rank_cols = [c for c in ranks.columns if c not in ("check", "setting") and not c.endswith("?")]
    header_row(ws, r, ["Setting changed"] + [x for c in rank_cols for x in (c, "Same as default?")])
    for _, row in ranks.iterrows():
        r += 1
        put(ws, r, 1, row["setting"], border=LINE)
        for j, c in enumerate(rank_cols):
            put(ws, r, 2 + 2 * j, row[c], border=LINE, align=CENTER)
            same = row[f"{c}: same as baseline?"]
            put(ws, r, 3 + 2 * j, same, border=LINE, align=CENTER,
                fill=FILL_OK if same == "Yes" else FILL_MID)

    r += 3
    put(ws, r, 1, "C. Details behind each check", F_SECTION)
    r += 1
    header_row(ws, r, ["Setting changed", "Conclusion", "Scenario average", "Normal average",
                       "Difference", "p-value", "Result"])
    for _, c in claims.iterrows():
        r += 1
        fmt = MONEY if "net_worth" in c.metric else PCT if "bankruptcy" in c.metric else DEC3
        put(ws, r, 1, c.setting, border=LINE)
        put(ws, r, 2, f"{c.claim_id}: {c.claim}", border=LINE)
        put(ws, r, 3, float(c.scenario_mean), fmt=fmt, border=LINE)
        put(ws, r, 4, float(c.normal_mean), fmt=fmt, border=LINE)
        diff = (c.scenario_mean - c.normal_mean) / c.normal_mean if c.normal_mean else None
        put(ws, r, 5, diff, fmt=PCT_SIGNED, border=LINE)
        put(ws, r, 6, fmt_p(c.p_value), border=LINE, align=RIGHT)
        put(ws, r, 7, c.status, border=LINE)
    widths(ws, [52, 44, 20, 20, 20, 20, 30])
    return counts, len(settings)


def sheet_robustness_averages(wb, letters, last_row, settings):
    ws = wb.create_sheet("Robustness Averages")
    put(ws, 1, 1, "Averages for every robustness setting", F_TITLE)
    put(ws, 2, 1, "Each average is an Excel formula over the 'Robustness Data' sheet (100 games per "
                  "scenario per setting). 'Default settings' is the baseline the others are "
                  "compared with.", F_NOTE)
    rng_set = f"'Robustness Data'!${letters['setting']}$2:${letters['setting']}${last_row}"
    rng_sc = f"'Robustness Data'!${letters['scenario_name']}$2:${letters['scenario_name']}${last_row}"
    header_row(ws, 4, ["Setting changed", "Scenario", "Games"] + [l for l, _, _ in ROB_METRICS],
               height=44)
    r = 4
    for s in settings:
        for sc in SCEN:
            r += 1
            put(ws, r, 1, s, border=LINE)
            put(ws, r, 2, NAME[sc], border=LINE)
            crit = f'{rng_set},"{s}",{rng_sc},"{NAME[sc]}"'
            put(ws, r, 3, f"=COUNTIFS({crit})", fmt=INT, border=LINE)
            for c, (_, key, fmt) in enumerate(ROB_METRICS, start=4):
                L = letters[key]
                put(ws, r, c, f"=AVERAGEIFS('Robustness Data'!${L}$2:${L}${last_row},{crit})",
                    fmt=fmt, border=LINE)
    ws.freeze_panes = "D5"
    ws.auto_filter.ref = f"A4:{get_column_letter(3 + len(ROB_METRICS))}{r}"
    widths(ws, [44, 20, 8] + [14] * len(ROB_METRICS))


# ---------------------------------------------------------------- Settings

def sheet_settings(wb, cfg, robust_settings):
    ws = wb.create_sheet("Settings")
    put(ws, 1, 1, "Settings used in the main experiment", F_TITLE)
    rows = [
        ("Games per scenario", 250, "Seeds 0-249, identical in every scenario", INT),
        ("Players", cfg["n_players"], "Identical strategy for every player", INT),
        ("Starting cash ($)", cfg["starting_cash"], "About 7.5 months of income", INT),
        ("Rounds per month", cfg["rounds_per_month"], "1 round = every player takes one turn; "
                                                     "about 1 lap of the board = 1 paycheck", INT),
        ("Max rounds", cfg["max_rounds"], "Game ends as a timeout after this (never reached)", INT),
        ("GO pay: Normal, Stagflation, Hyperinflation ($)", cfg["normal_go_pay"],
         "Never rises with prices (sticky wages)", INT),
        ("GO pay: Monetary Expansion ($)", cfg["expansion_go_pay"], "Income doubled", INT),
        ("Expansion price adjustment speed", cfg["adjust_speed"],
         "Share of the gap to 2x prices closed each month", PCT),
        ("Stagflation inflation per year", cfg["stag_annual_rate"], "US 1973-81", PCT),
        ("Stagflation unemployment chance", cfg["stag_unemployment"], "Chance of $0 at GO", PCT),
        ("Hyperinflation per month", cfg["hyper_monthly_rate"], "Cagan threshold, Zimbabwe 2007", PCT),
        ("Minimum cash reserve ($)", cfg["min_reserve"], "x price index", INT),
        ("Reserve factor", cfg["reserve_factor"], "x the most expensive rent a player could owe", DEC1),
        ("Building rule", cfg["build_rule"], "Build on any owned unmortgaged street; even building "
                                             "among owned streets; best rent gain per dollar", TEXT),
        ("Fixed comparison months", ", ".join(str(m) for m in cfg["horizon_months"]), "", TEXT),
        ("Confidence intervals", "Bootstrap", "2,000 resamples, fixed seed", TEXT),
        ("Significance tests", "Kruskal-Wallis, Mann-Whitney U", "Holm-corrected, p < 0.05", TEXT),
    ]
    header_row(ws, 3, ["Setting", "Value", "Meaning"])
    r = 3
    for a, b, c, fmt in rows:
        r += 1
        put(ws, r, 1, a, border=LINE)
        put(ws, r, 2, b, fmt=fmt, border=LINE, align=RIGHT)
        put(ws, r, 3, c, border=LINE)
    r += 2
    put(ws, r, 1, "Robustness checks (100 games per scenario each; one setting changed at a time)",
        F_SECTION)
    for s in robust_settings:
        r += 1
        put(ws, r, 1, s)
    widths(ws, [48, 30, 70])


# -------------------------------------------------- Question & Conclusions

def sheet_conclusions(wb, games, tests, counts, n_settings, rpm):
    ws = wb.create_sheet("Question & Conclusions")
    g = prepare_games(games, rpm)
    mean = g.groupby("scenario").mean(numeric_only=True)
    med = g.groupby("scenario").median(numeric_only=True)

    def m(sc, k):
        return mean.loc[sc, k]

    def pct(sc, k):
        return (m(sc, k) - m("normal", k)) / m("normal", k)

    def p(metric, sc):
        row = tests[(tests.metric == metric) & (tests.comparison == f"{sc} vs normal")]
        return fmt_p(row.p_holm.iloc[0]) if len(row) else "n/a"

    def pv(metric, sc):
        s = p(metric, sc)
        return f"p {s}" if s.startswith("<") else f"p = {s}"

    rn = "final_mean_real_net_worth"
    ps = [tests[(tests.metric == rn) & (tests.comparison == f"{sc} vs normal")].p_holm.iloc[0]
          for sc in SCEN[1:]]
    worst_p = "all p < 0.001" if max(ps) < 0.001 else f"all p <= {max(ps):.3f}"
    r = 1
    put(ws, r, 1, "Research question, hypotheses and conclusions", F_TITLE)
    r += 2
    put(ws, r, 1, "Research question", F_SECTION)
    r = wrap_paragraph(ws, r + 1, RESEARCH_QUESTION, F_BOLD)

    r += 1
    put(ws, r, 1, "Hypotheses (suggested) and whether the data supports them", F_SECTION)
    r += 1
    header_row(ws, r, ["Hypothesis", "Verdict"])
    hyps = [
        ("H1 (real net worth): Stagflation and hyperinflation will lower real household net "
         "worth compared with a stable economy; monetary expansion will raise it only while "
         "wages rise faster than prices.", "Supported", FILL_OK),
        ("H2 (insolvency): Higher inflation will cause more households to become insolvent, and "
         "sooner.", "Partly supported: true for hyperinflation, not for stagflation", FILL_MID),
        ("H3 (inequality): Higher inflation will increase wealth inequality, because asset owners "
         "gain while cash holders lose.", "Weakly supported: hyperinflation only, early in the "
                                          "game, not robust", FILL_MID),
    ]
    for text, verdict, fill in hyps:
        r += 1
        put(ws, r, 1, text, align=WRAP, border=LINE)
        put(ws, r, 2, verdict, F_BOLD, fill=fill, align=WRAP, border=LINE)
        ws.row_dimensions[r].height = 44

    r += 2
    put(ws, r, 1, "Conclusions", F_SECTION)
    r += 1
    c1 = (f"1. Real net worth. Relative to the stable economy, average real net worth at game end "
          f"was {pct('expansion', rn):+.0%} under monetary expansion (${m('expansion', rn):,.0f} vs "
          f"${m('normal', rn):,.0f}), {pct('stagflation', rn):+.0%} under stagflation "
          f"(${m('stagflation', rn):,.0f}) and {pct('hyperinflation', rn):+.0%} under "
          f"hyperinflation (${m('hyperinflation', rn):,.0f}); all three differences were "
          f"significant ({worst_p}). The same ranking (Expansion > Normal > "
          f"Stagflation > Hyperinflation) appeared at months 3, 6 and 12.")
    c2 = (f"2. More money is not more wealth. Expansion households held "
          f"{pct('expansion', 'final_mean_nominal_net_worth'):.0%} more dollars than Normal but "
          f"were only {pct('expansion', rn):.0%} wealthier in real terms. Under hyperinflation the "
          f"typical (median) household held ${med.loc['hyperinflation', 'final_mean_nominal_net_worth']:,.0f} "
          f"- over ten times Normal's ${med.loc['normal', 'final_mean_nominal_net_worth']:,.0f} - yet "
          f"was {abs(pct('hyperinflation', rn)):.0%} poorer. Stagflation left nominal wealth "
          f"statistically unchanged ({pv('final_mean_nominal_net_worth', 'stagflation')}) but cut real wealth "
          f"by {abs(pct('stagflation', rn)):.0%}.")
    c3 = (f"3. The gain from monetary expansion is temporary. It held in {counts.get('C2', 0)} of "
          f"{n_settings} robustness settings, but disappeared when prices adjusted quickly and "
          f"reversed when games lasted long enough for prices to fully double. Extra money helped "
          f"only while wages were rising faster than prices.")
    b6 = "bankruptcy_rate_m6"
    c4 = (f"4. Insolvency. By month 6, {m('hyperinflation', b6):.1%} of hyperinflation households "
          f"were bankrupt vs {m('normal', b6):.1%} in the stable economy ({pv(b6, 'hyperinflation')}), "
          f"and the first bankruptcy came earlier (month "
          f"{m('hyperinflation', 'first_bankruptcy_month'):.1f} vs "
          f"{m('normal', 'first_bankruptcy_month'):.1f}). This held in {counts.get('C4', 0)} of "
          f"{n_settings} robustness settings. Stagflation did not significantly change insolvency "
          f"({m('stagflation', b6):.1%}, {pv(b6, 'stagflation')}), and monetary expansion slightly "
          f"reduced it ({m('expansion', b6):.1%}, {pv(b6, 'expansion')}). By month 12 the "
          f"scenarios converge ({m('normal', 'bankruptcy_rate_m12'):.0%}-"
          f"{m('hyperinflation', 'bankruptcy_rate_m12'):.0%}), because most games are ending.")
    g6 = "gini_m6"
    c5 = (f"5. Inequality. Hyperinflation raised inequality early on (Gini {m('hyperinflation', g6):.3f} "
          f"vs {m('normal', g6):.3f} at month 6, {pv(g6, 'hyperinflation')}); stagflation and "
          f"expansion did not differ significantly from Normal. This effect never reversed but was "
          f"significant in only {counts.get('C5', 0)} of {n_settings} robustness settings, so it "
          f"is best described as a tendency.")
    c6 = (f"6. Why: fixed wages price households out of assets. Hyperinflation households bought "
          f"{m('hyperinflation', 'properties_bought'):.1f} properties per game vs "
          f"{m('normal', 'properties_bought'):.1f}, and built {m('hyperinflation', 'houses_built'):.1f} "
          f"houses vs {m('normal', 'houses_built'):.1f}. As prices outran wages, cash lost value "
          f"while income-producing assets became unaffordable.")
    for text in (c1, c2, c3, c4, c5, c6):
        r = wrap_paragraph(ws, r, text)
        r += 1

    put(ws, r, 1, "Overall answer to the research question", F_SECTION)
    r = wrap_paragraph(ws, r + 1,
                       "Inflationary conditions changed household outcomes mainly through real "
                       "wealth. Monetary expansion raised real net worth only while wages "
                       "outpaced prices; stagflation lowered real net worth without increasing "
                       "insolvency; and hyperinflation sharply lowered real net worth, caused "
                       "earlier and more frequent insolvency, and tended to concentrate wealth. "
                       "What determined household wealth was not how much money households held, "
                       "but how fast their income grew relative to prices.", F_BOLD)

    r += 1
    put(ws, r, 1, "Limitations", F_SECTION)
    r += 1
    for text in [
        "- Closed, simplified economy: no trading, taxes, interest rates, production or government.",
        "- Results compare scenarios with each other; they do not predict real-world dollar amounts.",
        "- Wages are fixed by design, which exaggerates long-run effects of inflation.",
        "- The monetary expansion scenario's price-adjustment speed is an assumption; the result "
        "depends on it (see Robustness).",
        "- Every game ends with one winner, so end-of-game bankruptcy rate (75%) and Gini (0.75) "
        "are identical across scenarios; fixed months (3, 6, 12) are compared instead.",
        "- Monopoly prices and per-landing rents are not calibrated to real rent-to-income ratios; "
        "4 rounds = 1 month is an approximation.",
    ]:
        r = wrap_paragraph(ws, r, text)
    widths(ws, [110, 34])


# ----------------------------------------------------------------- Read Me

def sheet_readme(ws):
    put(ws, 1, 1, "Monopoly Economic Simulation - QED results", F_TITLE)
    lines = [
        ("Research question", RESEARCH_QUESTION),
        ("Experiment", "A simplified Monopoly game is used as a closed economy. 4 players "
                       "(households) earn a fixed wage when passing GO, pay rent (cost of living), "
                       "and invest in property. 250 games were simulated in each of 4 economic "
                       "scenarios with identical dice, so the economics are the only difference. "
                       "Robustness checks re-ran everything under 16 changed assumptions."),
        ("Scenarios", "Normal: stable prices, $200 pay.  Monetary Expansion: $400 pay, prices "
                      "gradually rise toward 2x.  Stagflation: +9%/year prices, 8% unemployment.  "
                      "Hyperinflation: +50%/month prices."),
        ("Key measures", "Real net worth = net worth / price index (wealth in starting-economy "
                         "dollars).  Insolvency = share of the 4 players bankrupt.  Inequality = "
                         "Gini coefficient (0 = equal, 0.75 = one player owns everything)."),
        ("Why months 3/6/12", "Every game ends with one winner, so at game end the bankruptcy rate "
                              "(75%) and Gini (0.75) are identical in every scenario. Comparing at "
                              "fixed months shows the real differences."),
        ("Question & Conclusions", "Research question, hypotheses, conclusions with numbers, "
                                   "limitations."),
        ("Key Results", "The main table: averages, % difference from Normal, 95% confidence "
                        "intervals, typical (median) game."),
        ("Full Statistics", "Every measure for every scenario: N, mean, median, SD, min, max, CI."),
        ("Significance", "Every statistical test, with a plain-English sentence."),
        ("Over Time", "Month-by-month averages for months 0-75, plus a chart."),
        ("Graphs", "The six figures for the paper."),
        ("Robustness Summary", "Whether each conclusion holds under each changed assumption; "
                               "rankings; details."),
        ("Robustness Averages", "Averages for every robustness setting and scenario."),
        ("Game Data", "All 1,000 main-experiment games (filterable)."),
        ("Robustness Data", "All 6,800 robustness games (filterable)."),
        ("Settings", "The exact parameters used, and the list of robustness changes."),
        ("Note", "Formulas calculate when the file is opened in Excel, Numbers or Google Sheets."),
    ]
    for i, (a, b) in enumerate(lines, start=3):
        put(ws, i, 1, a, F_BOLD, align=WRAP)
        put(ws, i, 2, b, align=WRAP)
        ws.row_dimensions[i].height = 14 * max(1, -(-len(b) // 100))
    widths(ws, [24, 110])


# -------------------------------------------------------------------- main

def build(results=RESULTS, out=OUT):
    games = pd.read_csv(os.path.join(results, "games.csv"))
    ts = pd.read_csv(os.path.join(results, "timeseries.csv"))
    claims = pd.read_csv(os.path.join(results, "robustness", "claims.csv"))
    ranks = pd.read_csv(os.path.join(results, "robustness", "rankings.csv"))
    rgames = pd.read_csv(os.path.join(results, "robustness", "games.csv"))
    with open(os.path.join(results, "config.json")) as f:
        cfg = json.load(f)["config"]
    cfg_obj = load_config(results)
    rpm = cfg["rounds_per_month"]
    horizons = [m for m in cfg["horizon_months"] if f"bankruptcy_rate_m{m}" in games]

    wb = Workbook()
    readme = wb.active
    readme.title = "Read Me"
    sheet_readme(readme)
    letters, last_row = sheet_game_data(wb, games, rpm, horizons)
    rletters, rlast, settings = sheet_robustness_data(wb, rgames, horizons)
    sheet_key_results(wb, letters, last_row, games, rpm)
    sheet_full_statistics(wb, games, rpm, horizons)
    tests = sheet_significance(wb, games, rpm, horizons)
    sheet_over_time(wb, ts, cfg_obj)
    sheet_graphs(wb, results)
    counts, n_settings = sheet_robustness_summary(wb, claims, ranks)
    sheet_robustness_averages(wb, rletters, rlast, settings)
    sheet_settings(wb, cfg, settings)
    sheet_conclusions(wb, games, tests, counts, n_settings, rpm)

    order = ["Read Me", "Question & Conclusions", "Key Results", "Full Statistics", "Significance",
             "Over Time", "Graphs", "Robustness Summary", "Robustness Averages", "Game Data",
             "Robustness Data", "Settings"]
    wb._sheets = [wb[n] for n in order]
    wb.active = 0
    wb.save(out)
    return out


if __name__ == "__main__":
    print("Wrote", build())
