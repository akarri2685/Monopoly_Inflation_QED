"""Build QED_Results.xlsx: one simplified workbook with everything the paper needs.

Run after run_experiments.py, analysis.py and robustness.py:
    python make_paper_workbook.py

Sheets
    Read Me        what the experiment is and how to read each sheet
    Key Results    averages per scenario (Excel formulas over 'Game Data'),
                   % difference vs Normal, 95% confidence intervals, medians
    Significance   which differences are statistically real, in plain English
    Over Time      month-by-month averages (months 0-24) + a chart
    Robustness     do the conclusions survive when assumptions change?
    Game Data      every game (1,000 rows), simplified columns
    Settings       the exact parameters used
"""
from __future__ import annotations

import json
import os
from typing import List, Tuple

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

RESULTS = "results"
OUT = "QED_Results.xlsx"
MAX_MONTH = 24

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
    return v.item() if hasattr(v, "item") else v


# --------------------------------------------------------------- Game Data

GAME_COLS: List[Tuple[str, str, str]] = [
    ("scenario_name", "Scenario", "@"),
    ("seed", "Game #", INT),
    ("months_played", "Game length (months)", DEC2),
    ("end_reason", "How it ended", "@"),
    ("n_bankrupt", "Players bankrupt (of 4)", INT),
    ("first_bankruptcy_month", "First bankruptcy (month)", DEC2),
    ("bankruptcy_rate_m3", "% bankrupt, month 3", PCT),
    ("bankruptcy_rate_m6", "% bankrupt, month 6", PCT),
    ("bankruptcy_rate_m12", "% bankrupt, month 12", PCT),
    ("mean_real_net_worth_m3", "Real net worth, month 3", MONEY),
    ("mean_real_net_worth_m6", "Real net worth, month 6", MONEY),
    ("mean_real_net_worth_m12", "Real net worth, month 12", MONEY),
    ("final_mean_real_net_worth", "Real net worth, game end", MONEY),
    ("final_mean_nominal_net_worth", "Nominal net worth, game end", MONEY),
    ("gini_m3", "Gini, month 3", DEC3),
    ("gini_m6", "Gini, month 6", DEC3),
    ("gini_m12", "Gini, month 12", DEC3),
    ("final_price_index", "Price index, game end", DEC2),
    ("properties_bought", "Properties bought", INT),
    ("houses_built", "Houses built", INT),
    ("unemployment_events", "Unemployment events", INT),
]


def sheet_game_data(wb, games: pd.DataFrame, rpm: int):
    ws = wb.create_sheet("Game Data")
    g = games.copy()
    g["scenario_name"] = g["scenario"].map(NAME)
    g["months_played"] = g["rounds_played"] / rpm
    g["first_bankruptcy_month"] = g["first_bankruptcy_round"] / rpm
    g["order"] = g["scenario"].map({s: i for i, s in enumerate(SCEN)})
    g = g.sort_values(["order", "seed"])
    header_row(ws, 1, [h for _, h, _ in GAME_COLS], height=42)
    for r, (_, row) in enumerate(g.iterrows(), start=2):
        for c, (key, _, fmt) in enumerate(GAME_COLS, start=1):
            put(ws, r, c, py(row[key]), fmt=fmt)
    widths(ws, [18, 8] + [13] * (len(GAME_COLS) - 2))
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(GAME_COLS))}{len(g) + 1}"
    letters = {key: get_column_letter(i) for i, (key, _, _) in enumerate(GAME_COLS, start=1)}
    return letters, len(g) + 1


# ------------------------------------------------------------- Key Results

KEY_ROWS = [  # (label, Game Data key, format)
    ("Real net worth, month 3 ($, starting prices)", "mean_real_net_worth_m3", MONEY),
    ("Real net worth, month 6", "mean_real_net_worth_m6", MONEY),
    ("Real net worth, month 12", "mean_real_net_worth_m12", MONEY),
    ("Real net worth, game end", "final_mean_real_net_worth", MONEY),
    ("% of players bankrupt, month 3", "bankruptcy_rate_m3", PCT),
    ("% of players bankrupt, month 6", "bankruptcy_rate_m6", PCT),
    ("% of players bankrupt, month 12", "bankruptcy_rate_m12", PCT),
    ("First bankruptcy (month)", "first_bankruptcy_month", DEC1),
    ("Gini (inequality), month 3", "gini_m3", DEC3),
    ("Gini (inequality), month 6", "gini_m6", DEC3),
    ("Gini (inequality), month 12", "gini_m12", DEC3),
    ("Game length (months)", "months_played", DEC1),
    ("Properties bought per game", "properties_bought", DEC1),
    ("Houses built per game", "houses_built", DEC1),
]
CI_ROWS = [  # (label, summary.csv metric, format, divisor)
    ("Real net worth, month 6", "mean_real_net_worth_m6", "${:,.0f}", 1),
    ("Real net worth, month 12", "mean_real_net_worth_m12", "${:,.0f}", 1),
    ("Real net worth, game end", "final_mean_real_net_worth", "${:,.0f}", 1),
    ("% bankrupt, month 6", "bankruptcy_rate_m6", "{:.1%}", 1),
    ("% bankrupt, month 12", "bankruptcy_rate_m12", "{:.1%}", 1),
    ("Gini, month 6", "gini_m6", "{:.3f}", 1),
    ("First bankruptcy (month)", "first_bankruptcy_round", "{:.1f}", 4),
]


def sheet_key_results(wb, letters, last_row, summary, games, rpm):
    ws = wb.create_sheet("Key Results")
    put(ws, 1, 1, "Key results by scenario", F_TITLE)
    put(ws, 2, 1, "250 games per scenario; every scenario uses the same dice (games 0-249). "
                  "Real net worth = net worth / price index, in starting-economy dollars.", F_NOTE)
    cols = ["Measure"] + [NAME[s] for s in SCEN]
    scen_col = letters["scenario_name"]
    rng_scen = f"'Game Data'!${scen_col}$2:${scen_col}${last_row}"

    # A. Averages (formulas)
    r = 4
    put(ws, r, 1, "A. Averages (mean of 250 games) - Excel formulas over the 'Game Data' sheet", F_SECTION)
    r += 1
    header_row(ws, r, cols)
    row_of = {}
    for label, key, fmt in KEY_ROWS:
        r += 1
        row_of[key] = r
        put(ws, r, 1, label, F_BOLD if "Real" in label else F_BODY, border=LINE)
        L = letters[key]
        for c, sc in enumerate(SCEN, start=2):
            f = (f"=AVERAGEIFS('Game Data'!${L}$2:${L}${last_row},{rng_scen},"
                 f"\"{NAME[sc]}\")")
            put(ws, r, c, f, F_BOLD if "Real" in label else F_BODY, fmt=fmt, border=LINE)

    # B. % difference vs Normal (formulas)
    r += 2
    put(ws, r, 1, "B. Difference from Normal (%) - formulas from table A", F_SECTION)
    r += 1
    header_row(ws, r, cols)
    for label, key, _ in KEY_ROWS[:4] + KEY_ROWS[5:7] + KEY_ROWS[9:10]:
        r += 1
        put(ws, r, 1, label, border=LINE)
        base = f"$B${row_of[key]}"
        for c in range(2, 6):
            col = get_column_letter(c)
            put(ws, r, c, f"=IF({base}=0,\"-\",({col}{row_of[key]}-{base})/{base})",
                fmt=PCT_SIGNED, border=LINE)

    # C. Confidence intervals (values from analysis.py)
    r += 2
    put(ws, r, 1, "C. 95% confidence intervals for the average [low - high]", F_SECTION)
    r += 1
    put(ws, r, 1, "Values computed by analysis.py (bootstrap, 2,000 resamples, fixed seed). "
                  "If two scenarios' ranges don't overlap, the difference is very unlikely to be luck.",
        F_NOTE)
    r += 1
    header_row(ws, r, cols)
    for label, metric, fmt, div in CI_ROWS:
        r += 1
        put(ws, r, 1, label, border=LINE)
        for c, sc in enumerate(SCEN, start=2):
            s = summary[(summary.metric == metric) & (summary.scenario == sc)].iloc[0]
            text = f"{fmt.format(s.ci_low / div)} - {fmt.format(s.ci_high / div)}"
            put(ws, r, c, text, border=LINE, align=Alignment(horizontal="right"))

    # D. Typical game (medians, values)
    r += 2
    put(ws, r, 1, "D. The typical game (median) - values computed in Python", F_SECTION)
    r += 1
    put(ws, r, 1, "Medians are shown because a few very long hyperinflation games make the "
                  "nominal averages misleading (e.g. one game reached $773 billion).", F_NOTE)
    r += 1
    header_row(ws, r, cols)
    med_rows = [("Nominal net worth, game end ($ held)", "final_mean_nominal_net_worth", MONEY, 1),
                ("Real net worth, game end", "final_mean_real_net_worth", MONEY, 1),
                ("Price index, game end (start = 1)", "final_price_index", DEC2, 1),
                ("Game length (months)", "rounds_played", DEC1, rpm)]
    for label, key, fmt, div in med_rows:
        r += 1
        put(ws, r, 1, label, border=LINE)
        for c, sc in enumerate(SCEN, start=2):
            v = games.loc[games.scenario == sc, key].median() / div
            put(ws, r, c, float(v), fmt=fmt, border=LINE)

    widths(ws, [46, 20, 20, 20, 20])
    return row_of


# ------------------------------------------------------------- Significance

SIG_METRICS = [
    ("mean_real_net_worth_m6", "Real net worth, month 6"),
    ("mean_real_net_worth_m12", "Real net worth, month 12"),
    ("final_mean_real_net_worth", "Real net worth, game end"),
    ("final_mean_nominal_net_worth", "Nominal net worth, game end"),
    ("bankruptcy_rate_m3", "% bankrupt, month 3"),
    ("bankruptcy_rate_m6", "% bankrupt, month 6"),
    ("bankruptcy_rate_m12", "% bankrupt, month 12"),
    ("gini_m6", "Gini, month 6"),
    ("gini_m12", "Gini, month 12"),
    ("first_bankruptcy_round", "First bankruptcy"),
    ("rounds_played", "Game length"),
]


def fmt_p(p):
    if pd.isna(p):
        return "n/a"
    return "< 0.001" if p < 0.001 else f"{p:.3f}"


def sheet_significance(wb, tests, summary):
    ws = wb.create_sheet("Significance")
    put(ws, 1, 1, "Are the differences real, or just luck?", F_TITLE)
    put(ws, 2, 1, "Kruskal-Wallis: do the 4 scenarios differ at all?  Mann-Whitney U: is this "
                  "scenario different from Normal?  p-values are Holm-corrected for making 3 "
                  "comparisons. p < 0.05 = statistically significant.", F_NOTE)
    r = 4
    header_row(ws, r, ["Measure", "Comparison", "p-value", "Significant?", "In plain English"])
    for key, label in SIG_METRICS:
        sub = tests[tests.metric == key]
        if sub.empty:
            continue
        for _, t in sub.iterrows():
            r += 1
            sig = bool(t.significant) if not pd.isna(t.p_holm) else False
            if t.test == "Kruskal-Wallis":
                comp = "All 4 scenarios"
                plain = ("The scenarios differ" if sig else "No clear difference between scenarios")
            else:
                sc = t.comparison.split(" vs ")[0]
                comp = f"{NAME[sc]} vs Normal"
                m_sc = summary[(summary.metric == key) & (summary.scenario == sc)]["mean"].iloc[0]
                m_n = summary[(summary.metric == key) & (summary.scenario == "normal")]["mean"].iloc[0]
                way = "higher" if m_sc > m_n else "lower"
                plain = (f"{NAME[sc]} is {way} than Normal" if sig
                         else f"No clear difference ({NAME[sc]} slightly {way}, could be luck)")
            fill = FILL_OK if sig else FILL_MID
            put(ws, r, 1, label, F_BOLD if t.test == "Kruskal-Wallis" else F_BODY, border=LINE)
            put(ws, r, 2, comp, border=LINE)
            put(ws, r, 3, fmt_p(t.p_holm), border=LINE, align=Alignment(horizontal="right"))
            put(ws, r, 4, "Yes" if sig else "No", fill=fill, border=LINE, align=CENTER)
            put(ws, r, 5, plain, border=LINE)
    put(ws, r + 2, 1, "End-of-game bankruptcy rate and Gini are not tested: every game ends with one "
                      "winner, so they are 75% and 0.75 in every scenario.", F_NOTE)
    widths(ws, [28, 32, 11, 13, 60])
    ws.freeze_panes = "A5"


# --------------------------------------------------------------- Over Time

def sheet_over_time(wb, ts, rpm, cfg_obj):
    from config import next_price_index, scenario_params
    ws = wb.create_sheet("Over Time")
    put(ws, 1, 1, "Month-by-month averages (250 games per scenario)", F_TITLE)
    put(ws, 2, 1, "After a game ends, its final values are carried forward. Values computed in "
                  "Python from timeseries.csv. Price index = the scheduled path (start = 100).", F_NOTE)
    ts = ts[ts["month"] <= MAX_MONTH]
    per_game = ts.groupby(["scenario", "seed", "month"]).agg(
        real=("real_net_worth", "mean"), nominal=("net_worth", "mean"),
        bankrupt=("bankrupt", "mean"), gini=("gini", "first"))
    by_month = per_game.groupby(["scenario", "month"]).agg(
        real=("real", "mean"), nominal_median=("nominal", "median"),
        bankrupt=("bankrupt", "mean"), gini=("gini", "mean"))
    months = sorted(ts["month"].unique())

    blocks = [("Real net worth ($)", "real", MONEY),
              ("Nominal net worth, median game ($)", "nominal_median", MONEY),
              ("% of players bankrupt", "bankrupt", PCT),
              ("Gini (inequality)", "gini", DEC3),
              ("Price index (start = 100)", "price", INT)]
    head_r, sub_r = 4, 5
    put(ws, sub_r, 1, "Month", F_HEAD, fill=FILL_HEAD, align=CENTER)
    prices = {}
    for sc in SCEN:
        sp = scenario_params(sc, cfg_obj)
        pi, vals = 1.0, {0.0: 100.0}
        for rnd in range(1, int(MAX_MONTH * rpm) + 1):
            pi = next_price_index(pi, rnd, sp, cfg_obj)
            vals[rnd / rpm] = pi * 100
        prices[sc] = vals
    col = 2
    block_cols = {}
    for title, key, fmt in blocks:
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
        for title, key, fmt in blocks:
            for i, sc in enumerate(SCEN):
                v = prices[sc][float(m)] if key == "price" else by_month.loc[(sc, m), key]
                put(ws, r, block_cols[key] + i, float(v), fmt=fmt)
    last = sub_r + len(months)
    widths(ws, [8] + [14] * (len(blocks) * 4))
    ws.freeze_panes = ws.cell(row=sub_r + 1, column=2)

    chart = LineChart()
    chart.title = "Average real net worth over time"
    chart.y_axis.title = "Real net worth (starting-price $)"
    chart.x_axis.title = "Game month"
    chart.height, chart.width = 9, 18
    data = Reference(ws, min_col=block_cols["real"], max_col=block_cols["real"] + 3,
                     min_row=sub_r, max_row=last)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=1, min_row=sub_r + 1, max_row=last))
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


# -------------------------------------------------------------- Robustness

def sheet_robustness(wb, claims, ranks):
    ws = wb.create_sheet("Robustness")
    put(ws, 1, 1, "Robustness: do the conclusions survive when the assumptions change?", F_TITLE)
    put(ws, 2, 1, "Each row re-runs all 4 scenarios (100 games each, same dice) with ONE setting "
                  "changed. 'Holds' = same direction as the main result and significant (p < 0.05).",
        F_NOTE)
    ids = list(dict.fromkeys(claims.claim_id))
    texts = dict(zip(claims.claim_id, claims.claim))
    r = 4
    put(ws, r, 1, "Conclusions tested", F_SECTION)
    for cid in ids:
        r += 1
        put(ws, r, 1, f"{cid}: {texts[cid]}")
    r += 2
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
    put(ws, r, 1, "Scenario rankings (highest value first). N = Normal, E = Monetary Expansion, "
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
    widths(ws, [52, 20, 20, 20, 20, 20, 20])


# ---------------------------------------------------------------- Settings

def sheet_settings(wb, cfg):
    ws = wb.create_sheet("Settings")
    put(ws, 1, 1, "Settings used in the main experiment", F_TITLE)
    rows = [
        ("Games per scenario", 250, "Seeds 0-249, identical in every scenario"),
        ("Players", cfg["n_players"], "Identical strategy for every player"),
        ("Starting cash", cfg["starting_cash"], "About 7.5 months of income"),
        ("Rounds per month", cfg["rounds_per_month"], "One round = every player takes one turn; "
                                                     "about 1 lap of the board = 1 paycheck"),
        ("Max rounds", cfg["max_rounds"], "Game ends as a timeout after this (never reached)"),
        ("GO pay (Normal, Stagflation, Hyperinflation)", cfg["normal_go_pay"], "Never rises with prices"),
        ("GO pay (Monetary Expansion)", cfg["expansion_go_pay"], "Income doubled"),
        ("Expansion price adjustment speed", cfg["adjust_speed"],
         "Share of the gap to 2x prices closed each month"),
        ("Stagflation inflation (per year)", cfg["stag_annual_rate"], "US 1973-81"),
        ("Stagflation unemployment chance", cfg["stag_unemployment"], "Chance of $0 at GO"),
        ("Hyperinflation (per month)", cfg["hyper_monthly_rate"], "Cagan threshold, Zimbabwe 2007"),
        ("Minimum cash reserve", cfg["min_reserve"], "x price index"),
        ("Reserve factor", cfg["reserve_factor"], "x the most expensive rent a player could owe"),
        ("Building rule", cfg["build_rule"], "Build on any owned street; even building"),
        ("Fixed comparison months", ", ".join(str(m) for m in cfg["horizon_months"]), ""),
    ]
    header_row(ws, 3, ["Setting", "Value", "Meaning"])
    for i, (a, b, c) in enumerate(rows, start=4):
        put(ws, i, 1, a, border=LINE)
        fmt = PCT if isinstance(b, float) and b < 1 and "rate" not in a.lower() else None
        if a.startswith(("Stagflation", "Hyperinflation")) or "speed" in a:
            fmt = PCT
        put(ws, i, 2, b, fmt=fmt, border=LINE, align=Alignment(horizontal="right"))
        put(ws, i, 3, c, border=LINE)
    widths(ws, [44, 14, 70])


# ----------------------------------------------------------------- Read Me

def sheet_readme(ws):
    put(ws, 1, 1, "Monopoly Economic Simulation - QED results", F_TITLE)
    lines = [
        ("Research question", "Does having more money actually make people wealthier during "
                              "inflationary periods?"),
        ("Experiment", "A simplified Monopoly game is used as a closed economy. 4 players "
                       "(households) earn a fixed wage when passing GO, pay rent (cost of living), "
                       "and invest in property. 250 games were simulated in each of 4 economic "
                       "scenarios, with identical dice in every scenario, so the economics are the "
                       "only difference."),
        ("Scenarios", "Normal: stable prices, $200 pay.  Monetary Expansion: $400 pay, prices "
                      "gradually rise toward 2x.  Stagflation: +9%/year prices, 8% unemployment.  "
                      "Hyperinflation: +50%/month prices."),
        ("Key measures", "Real net worth = net worth / price index (wealth in starting-economy "
                         "dollars).  Bankruptcy rate = share of the 4 players bankrupt.  Gini = "
                         "inequality (0 = equal, 0.75 = one player owns everything)."),
        ("Why months 3/6/12", "Every game ends with one winner, so at game end the bankruptcy rate "
                              "(75%) and Gini (0.75) are identical in every scenario. Comparing at "
                              "fixed months shows the real differences."),
        ("Key Results", "Averages per scenario, % difference from Normal, 95% confidence "
                        "intervals, and the typical (median) game."),
        ("Significance", "Which differences are statistically real (p < 0.05), in plain English."),
        ("Over Time", "Month-by-month averages for graphs, plus a chart of real net worth."),
        ("Robustness", "Whether each conclusion still holds when one assumption is changed."),
        ("Game Data", "Every one of the 1,000 games (filterable). Key Results averages are "
                      "formulas over this sheet."),
        ("Settings", "The exact parameters used."),
        ("Note", "Formulas calculate when the file is opened in Excel, Numbers or Google Sheets."),
    ]
    for i, (a, b) in enumerate(lines, start=3):
        put(ws, i, 1, a, F_BOLD, align=WRAP)
        put(ws, i, 2, b, align=WRAP)
        ws.row_dimensions[i].height = 15 * max(1, len(b) // 95 + 1)
    widths(ws, [22, 110])


# -------------------------------------------------------------------- main

def build(results=RESULTS, out=OUT):
    from analysis import load_config
    games = pd.read_csv(os.path.join(results, "games.csv"))
    ts = pd.read_csv(os.path.join(results, "timeseries.csv"))
    summary = pd.read_csv(os.path.join(results, "summary.csv"))
    tests = pd.read_csv(os.path.join(results, "stats_tests.csv"))
    claims = pd.read_csv(os.path.join(results, "robustness", "claims.csv"))
    ranks = pd.read_csv(os.path.join(results, "robustness", "rankings.csv"))
    with open(os.path.join(results, "config.json")) as f:
        cfg = json.load(f)["config"]
    cfg_obj = load_config(results)
    rpm = cfg["rounds_per_month"]

    wb = Workbook()
    readme = wb.active
    readme.title = "Read Me"
    sheet_readme(readme)
    letters, last_row = sheet_game_data(wb, games, rpm)
    sheet_key_results(wb, letters, last_row, summary, games, rpm)
    sheet_significance(wb, tests, summary)
    sheet_over_time(wb, ts, rpm, cfg_obj)
    sheet_robustness(wb, claims, ranks)
    sheet_settings(wb, cfg)
    # Order: Read Me, Key Results, Significance, Over Time, Robustness, Game Data, Settings
    order = ["Read Me", "Key Results", "Significance", "Over Time", "Robustness", "Game Data", "Settings"]
    wb._sheets = [wb[n] for n in order]
    wb.active = 0
    wb.save(out)
    return out


if __name__ == "__main__":
    print("Wrote", build())
