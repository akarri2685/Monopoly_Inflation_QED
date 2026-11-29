"""Build QED_Results.xlsx: the simple results workbook for the paper
(middle-school level: averages, medians, percents, and a same-dice fair test;
no confidence intervals or p-values - those are in QED_Results_Detailed.xlsx).

Run after run_experiments.py, analysis.py and robustness.py:
    python make_simple_workbook.py

Sheets
    Results               the main numbers, compared with Normal, plus the fair test
    What We Found         research question, findings, answer, limitations
    Math Connections      the math used in the project, with worked numbers
    Real World            Zimbabwe, Germany 1923, US 1970s, COVID stimulus checks
    Over Time             month-by-month averages (months 0-24) + chart
    Graphs                the six figures
    Did It Still Happen  robustness checks in plain words
    All Games             every game, simplified columns
    How It Works          the rules and settings in plain words
"""
from __future__ import annotations

import json
import math
import os

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.drawing.image import Image
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter

from analysis import load_config
from config import next_price_index, scenario_params
from make_paper_workbook import (CENTER, DEC1, DEC2, DEC3, F_BODY, F_BOLD, F_HEAD, F_NOTE,
                                 F_SECTION, F_TITLE, FIGURES, FILL_BAD, FILL_HEAD, FILL_MID,
                                 FILL_OK, FILL_SUB, INT, LINE, MONEY, PCT, PCT_SIGNED,
                                 RESEARCH_QUESTION, WRAP, header_row, prepare_games, put,
                                 widths, wrap_paragraph)

RESULTS = "results"
OUT = "QED_Results.xlsx"
SCEN = ["normal", "expansion", "stagflation", "hyperinflation"]
NAME = {"normal": "Normal", "expansion": "Monetary Expansion",
        "stagflation": "Stagflation", "hyperinflation": "Hyperinflation"}
HEAD = ["What we measured"] + [NAME[s] for s in SCEN]

PLAIN_SETTING = [  # robustness label prefix -> plain words
    ("Default settings", "Original rules (no change)"),
    ("RESERVE_FACTOR = 0.5", "Players keep a smaller safety cushion of cash"),
    ("RESERVE_FACTOR = 1.5", "Players keep a bigger safety cushion of cash"),
    ("MIN_RESERVE = 75", "Smaller emergency fund ($75)"),
    ("MIN_RESERVE = 300", "Bigger emergency fund ($300)"),
    ("2 players", "2 players instead of 4"),
    ("6 players", "6 players instead of 4"),
    ("Starting cash $750", "Start with less money ($750)"),
    ("Starting cash $3,000", "Start with more money ($3,000)"),
    ("Stagflation 13.5%/yr + 20%", "Stagflation: 13.5% a year AND 20% unemployment"),
    ("Stagflation 13.5%/yr", "Worse stagflation: 13.5% a year (the 1980 peak)"),
    ("Stagflation unemployment 20%", "Stagflation with 20% unemployment"),
    ("Hyperinflation 100%/month", "Worse hyperinflation: prices double every month"),
    ("ADJUST_SPEED = 0.05", "Expansion: prices catch up more slowly"),
    ("ADJUST_SPEED = 0.25", "Expansion: prices catch up faster"),
    ("No railroads/utilities", "Smaller board (no railroads or utilities)"),
    ("BUILD_RULE = full_set", "Standard Monopoly rule: need the full color set to build"),
]
PLAIN_CLAIM = {
    "C1": "Hyperinflation makes players poorer",
    "C2": "More money (Expansion) makes players richer",
    "C3": "Stagflation makes players poorer",
    "C4": "Hyperinflation makes players go broke sooner",
    "C5": "Hyperinflation makes the wealth gap bigger",
}
PLAIN_STATUS = {"Holds": ("Yes", FILL_OK), "Same direction, not significant": ("Mostly", FILL_MID)}


def plain_setting(label: str) -> str:
    for prefix, text in PLAIN_SETTING:
        if label.startswith(prefix):
            return text
    return label


def price_path(cfg, months):
    """Scheduled price of a $100 basket at each month (the same in every game)."""
    rpm = cfg.rounds_per_month
    out = {}
    for sc in SCEN:
        sp = scenario_params(sc, cfg)
        pi, vals = 1.0, {0: 100.0}
        for rnd in range(1, max(months) * rpm + 1):
            pi = next_price_index(pi, rnd, sp, cfg)
            if rnd % rpm == 0:
                vals[rnd // rpm] = 100 * pi
        out[sc] = vals
    return out


# -------------------------------------------------------------------- Results

def sheet_results(wb, g, cfg, prices):
    ws = wb.active
    ws.title = "Results"
    mean = g.groupby("scenario").mean(numeric_only=True)
    med = g.groupby("scenario").median(numeric_only=True)
    put(ws, 1, 1, "Results: 250 games in each economy (1,000 games total)", F_TITLE)
    put(ws, 2, 1, "Every economy used the same dice rolls, so the only difference between them is "
                  "the economy. \"Real wealth\" = what a player's money and property could buy at "
                  "the prices from the start of the game.", F_NOTE)

    rows = [
        ("Real wealth after 3 months (average)", "mean_real_net_worth_m3", MONEY, mean),
        ("Real wealth after 6 months (average)", "mean_real_net_worth_m6", MONEY, mean),
        ("Real wealth after 12 months (average)", "mean_real_net_worth_m12", MONEY, mean),
        ("Real wealth at the end of the game (average)", "final_mean_real_net_worth", MONEY, mean),
        ("Dollars held at the end, typical game (median)", "final_mean_nominal_net_worth", MONEY, med),
        ("Players broke after 3 months", "bankruptcy_rate_m3", PCT, mean),
        ("Players broke after 6 months", "bankruptcy_rate_m6", PCT, mean),
        ("Players broke after 12 months", "bankruptcy_rate_m12", PCT, mean),
        ("Month the first player went broke (average)", "first_bankruptcy_month", DEC1, mean),
        ("Wealth gap score after 3 months (average)", "gini_m3", DEC2, mean),
        ("Wealth gap score after 6 months (average)", "gini_m6", DEC2, mean),
        ("Wealth gap score after 12 months (average)", "gini_m12", DEC2, mean),
        ("Game length in months (average)", "months_played", DEC1, mean),
        ("Properties bought per game (average)", "properties_bought", DEC1, mean),
        ("Houses built per game (average)", "houses_built", DEC1, mean),
        ("Times a player was unemployed per game (average)", "unemployment_events", DEC1, mean),
    ]
    r = 4
    put(ws, r, 1, "A. The main numbers", F_SECTION)
    r += 1
    header_row(ws, r, HEAD)
    for label, key, fmt, table in rows:
        r += 1
        bold = F_BOLD if label.startswith("Real wealth") else F_BODY
        put(ws, r, 1, label, bold, border=LINE)
        for c, sc in enumerate(SCEN, start=2):
            put(ws, r, c, float(table.loc[sc, key]), bold, fmt=fmt, border=LINE)
    r += 1
    put(ws, r, 1, "Wealth gap score: 0 = everyone has the same; 0.75 = one player has everything "
                  "(the most possible with 4 players).", F_NOTE)

    r += 2
    put(ws, r, 1, "B. Compared with the Normal economy (percent change)", F_SECTION)
    r += 1
    header_row(ws, r, HEAD)
    for label, key, table in [
        ("Real wealth at the end of the game", "final_mean_real_net_worth", mean),
        ("Real wealth after 6 months", "mean_real_net_worth_m6", mean),
        ("Dollars held at the end, typical game", "final_mean_nominal_net_worth", med),
        ("Players broke after 6 months", "bankruptcy_rate_m6", mean),
        ("Properties bought per game", "properties_bought", mean),
        ("Houses built per game", "houses_built", mean),
    ]:
        r += 1
        put(ws, r, 1, label, border=LINE)
        base = table.loc["normal", key]
        for c, sc in enumerate(SCEN, start=2):
            put(ws, r, c, float((table.loc[sc, key] - base) / base), fmt=PCT_SIGNED, border=LINE)

    r += 2
    put(ws, r, 1, "C. Fair test: the same game, played in two economies", F_SECTION)
    r += 1
    put(ws, r, 1, "Game #1 in Normal and game #1 in Hyperinflation have exactly the same dice "
                  "rolls. So we can compare each game with its own twin. If an economy really "
                  "makes players poorer, it should happen in most of the 250 twin games - not "
                  "just on average.", F_NOTE)
    r += 1
    header_row(ws, r, HEAD)
    real = g.pivot(index="seed", columns="scenario", values="final_mean_real_net_worth")
    real6 = g.pivot(index="seed", columns="scenario", values="mean_real_net_worth_m6")
    broke = g.pivot(index="seed", columns="scenario", values="bankruptcy_rate_m6")
    fair_rows = [
        ("Games where players ended RICHER (real) than in the same Normal game", real, "gt"),
        ("Games where players were RICHER at month 6 than in the same Normal game", real6, "gt"),
        ("Games with MORE players broke at month 6 than the same Normal game", broke, "gt"),
        ("Games with the SAME number broke at month 6", broke, "eq"),
        ("Games with FEWER players broke at month 6 than the same Normal game", broke, "lt"),
    ]
    for label, table, op in fair_rows:
        r += 1
        put(ws, r, 1, label, border=LINE, align=WRAP)
        ws.row_dimensions[r].height = 28
        for c, sc in enumerate(SCEN, start=2):
            if sc == "normal":
                put(ws, r, c, "-", border=LINE, align=CENTER)
                continue
            x, n = table[sc], table["normal"]
            hits = int({"gt": (x > n), "eq": (x == n), "lt": (x < n)}[op].sum())
            put(ws, r, c, f"{hits} of {len(x)} ({hits / len(x):.0%})", border=LINE, align=CENTER)

    r += 2
    put(ws, r, 1, "D. What $100 of stuff costs (prices in each economy)", F_SECTION)
    r += 1
    header_row(ws, r, HEAD)
    for m in (0, 3, 6, 12, 24):
        r += 1
        put(ws, r, 1, "At the start" if m == 0 else f"After {m} months", border=LINE)
        for c, sc in enumerate(SCEN, start=2):
            put(ws, r, c, prices[sc][m], fmt=MONEY, border=LINE)
    r += 1
    put(ws, r, 1, "Paychecks stay at $200 ($400 in Expansion) no matter how high prices go.", F_NOTE)
    widths(ws, [62, 20, 20, 20, 20])
    ws.freeze_panes = "B4"


# -------------------------------------------------------------- What We Found

def sheet_found(wb, g, claims):
    ws = wb.create_sheet("What We Found")
    mean = g.groupby("scenario").mean(numeric_only=True)
    med = g.groupby("scenario").median(numeric_only=True)

    def m(sc, k):
        return mean.loc[sc, k]

    def ch(sc, k):
        return (m(sc, k) - m("normal", k)) / m("normal", k)

    real = g.pivot(index="seed", columns="scenario", values="final_mean_real_net_worth")
    twins = {sc: int((real[sc] > real["normal"]).sum()) for sc in SCEN[1:]}
    holds = claims.assign(yes=claims.status == "Holds").groupby("claim_id").yes.sum()
    n_set = claims.setting.nunique()
    rn, b6, g6 = "final_mean_real_net_worth", "bankruptcy_rate_m6", "gini_m6"

    r = 1
    put(ws, r, 1, "What we found", F_TITLE)
    r += 2
    put(ws, r, 1, "Research question", F_SECTION)
    r = wrap_paragraph(ws, r + 1, RESEARCH_QUESTION, F_BOLD, span=1)
    r = wrap_paragraph(ws, r, "In simpler words: when an economy has inflation, what happens to how "
                              "rich people really are, how many go broke, and how fair the wealth "
                              "is shared?", F_NOTE, span=1)
    r += 1
    put(ws, r, 1, "Findings", F_SECTION)
    r += 1
    findings = [
        f"1. More money did not mean more wealth. In the Monetary Expansion economy, players had "
        f"about {ch('expansion', 'final_mean_nominal_net_worth'):.0%} more dollars than in the "
        f"Normal economy, but those dollars only bought {ch('expansion', rn):.0%} more. Prices went "
        f"up too, so most of the extra money was cancelled out.",

        f"2. Hyperinflation made players much poorer. Prices grew 50% every month. The typical "
        f"player ended up holding ${med.loc['hyperinflation', 'final_mean_nominal_net_worth']:,.0f} "
        f"- over ten times more dollars than in Normal (${med.loc['normal', 'final_mean_nominal_net_worth']:,.0f}) "
        f"- but it could only buy ${m('hyperinflation', rn):,.0f} worth of starting-price stuff, "
        f"{abs(ch('hyperinflation', rn)):.0%} less than in Normal. In the fair test, hyperinflation "
        f"players were richer than their Normal twin game in {twins['hyperinflation']} of 250 games.",

        f"3. Stagflation (slow price rises plus unemployment) made players {abs(ch('stagflation', rn)):.0%} "
        f"poorer, even though they held about the same number of dollars as in Normal.",

        f"4. Hyperinflation made players go broke sooner. After 6 months, "
        f"{m('hyperinflation', b6):.0%} of hyperinflation players were broke, compared with "
        f"{m('normal', b6):.0%} in Normal. Stagflation ({m('stagflation', b6):.0%}) was about the "
        f"same as Normal. By month 12 most games were nearly over, so all economies looked similar "
        f"({m('normal', 'bankruptcy_rate_m12'):.0%} to {m('hyperinflation', 'bankruptcy_rate_m12'):.0%}).",

        f"5. Hyperinflation made the wealth gap a little bigger early on (score "
        f"{m('hyperinflation', g6):.2f} vs {m('normal', g6):.2f} at month 6). This was the smallest "
        f"effect: it stayed in the same direction when we changed the rules, but was clear in only "
        f"{int(holds.get('C5', 0))} of {n_set} rule changes.",

        f"6. Why it happens: paychecks stayed the same while prices rose, so players could not "
        f"afford to invest. Hyperinflation players bought {m('hyperinflation', 'properties_bought'):.0f} "
        f"properties per game instead of {m('normal', 'properties_bought'):.0f}, and built "
        f"{m('hyperinflation', 'houses_built'):.0f} houses instead of {m('normal', 'houses_built'):.0f}. "
        f"Their cash lost value, and they missed out on the rent that property earns.",

        f"7. The Expansion advantage only lasts while prices are catching up. When we made prices "
        f"catch up faster, or let games run long enough for prices to fully double, the advantage "
        f"disappeared. Extra money helps only while your income is growing faster than prices.",
    ]
    for text in findings:
        r = wrap_paragraph(ws, r, text, span=1, chars=120)
        r += 1

    put(ws, r, 1, "Is it just luck?", F_SECTION)
    r = wrap_paragraph(ws, r + 1,
                       f"No. We ran 250 games per economy, and every economy used the same dice, so "
                       f"luck was the same for everyone. The fair test on the Results sheet "
                       f"compares each game with its twin: Expansion players were richer in "
                       f"{twins['expansion']} of 250 twin games, Stagflation players were poorer in "
                       f"{250 - twins['stagflation']} of 250, and Hyperinflation players were poorer "
                       f"in {250 - twins['hyperinflation']} of 250. We also re-ran everything with "
                       f"{n_set - 1} different rule changes (see the 'Did It Still Happen' sheet).",
                       span=1, chars=120)
    r += 1
    put(ws, r, 1, "Answer to the research question", F_SECTION)
    r = wrap_paragraph(ws, r + 1,
                       "Inflation changed how rich players really were much more than how many "
                       "dollars they had. Extra money made players richer only while their income "
                       "grew faster than prices. Stagflation made players poorer without making more "
                       "of them go broke. Hyperinflation made players much poorer, made them go "
                       "broke sooner, and slightly widened the wealth gap. What mattered was not how "
                       "much money players had, but how fast their income grew compared with prices.",
                       F_BOLD, span=1, chars=120)
    r += 1
    put(ws, r, 1, "Limits of this project", F_SECTION)
    r += 1
    for text in [
        "- Monopoly is a very simple economy: no jobs to change, no taxes, no banks or government.",
        "- The results compare the economies with each other; they don't predict real dollar amounts.",
        "- Paychecks never rise in the game. In real life wages rise a little during inflation, so "
        "the real effect is usually smaller.",
        "- How fast prices catch up in the Expansion economy is our own assumption.",
        "- Every game ends with one winner, so we compare the economies at months 3, 6 and 12.",
    ]:
        r = wrap_paragraph(ws, r, text, span=1, chars=120)
    widths(ws, [125])


# ------------------------------------------------------------ Math Connections

def sheet_math(wb, g, cfg):
    ws = wb.create_sheet("Math Connections")
    mean = g.groupby("scenario").mean(numeric_only=True)
    med = g.groupby("scenario").median(numeric_only=True)
    hyper = g[g.scenario == "hyperinflation"]
    top = hyper.loc[hyper.final_mean_nominal_net_worth.idxmax()]
    per_round_h = 1.5 ** (1 / cfg.rounds_per_month) - 1
    monthly_s = 1.09 ** (1 / 12) - 1
    lap_theory = 29 / 7
    lap_measured = mean.loc["normal", "avg_rounds_per_lap"]
    items = [
        ("Exponents and compound growth",
         f"Hyperinflation raises prices 50% each month, so after n months prices are multiplied by "
         f"1.5^n. After 12 months: 1.5^12 = {1.5 ** 12:,.1f}, so a $100 item costs "
         f"${100 * 1.5 ** 12:,.0f}. This is the same math as compound interest. Stagflation's "
         f"9% a year grows the same way: 1.09^n."),
        ("Roots (fractional exponents)",
         f"The game changes prices every round, and 4 rounds = 1 month. To get 50% per month we "
         f"need a round rate r where (1 + r)^4 = 1.5, so r = 1.5^(1/4) - 1 = {per_round_h:.2%} per "
         f"round (the fourth root). Stagflation per month: 1.09^(1/12) - 1 = {monthly_s:.2%}."),
        ("Doubling time (logarithms)",
         f"How long until prices double? Solve 1.5^n = 2: n = log 2 / log 1.5 = "
         f"{math.log(2) / math.log(1.5):.2f} months. For 9% a year: log 2 / log 1.09 = "
         f"{math.log(2) / math.log(1.09):.1f} years (the 'rule of 72' shortcut gives 72 / 9 = 8)."),
        ("Geometric sequences (exponential decay)",
         f"In the Expansion economy, prices close 10% of the gap to 2x each month, so the gap is "
         f"multiplied by 0.9 every month: price = 2 - 0.9^n. After 12 months: 2 - 0.9^12 = "
         f"{2 - 0.9 ** 12:.3f}. Half the gap is gone when 0.9^n = 0.5, n = "
         f"{math.log(0.5) / math.log(0.9):.1f} months."),
        ("Ratios and percents: nominal vs real",
         f"Real wealth = dollars held / price level. Example: an Expansion player with $4,000 when "
         f"prices are 1.6x can buy $4,000 / 1.6 = $2,500 of starting-price stuff. Percent change = "
         f"(new - old) / old. Expansion's real wealth: ({mean.loc['expansion', 'final_mean_real_net_worth']:,.0f} "
         f"- {mean.loc['normal', 'final_mean_real_net_worth']:,.0f}) / "
         f"{mean.loc['normal', 'final_mean_real_net_worth']:,.0f} = "
         f"{(mean.loc['expansion', 'final_mean_real_net_worth'] / mean.loc['normal', 'final_mean_real_net_worth'] - 1):+.0%}."),
        ("Probability and expected value",
         f"Two dice have 36 outcomes; a 7 is the most likely roll (6 / 36 = 16.7%) and the average "
         f"roll is 7. So one lap of the 29-space board should take 29 / 7 = {lap_theory:.2f} rounds. "
         f"The simulation measured {lap_measured:.2f} rounds - theory and experiment match. That is "
         f"why 4 rounds = 1 month (one lap = one paycheck)."),
        ("Mean vs median (outliers)",
         f"Hyperinflation's average dollars held was ${mean.loc['hyperinflation', 'final_mean_nominal_net_worth']:,.0f}, "
         f"but the median was only ${med.loc['hyperinflation', 'final_mean_nominal_net_worth']:,.0f}. "
         f"One game (#{int(top.seed)}) lasted {top.rounds_played / cfg.rounds_per_month:.0f} months "
         f"and reached ${top.final_mean_nominal_net_worth:,.0f}, pulling the mean up. When there is "
         f"an outlier, the median shows the typical case better."),
        ("Measuring fairness: the Gini coefficient",
         "The wealth gap score adds up the differences between every pair of players and divides "
         "by 2 x n^2 x the average: G = sum|xi - xj| / (2 n^2 mean). If everyone is equal, G = 0. "
         "If one of 4 players has everything, G = (n - 1) / n = 3/4 = 0.75."),
        ("Logarithmic scale graphs",
         "On a log scale each grid line is 10x the one below. Exponential growth (like 1.5^n) "
         "becomes a straight line, which is why the hyperinflation price graph is straight."),
        ("Experiments, samples and fair tests",
         "One game can be lucky or unlucky, so we ran 250 games per economy (1,000 total). The more "
         "games, the closer the average gets to the true value (the law of large numbers). Using "
         "the same dice in every economy is a controlled experiment: only one thing changes."),
    ]
    put(ws, 1, 1, "Math connections", F_TITLE)
    put(ws, 2, 1, "The math behind the simulation, with numbers from this project.", F_NOTE)
    header_row(ws, 4, ["Math topic", "How it is used in this project"])
    r = 4
    for topic, text in items:
        r += 1
        put(ws, r, 1, topic, F_BOLD, align=WRAP, border=LINE)
        put(ws, r, 2, text, align=WRAP, border=LINE)
        ws.row_dimensions[r].height = 14 * max(2, -(-len(text) // 95))
    widths(ws, [30, 105])


# ------------------------------------------------------------------ Real World

REAL_WORLD = [
    ("Zimbabwe, 2007-2009 (hyperinflation)",
     "Zimbabwe's government printed huge amounts of money. Prices rose so fast that economist "
     "Steve Hanke estimated monthly inflation reached 79.6 billion percent in November 2008, and "
     "the country printed a 100 trillion dollar bank note. In 2009 Zimbabwe stopped using its own "
     "currency and switched to foreign money such as the US dollar. People's savings in Zimbabwe "
     "dollars became almost worthless.",
     "Our hyperinflation economy uses 50% a month - the level economists use to define "
     "hyperinflation (Phillip Cagan) - which is far milder than Zimbabwe's peak. Even so, players "
     "holding cash with fixed pay lost most of their real wealth, just like Zimbabwean savers."),
    ("Germany, 1923 (hyperinflation)",
     "After World War I, Germany printed money to pay its bills. By late 1923 prices were rising "
     "so fast that workers rushed to spend their pay before it lost value, and people's life "
     "savings became worthless.",
     "Same pattern as our game: the more dollars people held, the less those dollars were worth. "
     "People who owned land, buildings or goods were better protected than people with cash - like "
     "our players who owned property."),
    ("United States, 1970s (stagflation)",
     "The US had high inflation and high unemployment at the same time. Inflation reached about "
     "13.5% in 1980, and unemployment was around 9% in 1975.",
     "Our stagflation economy is based on this period (9% a year, 8% unemployment), and we also "
     "tested the 1980 peak of 13.5%. In the game, stagflation made players about 10% poorer in real "
     "terms even though they had about the same number of dollars - their money just bought less."),
    ("COVID stimulus checks, 2020-2021",
     "The US government sent three stimulus payments ($1,200, $600 and $1,400 per eligible adult). "
     "Inflation later reached 9.1% in June 2022, the highest since 1981. From June 2021 to June "
     "2022, average pay after adjusting for prices fell 3.6% - paychecks grew, but prices grew "
     "faster. A Federal Reserve Bank of San Francisco study estimated that pandemic relief spending "
     "added about 3 percentage points to US inflation by the end of 2021 (other economists "
     "estimated less, and supply problems also raised prices).",
     "This is like our Monetary Expansion economy: extra money helps at first, but as prices catch "
     "up the advantage shrinks. One difference: stimulus checks were one-time payments, while our "
     "game doubled income permanently."),
    ("The Cantillon effect (an economics idea from the 1700s)",
     "Economist Richard Cantillon noticed that when new money is created, the people who get it "
     "first can spend it before prices rise. People who get it later find prices already higher.",
     "Our Expansion players were richer only while prices were still catching up. When prices "
     "caught up quickly, the advantage disappeared - the Cantillon effect in action."),
]
TAKEAWAYS = [
    "Look at real value, not the number of dollars. Having more money only matters if it can buy more.",
    "A raise that is smaller than inflation is really a pay cut.",
    "Inflation hurts people with fixed incomes and cash savings the most.",
    "Owning things that earn income (like rental property) can help protect against inflation.",
    "Printing more money does not create more wealth - it mostly raises prices.",
]
SOURCES = [
    "Hanke, S. 'What hyperinflation looks like', Johns Hopkins Magazine (2009): "
    "https://magazine.jhu.edu/2009/08/27/what-hyperinflation-looks-like",
    "'Hyperinflation in Zimbabwe', Wikipedia: https://en.wikipedia.org/wiki/Hyperinflation_in_Zimbabwe",
    "Jorda, O. et al. 'Why Is U.S. Inflation Higher than in Other Countries?', FRBSF Economic Letter "
    "2022-07: https://www.frbsf.org/research-and-insights/publications/economic-letter/2022/03/"
    "why-is-us-inflation-higher-than-in-other-countries/",
    "US Bureau of Labor Statistics, 'Real average hourly earnings down 3.6 percent over the 12 months "
    "ending June 2022': https://www.bls.gov/opub/ted/2022/real-average-hourly-earnings-down-3-6-"
    "percent-over-the-12-months-ending-june-2022.htm",
    "US Bureau of Labor Statistics, Consumer Price Index news release for June 2022 (published July 13, 2022).",
    "IRS, Economic Impact Payments: https://www.irs.gov/coronavirus/economic-impact-payments",
    "Cagan, P. 'The Monetary Dynamics of Hyperinflation' (1956) - definition of hyperinflation (50% a month).",
]


def sheet_real_world(wb):
    ws = wb.create_sheet("Real World")
    put(ws, 1, 1, "Real-world connections", F_TITLE)
    put(ws, 2, 1, "Check each fact against its source before citing it in the paper.", F_NOTE)
    header_row(ws, 4, ["Event", "What happened", "How it connects to our results"])
    r = 4
    for event, what, link in REAL_WORLD:
        r += 1
        put(ws, r, 1, event, F_BOLD, align=WRAP, border=LINE)
        put(ws, r, 2, what, align=WRAP, border=LINE)
        put(ws, r, 3, link, align=WRAP, border=LINE)
        ws.row_dimensions[r].height = 14 * max(3, -(-max(len(what), len(link)) // 60))
    r += 2
    put(ws, r, 1, "What to take away from this project", F_SECTION)
    for t in TAKEAWAYS:
        r += 1
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        put(ws, r, 1, f"- {t}")
    r += 2
    put(ws, r, 1, "Sources", F_SECTION)
    for s in SOURCES:
        r += 1
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        put(ws, r, 1, s, F_NOTE, align=WRAP)
        ws.row_dimensions[r].height = 26
    widths(ws, [30, 65, 65])


# ------------------------------------------------------------------ Over Time

def sheet_over_time(wb, ts, prices):
    ws = wb.create_sheet("Over Time")
    put(ws, 1, 1, "Month by month (average of 250 games per economy)", F_TITLE)
    put(ws, 2, 1, "After a game ends, its final values are kept for the later months.", F_NOTE)
    ts = ts[ts["month"] <= 24]
    per_game = ts.groupby(["scenario", "seed", "month"]).agg(
        real=("real_net_worth", "mean"), broke=("bankrupt", "mean"), gap=("gini", "first"))
    by_month = per_game.groupby(["scenario", "month"]).mean()
    months = [int(m) for m in sorted(ts["month"].unique())]
    blocks = [("Real wealth (average, $)", "real", MONEY),
              ("Players broke", "broke", PCT),
              ("Wealth gap score", "gap", DEC2),
              ("Cost of $100 of stuff", "price", MONEY)]
    head_r, sub_r = 4, 5
    put(ws, sub_r, 1, "Month", F_HEAD, fill=FILL_HEAD, align=CENTER)
    col, block_col = 2, {}
    for title, key, _ in blocks:
        ws.merge_cells(start_row=head_r, start_column=col, end_row=head_r, end_column=col + 3)
        put(ws, head_r, col, title, F_BOLD, fill=FILL_SUB, align=CENTER)
        block_col[key] = col
        for i, sc in enumerate(SCEN):
            put(ws, sub_r, col + i, NAME[sc], F_HEAD, fill=FILL_HEAD, align=CENTER)
        col += 4
    ws.row_dimensions[sub_r].height = 30
    for j, mth in enumerate(months):
        r = sub_r + 1 + j
        put(ws, r, 1, mth, fmt="0")
        for _, key, fmt in blocks:
            for i, sc in enumerate(SCEN):
                v = prices[sc][mth] if key == "price" else by_month.loc[(sc, mth), key]
                put(ws, r, block_col[key] + i, float(v), fmt=fmt)
    last = sub_r + len(months)
    widths(ws, [8] + [14] * 16)
    ws.freeze_panes = ws.cell(row=sub_r + 1, column=2)

    chart = LineChart()
    chart.title = "Real wealth over time"
    chart.y_axis.title = "Real wealth (starting-price $)"
    chart.x_axis.title = "Month"
    chart.height, chart.width = 9, 18
    chart.add_data(Reference(ws, min_col=block_col["real"], max_col=block_col["real"] + 3,
                             min_row=sub_r, max_row=last), titles_from_data=True)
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


# --------------------------------------------------------------------- Graphs

PLAIN_CAPTIONS = {
    "1_bankruptcy_rate.png": "Graph 1. How many players went broke after 3, 6 and 12 months.",
    "2_real_net_worth.png": "Graph 2. Real wealth over time - what players' money could actually buy.",
    "3_gini.png": "Graph 3. The wealth gap over time (0 = equal, 0.75 = one player has everything).",
    "4_game_duration.png": "Graph 4. How long the games lasted (box plot).",
    "5_nominal_vs_real.png": "Graph 5. Dollars held vs what they can buy: more money is not more wealth.",
    "6_price_index.png": "Graph 6. How fast prices rose in each economy.",
}


def sheet_graphs(wb, results):
    ws = wb.create_sheet("Graphs")
    put(ws, 1, 1, "Graphs (also saved as picture files in results/figures/)", F_TITLE)
    r = 3
    for fname, _ in FIGURES:
        path = os.path.join(results, "figures", fname)
        if not os.path.exists(path):
            continue
        put(ws, r, 1, PLAIN_CAPTIONS[fname], F_BOLD)
        img = Image(path)
        scale = 860 / img.width
        img.width, img.height = int(img.width * scale), int(img.height * scale)
        ws.add_image(img, f"A{r + 1}")
        r += int(img.height / 20) + 4
    widths(ws, [16] * 12)


# --------------------------------------------------------- Did It Still Happen

def sheet_robustness(wb, claims):
    ws = wb.create_sheet("Did It Still Happen")
    put(ws, 1, 1, "Did the results still happen when we changed the rules?", F_TITLE)
    put(ws, 2, 1, "We re-ran all four economies (100 games each, same dice) with one rule changed at "
                  "a time. Yes = it clearly happened again.  Mostly = it went the same way but the "
                  "difference was small.  No = it did not happen.", F_NOTE)
    ids = list(PLAIN_CLAIM)
    header_row(ws, 4, ["Rule we changed"] + [PLAIN_CLAIM[c] for c in ids], height=44)
    settings = list(dict.fromkeys(claims.setting))
    r = 4
    yes = {c: 0 for c in ids}
    for s in settings:
        r += 1
        put(ws, r, 1, plain_setting(s), border=LINE)
        for j, cid in enumerate(ids, start=2):
            status = claims[(claims.setting == s) & (claims.claim_id == cid)].status.iloc[0]
            word, fill = PLAIN_STATUS.get(status, ("No", FILL_BAD))
            yes[cid] += word == "Yes"
            put(ws, r, j, word, fill=fill, border=LINE, align=CENTER)
    r += 1
    put(ws, r, 1, "How many times it clearly happened", F_BOLD)
    for j, cid in enumerate(ids, start=2):
        put(ws, r, j, f"{yes[cid]} of {len(settings)}", F_BOLD, align=CENTER)
    r += 2
    for text in [
        "Hyperinflation making players poorer happened every single time - the strongest result.",
        "The Expansion advantage did NOT happen when prices caught up fast, or under the standard "
        "building rule (games lasted about 5 years, so prices fully doubled). Extra money only helps "
        "while prices are still catching up.",
        "Under the standard building rule almost nobody went broke by month 6 in any economy, so "
        "there was nothing to compare there.",
        "The wealth gap result was the weakest: it always went the same way, but was often small.",
    ]:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
        put(ws, r, 1, "- " + text, align=WRAP)
        ws.row_dimensions[r].height = 28
        r += 1
    widths(ws, [52, 20, 20, 20, 20, 20])


# ------------------------------------------------------------------ All Games

ALL_COLS = [
    ("scenario_name", "Economy", "@"),
    ("seed", "Game #", INT),
    ("months_played", "Game length (months)", DEC1),
    ("n_bankrupt", "Players broke (of 4)", INT),
    ("first_bankruptcy_month", "First player broke (month)", DEC1),
    ("bankruptcy_rate_m6", "Players broke after 6 months", PCT),
    ("mean_real_net_worth_m6", "Real wealth after 6 months", MONEY),
    ("mean_real_net_worth_m12", "Real wealth after 12 months", MONEY),
    ("final_mean_real_net_worth", "Real wealth at end", MONEY),
    ("final_mean_nominal_net_worth", "Dollars held at end", MONEY),
    ("gini_m6", "Wealth gap after 6 months", DEC2),
    ("final_price_index", "Prices at end (start = 1)", DEC2),
    ("properties_bought", "Properties bought", INT),
    ("houses_built", "Houses built", INT),
]


def sheet_all_games(wb, g):
    ws = wb.create_sheet("All Games")
    d = g.sort_values(["order", "seed"])
    header_row(ws, 1, [h for _, h, _ in ALL_COLS], height=44)
    for r, row in enumerate(d.itertuples(index=False), start=2):
        rec = row._asdict()
        for c, (key, _, fmt) in enumerate(ALL_COLS, start=1):
            v = rec[key]
            v = None if isinstance(v, float) and np.isnan(v) else (v.item() if hasattr(v, "item") else v)
            put(ws, r, c, v, fmt=fmt)
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(ALL_COLS))}{len(d) + 1}"
    widths(ws, [20, 8] + [14] * (len(ALL_COLS) - 2))


# --------------------------------------------------------------- How It Works

def sheet_how(wb, cfg):
    ws = wb.create_sheet("How It Works")
    put(ws, 1, 1, "How the simulation works", F_TITLE)
    rows = [
        ("The game", "A simplified Monopoly board with GO and the 28 properties (no Chance, jail or "
                     "taxes). 4 players, each starting with $1,500."),
        ("Players = households", "Passing GO = a paycheck. Paying rent = cost of living. Buying "
                                 "property = investing. Going bankrupt = going broke."),
        ("Time", "A round = every player takes one turn. 4 rounds = 1 month, because it takes about "
                 "4 rounds to go around the board once (one paycheck per month)."),
        ("Everyone plays the same way", "Buy a property if you will still have a safety cushion of "
                                        "cash left; build at most one house per turn; no trading."),
        ("Normal economy", "Paycheck $200. Prices never change."),
        ("Monetary Expansion", "Paycheck doubles to $400. Prices slowly rise toward 2x (they close "
                               "10% of the gap each month)."),
        ("Stagflation", "Paycheck $200. Prices rise 9% a year (like the US in the 1970s). 8% chance "
                        "of being unemployed (no paycheck) each time you pass GO."),
        ("Hyperinflation", "Paycheck $200. Prices rise 50% every month (like Zimbabwe 2007-2009, but "
                           "milder)."),
        ("Paychecks never rise", "Wages stay the same even when prices go up. This is on purpose, to "
                                 "see what inflation does to people whose pay doesn't keep up."),
        ("Fair test", "250 games per economy (1,000 total). Game #1 has the same dice rolls in every "
                      "economy, game #2 too, and so on."),
        ("Game ends", "When only one player is left, or after 300 rounds (this never happened)."),
        ("Real wealth", "Cash + property + houses, divided by the price level, so it shows what the "
                        "wealth can buy at starting prices."),
    ]
    header_row(ws, 3, ["Topic", "Explanation"])
    for i, (a, b) in enumerate(rows, start=4):
        put(ws, i, 1, a, F_BOLD, align=WRAP, border=LINE)
        put(ws, i, 2, b, align=WRAP, border=LINE)
        ws.row_dimensions[i].height = 14 * max(1, -(-len(b) // 95))
    widths(ws, [28, 105])


# ----------------------------------------------------------------------- main

def build(results=RESULTS, out=OUT):
    games = pd.read_csv(os.path.join(results, "games.csv"))
    ts = pd.read_csv(os.path.join(results, "timeseries.csv"))
    claims = pd.read_csv(os.path.join(results, "robustness", "claims.csv"))
    with open(os.path.join(results, "config.json")) as f:
        rpm = json.load(f)["config"]["rounds_per_month"]
    cfg = load_config(results)
    g = prepare_games(games, rpm)
    prices = price_path(cfg, [24])

    wb = Workbook()
    sheet_results(wb, g, cfg, prices)
    sheet_found(wb, g, claims)
    sheet_math(wb, g, cfg)
    sheet_real_world(wb)
    sheet_over_time(wb, ts, prices)
    sheet_graphs(wb, results)
    sheet_robustness(wb, claims)
    sheet_all_games(wb, g)
    sheet_how(wb, cfg)
    wb.active = 0
    wb.save(out)
    return out


if __name__ == "__main__":
    print("Wrote", build())
