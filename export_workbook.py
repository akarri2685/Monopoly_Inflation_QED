"""Build a readable Excel workbook from results/games.csv.

Sheets:
    Averages        one column per scenario; every number is an Excel formula
                    over that scenario's sheet, so it recalculates if edited
    Normal, Expansion, Stagflation, Hyperinflation
                    one row per game (all 250), every per-game statistic

Usage:
    python export_workbook.py                 # reads results/games.csv
    python export_workbook.py --results other_folder
(run_experiments.py also calls this automatically after each run.)
"""
from __future__ import annotations

import argparse
import json
import os
from typing import List, Tuple

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

FONT = "Arial"
MONEY = '$#,##0;-$#,##0;"-"'
PCT = "0.0%"
DEC2 = "#,##0.00"
DEC3 = "0.000"
INT = "#,##0"

SHEET_NAMES = {"normal": "Normal", "expansion": "Expansion",
               "stagflation": "Stagflation", "hyperinflation": "Hyperinflation"}


def game_columns(horizons: List[int]) -> List[Tuple[str, str, str]]:
    """(csv column, header, number format) for the per-game sheets."""
    cols = [
        ("seed", "Game (seed)", INT),
        ("end_reason", "How it ended", "@"),
        ("rounds_played", "Rounds played", INT),
        ("winner_id", "Winner (player #)", "0"),
        ("n_bankrupt", "Players bankrupt", INT),
        ("bankruptcy_rate", "Bankruptcy rate", PCT),
        ("first_bankruptcy_round", "First bankruptcy (round)", INT),
        ("final_price_index", "Final price index", DEC2),
        ("final_total_cash", "Final total cash ($)", MONEY),
        ("final_mean_nominal_net_worth", "Final mean net worth ($)", MONEY),
        ("final_mean_real_net_worth", "Final mean REAL net worth ($, starting prices)", MONEY),
        ("final_gini", "Final Gini", DEC3),
        ("properties_bought", "Properties bought", INT),
        ("houses_built", "Houses built", INT),
        ("unemployment_events", "Unemployment events", INT),
        ("avg_rounds_per_lap", "Rounds per lap", DEC2),
    ]
    for m in horizons:
        cols += [
            (f"bankruptcy_rate_m{m}", f"Month {m}: bankruptcy rate", PCT),
            (f"mean_real_net_worth_m{m}", f"Month {m}: mean REAL net worth ($)", MONEY),
            (f"gini_m{m}", f"Month {m}: Gini", DEC3),
            (f"price_index_m{m}", f"Month {m}: price index", DEC2),
            (f"game_over_m{m}", f"Month {m}: game already over?", "@"),
        ]
    return cols


def average_rows(horizons: List[int]) -> List[Tuple[str, str, str, str]]:
    """(label, csv column, formula kind, number format) for the Averages sheet.
    kind: 'avg' = AVERAGE, 'count:<text>' = number of games with that text,
          'share:<text>' = share of games with that text."""
    rows = [
        ("Games played", "seed", "count_all", INT),
        ("Games ending with a winner", "end_reason", "count:winner", INT),
        ("Games ending in a timeout (300 rounds)", "end_reason", "count:timeout", INT),
        ("Rounds played", "rounds_played", "avg", DEC2),
        ("Players bankrupt (of 4)", "n_bankrupt", "avg", DEC2),
        ("Bankruptcy rate", "bankruptcy_rate", "avg", PCT),
        ("First bankruptcy (round; games with one)", "first_bankruptcy_round", "avg", DEC2),
        ("Final price index", "final_price_index", "avg", DEC2),
        ("Final total cash ($)", "final_total_cash", "avg", MONEY),
        ("Final mean net worth ($)", "final_mean_nominal_net_worth", "avg", MONEY),
        ("Final mean REAL net worth ($, starting prices)", "final_mean_real_net_worth", "avg", MONEY),
        ("Final Gini", "final_gini", "avg", DEC3),
        ("Properties bought", "properties_bought", "avg", DEC2),
        ("Houses built", "houses_built", "avg", DEC2),
        ("Unemployment events", "unemployment_events", "avg", DEC2),
        ("Rounds per lap", "avg_rounds_per_lap", "avg", DEC2),
    ]
    for m in horizons:
        rows += [
            (f"Month {m}: bankruptcy rate", f"bankruptcy_rate_m{m}", "avg", PCT),
            (f"Month {m}: mean REAL net worth ($)", f"mean_real_net_worth_m{m}", "avg", MONEY),
            (f"Month {m}: Gini", f"gini_m{m}", "avg", DEC3),
            (f"Month {m}: price index", f"price_index_m{m}", "avg", DEC2),
            (f"Month {m}: share of games already over", f"game_over_m{m}", "share:Yes", PCT),
        ]
    return rows


HEADER_FILL = PatternFill("solid", fgColor="1F3864")
HEADER_FONT = Font(name=FONT, bold=True, color="FFFFFF")
BODY_FONT = Font(name=FONT)
BOLD = Font(name=FONT, bold=True)
NOTE_FONT = Font(name=FONT, italic=True, color="555555")
THIN = Border(bottom=Side(style="thin", color="BBBBBB"))


def _style_header(cell) -> None:
    cell.font = HEADER_FONT
    cell.fill = HEADER_FILL
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")


def write_scenario_sheet(ws, df: pd.DataFrame, cols) -> None:
    for c, (_, header, _) in enumerate(cols, start=1):
        _style_header(ws.cell(row=1, column=c, value=header))
    for r, (_, row) in enumerate(df.iterrows(), start=2):
        for c, (key, _, fmt) in enumerate(cols, start=1):
            v = row[key]
            if pd.isna(v):
                v = None                      # blank cell (e.g. no bankruptcy)
            elif key.startswith("game_over"):
                v = "Yes" if bool(v) else "No"
            elif hasattr(v, "item"):
                v = v.item()                  # numpy -> plain Python
            cell = ws.cell(row=r, column=c, value=v)
            cell.font = BODY_FONT
            cell.number_format = fmt
    ws.row_dimensions[1].height = 48
    for c in range(1, len(cols) + 1):
        ws.column_dimensions[get_column_letter(c)].width = 14
    ws.freeze_panes = "B2"


def build_workbook(results_dir: str, out_path: str | None = None) -> str:
    games = pd.read_csv(os.path.join(results_dir, "games.csv"))
    horizons = [3, 6, 12]
    cfg_path = os.path.join(results_dir, "config.json")
    if os.path.exists(cfg_path):
        with open(cfg_path) as f:
            horizons = list(json.load(f)["config"].get("horizon_months", horizons))
    horizons = [m for m in horizons if f"bankruptcy_rate_m{m}" in games]

    cols = game_columns(horizons)
    col_letter = {key: get_column_letter(i) for i, (key, _, _) in enumerate(cols, start=1)}
    scenarios = [s for s in SHEET_NAMES if s in set(games["scenario"])]

    wb = Workbook()
    avg = wb.active
    avg.title = "Averages"

    last_rows = {}
    for sc in scenarios:
        df = games[games["scenario"] == sc].sort_values("seed")
        ws = wb.create_sheet(SHEET_NAMES[sc])
        write_scenario_sheet(ws, df, cols)
        last_rows[sc] = len(df) + 1

    # --- Averages sheet ------------------------------------------------------
    avg["A1"] = "Monopoly economic simulation: averages across all games"
    avg["A1"].font = Font(name=FONT, bold=True, size=14)
    avg["A2"] = ("Each number is an Excel formula over the scenario's sheet (one row per game). "
                 "Real net worth = net worth / price index, in starting-economy dollars.")
    avg["A2"].font = NOTE_FONT

    header_row = 4
    _style_header(avg.cell(row=header_row, column=1, value="Measure"))
    for c, sc in enumerate(scenarios, start=2):
        _style_header(avg.cell(row=header_row, column=c, value=SHEET_NAMES[sc]))

    for r, (label, key, kind, fmt) in enumerate(average_rows(horizons), start=header_row + 1):
        avg.cell(row=r, column=1, value=label).font = BOLD if "REAL" in label else BODY_FONT
        for c, sc in enumerate(scenarios, start=2):
            rng = f"'{SHEET_NAMES[sc]}'!${col_letter[key]}$2:${col_letter[key]}${last_rows[sc]}"
            if kind == "avg":
                formula = f"=AVERAGE({rng})"
            elif kind == "count_all":
                formula = f"=COUNT({rng})"
            elif kind.startswith("count:"):
                formula = f'=COUNTIF({rng},"{kind[6:]}")'
            else:  # share:
                formula = f'=COUNTIF({rng},"{kind[6:]}")/COUNTA({rng})'
            cell = avg.cell(row=r, column=c, value=formula)
            cell.number_format = fmt
            cell.font = BOLD if "REAL" in label else BODY_FONT
            cell.border = THIN
        avg.cell(row=r, column=1).border = THIN

    note_row = header_row + len(average_rows(horizons)) + 2
    notes = [
        "Notes",
        "- Every scenario uses the same seeds (0-249), so game N has identical dice rolls in every scenario.",
        "- 4 rounds = 1 month (about one lap of the board = one GO paycheck).",
        "- 'First bankruptcy' averages only the games that had a bankruptcy (blank cells are skipped).",
        "- Month 3/6/12 values for games that had already ended are the final values carried forward,",
        "  including the price index at the moment the game ended.",
        "- With one winner among 4 players, the bankruptcy rate is 75% and the Gini is 0.75.",
    ]
    for i, text in enumerate(notes):
        cell = avg.cell(row=note_row + i, column=1, value=text)
        cell.font = BOLD if i == 0 else NOTE_FONT

    avg.column_dimensions["A"].width = 48
    for c in range(2, len(scenarios) + 2):
        avg.column_dimensions[get_column_letter(c)].width = 17
    avg.row_dimensions[header_row].height = 24
    avg.freeze_panes = avg.cell(row=header_row + 1, column=2)

    out_path = out_path or os.path.join(results_dir, "all_games.xlsx")
    wb.save(out_path)
    return out_path


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--results", default="results", help="folder containing games.csv")
    ap.add_argument("--out", default=None, help="output .xlsx path (default: <results>/all_games.xlsx)")
    args = ap.parse_args()
    print("Wrote", build_workbook(args.results, args.out))
