"""Tests from spec section 11, plus a few extra rule checks."""
from __future__ import annotations

import math
import os
import sys

import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import board as B  # noqa: E402
import strategy as S  # noqa: E402
from config import SCENARIOS, Config, next_price_index, scenario_params  # noqa: E402
from game import Game  # noqa: E402

NY = 14  # New York Avenue
ORANGE = [12, 13, 14]


def price_index_after(scenario: str, rounds: int, cfg: Config = Config()) -> float:
    sp = scenario_params(scenario, cfg)
    pi = 1.0
    for r in range(1, rounds + 1):
        pi = next_price_index(pi, r, sp, cfg)
    return pi


# --- Reproducibility & fair comparison ----------------------------------------

@pytest.mark.parametrize("scenario", SCENARIOS)
def test_same_seed_same_result(scenario):
    a = Game(scenario, 7).run()
    b = Game(scenario, 7).run()
    assert a.summary == b.summary
    assert a.timeseries == b.timeseries


@pytest.mark.parametrize("seed", range(10))
def test_dice_sequence_identical_across_scenarios(seed):
    games = {sc: Game(sc, seed) for sc in SCENARIOS}
    for g in games.values():
        g.run()
    for pid in range(4):
        seqs = [g.players[pid].rolls for g in games.values()]
        shortest = min(len(s) for s in seqs)
        assert shortest > 0
        # A player who went bankrupt earlier has a shorter, but identical, prefix.
        for s in seqs:
            assert s[:shortest] == seqs[0][:shortest]


# --- Price index ---------------------------------------------------------------

def test_hyperinflation_one_month():
    assert price_index_after("hyperinflation", 4) == pytest.approx(1.50, abs=0.01)


def test_stagflation_one_year():
    assert price_index_after("stagflation", 48) == pytest.approx(1.09, abs=0.01)


def test_expansion_path():
    assert price_index_after("expansion", 4) == pytest.approx(1.10, abs=0.001)
    assert price_index_after("expansion", 24) == pytest.approx(1.47, abs=0.01)
    assert price_index_after("expansion", 48) == pytest.approx(1.718, abs=0.01)
    assert price_index_after("expansion", 96) == pytest.approx(1.92, abs=0.01)
    # Only moves at month boundaries.
    assert price_index_after("expansion", 3) == 1.0
    assert all(price_index_after("expansion", r) <= 2.0 for r in range(0, 301))


def test_expansion_never_exceeds_target_in_games():
    for seed in range(5):
        g = Game("expansion", seed)
        g.run()
        assert all(row["price_index"] <= 2.0 for row in g.timeseries)


def test_normal_prices_fixed_and_always_paid():
    for seed in range(10):
        g = Game("normal", seed)
        res = g.run()
        assert all(row["price_index"] == 1.0 for row in g.timeseries)
        assert res.summary["unemployment_events"] == 0
        assert g.ledger.go_paid == 200 * sum(p.laps for p in g.players)


def test_unemployment_only_in_stagflation():
    for sc in SCENARIOS:
        events = sum(Game(sc, s).run().summary["unemployment_events"] for s in range(20))
        if sc == "stagflation":
            assert events > 0
        else:
            assert events == 0


def test_stagflation_unemployment_rate_about_8_percent():
    events = laps = 0
    for s in range(60):
        g = Game("stagflation", s)
        g.run()
        events += g.unemployment_events
        laps += sum(p.laps for p in g.players)
    assert events / laps == pytest.approx(0.08, abs=0.015)


def test_extreme_hyperinflation_stays_finite():
    cfg = Config(hyper_monthly_rate=1.0)
    for seed in range(5):
        res = Game("hyperinflation", seed, cfg).run()
        for row in res.timeseries:
            assert math.isfinite(row["price_index"])
            assert math.isfinite(row["real_net_worth"])
            assert math.isfinite(row["gini"])


# --- Reserve ------------------------------------------------------------------

def test_reserve_floor_with_no_opponent_property():
    g = Game("hyperinflation", 0)
    for pi in (1.0, 3.7, 1e6):
        g.price_index = pi
        assert S.reserve(g, g.players[0]) == pytest.approx(150 * pi)


def test_reserve_three_house_new_york():
    g = Game("normal", 0)
    for i in ORANGE:
        g.owner[i] = 1
    g.houses[NY] = 3
    assert S.reserve(g, g.players[0]) == 600
    # Your own property is not a danger.
    assert S.reserve(g, g.players[1]) == 150


def test_reserve_ignores_mortgaged_and_uses_worst_utility_roll():
    g = Game("normal", 0)
    g.owner[8] = 1          # Electric Company
    assert S.reserve(g, g.players[0]) == 150   # 4 x 12 = 48 < floor
    g.owner[21] = 1         # both utilities -> 10 x 12 = 120
    g.owner[28] = 2         # Boardwalk, unimproved: $50
    g.owner[27] = 2         # full dark blue -> $100
    g.houses[28] = 5        # (artificial) hotel on Boardwalk: $2000
    assert S.reserve(g, g.players[0]) == 2000
    g.houses[28] = 0
    g.mortgaged[28] = True
    assert S.reserve(g, g.players[0]) == 150


# --- Rent rules -----------------------------------------------------------------

def test_street_rent_doubles_for_full_group():
    g = Game("normal", 0)
    g.owner[27] = 1
    assert g.rent(27, 7) == 35
    g.owner[28] = 1
    assert g.rent(27, 7) == 70
    g.mortgaged[28] = True
    assert g.rent(27, 7) == 35   # no doubling if any of the group is mortgaged


def test_railroad_and_utility_rent():
    g = Game("normal", 0)
    rails = [3, 11, 18, 26]
    for n, i in enumerate(rails, start=1):
        g.owner[i] = 1
        assert g.rent(3, 7) == B.RAILROAD_RENT[n - 1]
    g.mortgaged[11] = True        # mortgaged railroads still count
    assert g.rent(3, 7) == 200
    g.owner[8] = 2
    assert g.rent(8, 9) == 36
    g.owner[21] = 2
    assert g.rent(8, 9) == 90


def test_rent_scales_with_price_index():
    g = Game("normal", 0)
    g.owner[NY] = 1
    g.price_index = 2.5
    assert g.rent(NY, 7) == 40     # 16 x 2.5
    g.price_index = 0.01
    assert g.rent(NY, 7) == 1      # minimum $1


def test_mortgage_and_unmortgage_values():
    s = B.Board()[28]  # Boardwalk 400
    assert B.mortgage_value(s, 1.0) == 200
    assert B.unmortgage_cost(s, 1.0) == 220
    assert B.mortgage_value(s, 1.5) == 300
    assert B.unmortgage_cost(s, 1.5) == 330
    assert B.house_sale_value(s, 1.0) == 100


# --- Building, liquidation, bankruptcy ------------------------------------------

def test_build_return_per_dollar():
    b = B.Board()
    assert S.build_return(b[28], 0) == pytest.approx((200 - 50) / 200)    # Boardwalk 0.75
    assert S.build_return(b[14], 2) == pytest.approx((600 - 220) / 100)   # New York 3.8


def test_build_order_best_return_and_reserve():
    g = Game("normal", 0)
    p = g.players[0]
    for i in ORANGE:
        g.owner[i] = 0
    p.cash = 10_000
    order = []
    for _ in range(6):
        before = list(g.houses)
        S.try_build(g, p)
        order.append(next(i for i in range(29) if g.houses[i] != before[i]))
    # Level 0: NY 0.64 > St. James = Tennessee 0.56 (tie -> lower index).
    # Level 1: NY 1.40 > St. James = Tennessee 1.30.
    assert order == [14, 12, 13, 14, 12, 13]
    assert [g.houses[i] for i in ORANGE] == [2, 2, 2]
    p.cash = 240           # 240 - 100 = 140 < 150 reserve -> no build
    S.try_build(g, p)
    assert [g.houses[i] for i in ORANGE] == [2, 2, 2]


def test_best_return_across_groups():
    g = Game("normal", 0)
    p = g.players[0]
    for i in [1, 2, 14, 28]:     # Mediterranean, Baltic, New York, Boardwalk
        g.owner[i] = 0
    p.cash = 10_000
    S.try_build(g, p)
    assert g.houses[28] == 1     # Boardwalk 0.75 beats NY 0.64 and Baltic 0.32


def test_any_owned_allows_single_street_and_keeps_owned_streets_even():
    g = Game("normal", 0)
    p = g.players[0]
    g.owner[12] = 0               # St. James
    g.owner[14] = 0               # New York; Tennessee belongs to someone else
    g.owner[13] = 1
    p.cash = 10_000
    for _ in range(4):
        S.try_build(g, p)
    assert (g.houses[12], g.houses[13], g.houses[14]) == (2, 0, 2)
    assert not g.can_build(1, 13) or g.houses[13] == 0  # opponent unaffected


def test_any_owned_new_purchase_must_catch_up():
    # Built Boardwalk alone, then bought Park Place: only Park Place may be built
    # until it catches up to within one house.
    g = Game("normal", 0)
    p = g.players[0]
    g.owner[28] = 0
    g.houses[28] = 3
    g.owner[27] = 0
    assert g.can_build(0, 27) and not g.can_build(0, 28)
    p.cash = 10_000
    for _ in range(2):
        S.try_build(g, p)
    assert (g.houses[27], g.houses[28]) == (2, 3)
    assert not g.can_build(0, 28)          # Boardwalk is already one ahead
    S.try_build(g, p)
    assert (g.houses[27], g.houses[28]) == (3, 3)
    assert g.can_build(0, 28)


def test_any_owned_mortgaged_peer_caps_building():
    g = Game("normal", 0)
    p = g.players[0]
    g.owner[12] = g.owner[14] = 0
    g.mortgaged[12] = True
    p.cash = 10_000
    for _ in range(5):
        S.try_build(g, p)
    assert g.houses[14] == 1 and g.houses[12] == 0


def test_full_set_rule_requires_whole_group():
    g = Game("normal", 0, Config(build_rule="full_set"))
    p = g.players[0]
    g.owner[12] = g.owner[14] = 0
    p.cash = 10_000
    S.try_build(g, p)
    assert sum(g.houses) == 0
    g.owner[13] = 0
    S.try_build(g, p)
    assert g.houses[14] == 1


def test_mortgage_rule_depends_on_build_rule():
    for rule, allowed in (("any_owned", True), ("full_set", False)):
        g = Game("normal", 0, Config(build_rule=rule))
        for i in ORANGE:
            g.owner[i] = 0
        g.houses[14] = 1
        assert not g.can_mortgage(14)          # never with houses on it
        assert g.can_mortgage(12) is allowed   # sibling: only under any_owned


def test_liquidation_sells_evenly_then_mortgages():
    g = Game("normal", 0)
    p = g.players[0]
    for i in ORANGE:
        g.owner[i] = 0
        g.houses[i] = 2
    g.owner[3] = 0                 # a railroad
    p.cash = 0
    S.liquidate(g, p, 150)          # each house sells for 50 -> 3 houses
    assert sorted(g.houses[i] for i in ORANGE) == [1, 1, 1]
    assert [g.houses[i] for i in ORANGE] == [1, 1, 1]
    assert p.cash == 150
    assert not any(g.mortgaged)
    S.liquidate(g, p, 150 + 150 + 100)  # sells remaining 3 houses (150), then mortgages
    assert sum(g.houses) == 0
    # Cheapest current price first: St. James (180) before the railroad (200).
    assert g.mortgaged[12]
    assert p.cash >= 400


def test_bankruptcy_returns_property_to_bank_and_pays_creditor():
    g = Game("normal", 0)
    debtor, creditor = g.players[0], g.players[1]
    for i in ORANGE:
        g.owner[i] = 0
        g.houses[i] = 1
    debtor.cash = 10
    before = creditor.cash
    g.pay(debtor, creditor, 100_000)
    assert debtor.bankrupt and debtor.cash == 0
    assert all(g.owner[i] is None and g.houses[i] == 0 and not g.mortgaged[i] for i in ORANGE)
    # Creditor gets cash left after liquidation: 10 + 3 houses x 50 + 3 mortgages (90+90+100)
    assert creditor.cash - before == 10 + 150 + 280


# --- Whole-game invariants and accounting ----------------------------------------

@pytest.mark.parametrize("build_rule", ["any_owned", "full_set"])
@pytest.mark.parametrize("scenario", SCENARIOS)
def test_invariants_hold_every_turn(scenario, build_rule):
    # check_invariants=True asserts even building, no mortgaged street with
    # houses (and the full-set conditions under that rule), no negative cash,
    # and exact money accounting after every turn.
    cfg = Config(build_rule=build_rule)
    for seed in range(40):
        Game(scenario, seed, cfg, check_invariants=True).run()


@pytest.mark.parametrize("scenario", SCENARIOS)
def test_money_accounting(scenario):
    for seed in range(10):
        g = Game(scenario, seed)
        g.run()
        change = sum(p.cash for p in g.players) - 4 * 1500
        assert change == g.ledger.go_paid - g.ledger.paid_to_bank + g.ledger.received_from_bank


def test_timeseries_carried_forward_to_max_rounds():
    for sc in SCENARIOS:
        for seed in range(10):
            g = Game(sc, seed)
            res = g.run()
            rounds = sorted({r["round"] for r in res.timeseries})
            assert rounds == list(range(0, 301, 4))
            assert len(res.timeseries) == len(rounds) * 4
            over = [r for r in res.timeseries if r["game_over"]]
            if res.summary["end_reason"] == "timeout":
                assert not over
            else:
                assert all(r["round"] >= res.summary["rounds_played"] for r in over)


def test_bankrupt_players_have_zero_net_worth():
    for seed in range(20):
        res = Game("hyperinflation", seed).run()
        for row in res.timeseries:
            if row["bankrupt"]:
                assert row["net_worth"] == 0 and row["cash"] == 0


def test_small_board_without_rail_and_utilities():
    cfg = Config(include_rail_util=False)
    g = Game("normal", 0, cfg, check_invariants=True)
    assert g.board.size == 23
    assert all(s.kind in ("go", "street") for s in g.board.spaces)
    g.run()


# --- Fixed-horizon measurements and the experiment runner -------------------------

def test_horizon_measurements_match_timeseries():
    for sc in SCENARIOS:
        res = Game(sc, 3).run()
        for m in (3, 6, 12):
            rows = [r for r in res.timeseries if r["round"] == m * 4]
            assert res.summary[f"bankruptcy_rate_m{m}"] == sum(r["bankrupt"] for r in rows) / 4
            assert res.summary[f"gini_m{m}"] == rows[0]["gini"]
            assert res.summary[f"mean_real_net_worth_m{m}"] == pytest.approx(
                sum(r["real_net_worth"] for r in rows) / 4)


def test_parallel_and_serial_runs_identical():
    from run_experiments import run_games
    cfg = Config()
    g1, t1 = run_games(SCENARIOS, range(6), cfg, workers=1)
    g2, t2 = run_games(SCENARIOS, range(6), cfg, workers=3)
    assert g1.equals(g2) and t1.equals(t2)


# --- Analysis ---------------------------------------------------------------------

def test_bootstrap_ci_reproducible_and_brackets_mean():
    import numpy as np
    from analysis import bootstrap_ci
    x = np.arange(100, dtype=float)
    assert bootstrap_ci(x) == bootstrap_ci(x)
    lo, hi = bootstrap_ci(x)
    assert lo < x.mean() < hi


def test_holm_adjustment():
    from analysis import holm
    assert holm([0.01, 0.04, 0.03]) == pytest.approx([0.03, 0.06, 0.06])


def test_analysis_end_to_end(tmp_path):
    import analysis
    from run_experiments import main
    out = tmp_path / "res"
    main(["--games", "8", "--out", str(out), "--workers", "1"])
    analysis.run(str(out), max_month=24)
    for f in ["summary.csv", "stats_tests.csv", "all_games.xlsx"]:
        assert (out / f).exists()
    assert len(list((out / "figures").glob("*.png"))) == 6


def test_robustness_quick(tmp_path):
    import pandas as pd
    import robustness
    robustness.run(6, ["players", "board"], str(tmp_path))
    ranks = pd.read_csv(tmp_path / "rankings.csv")
    assert list(ranks["check"]) == ["baseline", "players", "players", "board"]
    assert (ranks.iloc[0][[c for c in ranks.columns if c.endswith("baseline?")]] == "Yes").all()
    claims = pd.read_csv(tmp_path / "claims.csv")
    assert len(claims) == 4 * len(robustness.CLAIMS)


def test_ranking_highest_first():
    import pandas as pd
    from robustness import ranking
    s = pd.Series({"normal": 2.0, "expansion": 3.0, "stagflation": 2.0, "hyperinflation": 1.0})
    assert ranking(s) == "E > N = S > H"


def test_paper_workbook_builds(tmp_path):
    import analysis
    import make_paper_workbook
    import robustness
    from openpyxl import load_workbook
    from run_experiments import main
    out = tmp_path / "res"
    main(["--games", "8", "--out", str(out), "--workers", "1"])
    analysis.run(str(out), max_month=24)
    robustness.run(5, ["players"], str(out / "robustness"))
    path = make_paper_workbook.build(str(out), str(tmp_path / "paper.xlsx"))
    wb = load_workbook(path)
    assert "Question & Conclusions" in wb.sheetnames and len(wb.sheetnames) == 12
    import make_simple_workbook
    simple = load_workbook(make_simple_workbook.build(str(out), str(tmp_path / "simple.xlsx")))
    assert simple.sheetnames[0] == "Results" and "Math Connections" in simple.sheetnames
    formulas = [c for ws in simple for row in ws.iter_rows() for c in row
                if isinstance(c.value, str) and c.value.startswith("=")]
    assert not formulas  # plain values only, so every viewer shows the numbers
