"""All simulation parameters and the four economic scenarios.

Every tunable number lives here. A `Config` object is passed into each game,
so robustness checks just build a modified copy (see `Config.with_changes`)
instead of touching global state.
"""
from __future__ import annotations

from dataclasses import dataclass, replace
from typing import Optional, Tuple

SCENARIOS = ("normal", "expansion", "stagflation", "hyperinflation")


@dataclass(frozen=True)
class Config:
    # --- Game setup -------------------------------------------------------
    n_players: int = 4
    starting_cash: int = 1500
    max_rounds: int = 300
    rounds_per_month: int = 4          # 1 month ~ 1 lap of the 29-space board
    include_rail_util: bool = True     # False -> 23-space board (robustness)
    # Fixed comparison points (game months). Bankruptcy rate, real net worth
    # and Gini are also reported at these times, because under "any_owned"
    # nearly every game ends with one winner, which makes the end-of-game
    # bankruptcy rate (0.75) and Gini (0.75) identical across scenarios.
    horizon_months: Tuple[int, ...] = (3, 6, 12)

    # --- Wages (GO pay is never scaled by the price index) ----------------
    normal_go_pay: int = 200
    expansion_go_pay: int = 400

    # --- Scenario economics ----------------------------------------------
    adjust_speed: float = 0.10         # expansion: share of gap to target closed per month
    stag_annual_rate: float = 0.09     # US 1973-81
    stag_unemployment: float = 0.08
    hyper_monthly_rate: float = 0.50   # Cagan threshold (Zimbabwe, Mar 2007)

    # --- Building rule ---------------------------------------------------
    # "any_owned": build on any unmortgaged street you own; even-building only
    #              among the streets of that group you own; a street can't be
    #              mortgaged while it has houses. (default)
    # "full_set":  standard Monopoly - full color group, no mortgages in it;
    #              a street can't be mortgaged while its group has houses.
    build_rule: str = "any_owned"

    # --- Strategy --------------------------------------------------------
    min_reserve: float = 150.0        # emergency-fund floor (x price index)
    reserve_factor: float = 1.0        # multiple of the most dangerous rent
    # Optional per-seat reserve factors (saver/investor extension). When None,
    # every player uses `reserve_factor` (STRATEGY_MODE = "standard").
    seat_reserve_factors: Optional[Tuple[float, ...]] = None

    def with_changes(self, **changes) -> "Config":
        return replace(self, **changes)

    def reserve_factor_for(self, player_id: int) -> float:
        if self.seat_reserve_factors is None:
            return self.reserve_factor
        return self.seat_reserve_factors[player_id]


@dataclass(frozen=True)
class ScenarioParams:
    name: str
    go_pay: int
    rule: str                  # "fixed" | "compound" | "expansion"
    rate_per_round: float      # used by "compound"
    target_index: float        # used by "expansion"
    adjust_speed: float        # used by "expansion"
    unemployment: float        # probability of $0 at GO


def scenario_params(name: str, cfg: Config) -> ScenarioParams:
    """Turn a scenario name into concrete per-round parameters.

    Per-round inflation rates are derived from the real-world rates here,
    never hard-coded, so changing `rounds_per_month` keeps them consistent.
    """
    rpm = cfg.rounds_per_month
    if name == "normal":
        return ScenarioParams(name, cfg.normal_go_pay, "fixed", 0.0, 1.0, 0.0, 0.0)

    if name == "expansion":
        target = cfg.expansion_go_pay / cfg.normal_go_pay  # quantity theory: 2x money -> 2x prices
        return ScenarioParams(name, cfg.expansion_go_pay, "expansion", 0.0,
                              target, cfg.adjust_speed, 0.0)

    if name == "stagflation":
        monthly = (1 + cfg.stag_annual_rate) ** (1 / 12) - 1
        per_round = (1 + monthly) ** (1 / rpm) - 1
        return ScenarioParams(name, cfg.normal_go_pay, "compound", per_round,
                              1.0, 0.0, cfg.stag_unemployment)

    if name == "hyperinflation":
        per_round = (1 + cfg.hyper_monthly_rate) ** (1 / rpm) - 1
        return ScenarioParams(name, cfg.normal_go_pay, "compound", per_round,
                              1.0, 0.0, 0.0)

    raise ValueError(f"Unknown scenario: {name!r}. Choose from {SCENARIOS}.")


def next_price_index(index: float, round_number: int, sp: ScenarioParams, cfg: Config) -> float:
    """Price index after the end of `round_number` (rounds are numbered from 1)."""
    if sp.rule == "compound":
        return index * (1 + sp.rate_per_round)
    if sp.rule == "expansion" and round_number % cfg.rounds_per_month == 0:
        return index + sp.adjust_speed * (sp.target_index - index)
    return index
