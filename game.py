"""The game engine: one simulated game of the simplified Monopoly economy.

Usage:
    g = Game("stagflation", seed=7)
    result = g.run()          # GameResult with a per-game summary + time series

All state changes that move money go through the methods in the
"Bank operations" section, which also keep a ledger for the accounting test.
"""
from __future__ import annotations

import random
from dataclasses import dataclass, field
from typing import Callable, Dict, List, Optional

import board as B
import metrics as M
import strategy as S
from config import Config, next_price_index, scenario_params


@dataclass
class Player:
    id: int
    cash: int
    dice_rng: random.Random
    unemp_rng: random.Random
    pos: int = 0
    bankrupt: bool = False
    bankrupt_round: Optional[int] = None
    turns_taken: int = 0
    laps: int = 0                      # times passed or landed on GO
    distance: int = 0                  # total spaces moved
    rolls: List[int] = field(default_factory=list)


@dataclass
class Ledger:
    """Money that enters or leaves the players' hands (for the accounting test)."""
    go_paid: int = 0
    paid_to_bank: int = 0
    received_from_bank: int = 0


@dataclass
class GameResult:
    summary: Dict[str, object]
    timeseries: List[Dict[str, object]]


class Game:
    def __init__(self, scenario: str, seed: int, cfg: Optional[Config] = None,
                 verbose: bool = False, log: Callable[[str], None] = print,
                 check_invariants: bool = False):
        self.cfg = cfg or Config()
        self.scenario = scenario
        self.seed = seed
        self.sp = scenario_params(scenario, self.cfg)
        self.board = B.Board(self.cfg.include_rail_util)
        self.verbose = verbose
        self._log = log
        self.check_invariants = check_invariants

        self.players = [
            Player(i, self.cfg.starting_cash,
                   dice_rng=random.Random(seed * 1000 + i),
                   unemp_rng=random.Random(seed * 1000 + 500 + i))
            for i in range(self.cfg.n_players)
        ]
        n = self.board.size
        self.owner: List[Optional[int]] = [None] * n
        self.houses: List[int] = [0] * n
        self.mortgaged: List[bool] = [False] * n

        self.price_index = 1.0
        self.round = 0
        self.ledger = Ledger()
        self.end_reason: Optional[str] = None
        self.winner_id: Optional[int] = None
        self.properties_bought = 0
        self.houses_built = 0
        self.unemployment_events = 0
        self.timeseries: List[Dict[str, object]] = []

    # ------------------------------------------------------------------ helpers

    def log(self, msg: str) -> None:
        if self.verbose:
            self._log(msg)

    def active_players(self) -> List[Player]:
        return [p for p in self.players if not p.bankrupt]

    def properties_of(self, pid: int) -> List[int]:
        return [i for i, o in enumerate(self.owner) if o == pid]

    def group_of(self, idx: int) -> List[int]:
        return self.board.groups[self.board[idx].group]

    def group_house_count(self, idx: int) -> int:
        """Houses on the whole color group of `idx` (0 for railroads/utilities)."""
        if self.board[idx].kind != "street":
            return 0
        return sum(self.houses[i] for i in self.group_of(idx))

    def owns_full_group(self, pid: int, idx: int) -> bool:
        return all(self.owner[i] == pid for i in self.group_of(idx))

    def build_peers(self, pid: int, idx: int) -> List[int]:
        """Streets the even-building rule compares `idx` against."""
        group = self.group_of(idx)
        if self.cfg.build_rule == "full_set":
            return group
        # Ambiguity resolved: "streets in that group that the player owns"
        # includes mortgaged ones (they have 0 houses, so they hold the others
        # to at most 1 house until unmortgaged).
        return [i for i in group if self.owner[i] == pid]

    def can_build(self, pid: int, idx: int) -> bool:
        """Is it legal for `pid` to add a house (or hotel) on `idx`?"""
        space = self.board[idx]
        if (space.kind != "street" or self.owner[idx] != pid
                or self.mortgaged[idx] or self.houses[idx] >= B.HOTEL):
            return False
        if self.cfg.build_rule == "full_set":
            group = self.group_of(idx)
            if not self.owns_full_group(pid, idx) or any(self.mortgaged[i] for i in group):
                return False
        elif self.cfg.build_rule != "any_owned":
            raise ValueError(f"Unknown build_rule {self.cfg.build_rule!r}")
        # Even building: can't get more than 1 house ahead of a peer.
        return self.houses[idx] <= min(self.houses[i] for i in self.build_peers(pid, idx))

    def can_mortgage(self, idx: int) -> bool:
        if self.mortgaged[idx]:
            return False
        if self.cfg.build_rule == "full_set":
            return self.group_house_count(idx) == 0
        return self.houses[idx] == 0

    def rent(self, idx: int, dice_total: int) -> int:
        """Rent owed on landing at `idx` (assumes an owner exists), current prices."""
        space = self.board[idx]
        owner = self.owner[idx]
        pi = self.price_index
        if space.kind == "street":
            h = self.houses[idx]
            if h > 0:
                return B.scale(space.rents[h], pi)
            base = space.rents[0]
            group = self.group_of(idx)
            if self.owns_full_group(owner, idx) and not any(self.mortgaged[i] for i in group):
                base *= 2
            return B.scale(base, pi)
        if space.kind == "railroad":
            # Count all railroads the owner holds, mortgaged or not (standard rule).
            n = sum(1 for i in self.group_of(idx) if self.owner[i] == owner)
            return B.scale(B.RAILROAD_RENT[n - 1], pi)
        if space.kind == "utility":
            n = sum(1 for i in self.group_of(idx) if self.owner[i] == owner)
            # Ambiguity resolved: utility rent is scaled by the price index too
            # (spec: "all amounts x current price index").
            return B.scale(B.UTILITY_MULT[n - 1] * dice_total, pi)
        return 0

    # ---------------------------------------------------------- bank operations

    def _pay_bank(self, p: Player, amount: int) -> None:
        p.cash -= amount
        self.ledger.paid_to_bank += amount

    def _receive_from_bank(self, p: Player, amount: int) -> None:
        p.cash += amount
        self.ledger.received_from_bank += amount

    def buy(self, p: Player, idx: int) -> None:
        cost = B.price(self.board[idx], self.price_index)
        self._pay_bank(p, cost)
        self.owner[idx] = p.id
        self.properties_bought += 1
        self.log(f"    P{p.id} buys {self.board[idx].name} for ${cost:,}")

    def build_house(self, p: Player, idx: int) -> None:
        assert self.can_build(p.id, idx), "illegal build (even-building or ownership rule)"
        cost = B.house_cost(self.board[idx], self.price_index)
        self._pay_bank(p, cost)
        self.houses[idx] += 1
        self.houses_built += 1
        what = "a hotel" if self.houses[idx] == B.HOTEL else f"house #{self.houses[idx]}"
        self.log(f"    P{p.id} builds {what} on {self.board[idx].name} for ${cost:,}")

    def sell_house(self, p: Player, idx: int) -> None:
        peers = self.build_peers(p.id, idx)
        assert self.houses[idx] > 0 and self.houses[idx] == max(self.houses[i] for i in peers), \
            "uneven selling: must sell from the street with the most houses"
        value = B.house_sale_value(self.board[idx], self.price_index)
        self.houses[idx] -= 1
        self._receive_from_bank(p, value)
        self.log(f"    P{p.id} sells a house on {self.board[idx].name} for ${value:,}")

    def mortgage(self, p: Player, idx: int) -> None:
        assert self.can_mortgage(idx), "mortgage not allowed while houses stand"
        value = B.mortgage_value(self.board[idx], self.price_index)
        self.mortgaged[idx] = True
        self._receive_from_bank(p, value)
        self.log(f"    P{p.id} mortgages {self.board[idx].name} for ${value:,}")

    def unmortgage(self, p: Player, idx: int) -> None:
        cost = B.unmortgage_cost(self.board[idx], self.price_index)
        self._pay_bank(p, cost)
        self.mortgaged[idx] = False
        self.log(f"    P{p.id} unmortgages {self.board[idx].name} for ${cost:,}")

    # ----------------------------------------------------- payments / bankruptcy

    def pay(self, debtor: Player, creditor: Optional[Player], amount: int) -> None:
        """Debtor pays `amount` to another player (or to the bank if None),
        liquidating assets if needed and going bankrupt if that isn't enough."""
        if debtor.cash < amount:
            S.liquidate(self, debtor, amount)
        if debtor.cash >= amount:
            debtor.cash -= amount
            if creditor is None:
                self.ledger.paid_to_bank += amount
            else:
                creditor.cash += amount
            return
        self.go_bankrupt(debtor, creditor)

    def go_bankrupt(self, p: Player, creditor: Optional[Player]) -> None:
        leftover = p.cash
        if creditor is None:
            self.ledger.paid_to_bank += leftover
        else:
            creditor.cash += leftover
        p.cash = 0
        # All properties return to the bank, unmortgaged and with no houses.
        for idx in self.properties_of(p.id):
            self.owner[idx] = None
            self.houses[idx] = 0
            self.mortgaged[idx] = False
        p.bankrupt = True
        p.bankrupt_round = self.round
        to = "the bank" if creditor is None else f"P{creditor.id}"
        self.log(f"    *** P{p.id} is BANKRUPT (gives remaining ${leftover:,} to {to})")

    # ------------------------------------------------------------------- turns

    def roll(self, p: Player) -> int:
        d1 = p.dice_rng.randint(1, 6)
        d2 = p.dice_rng.randint(1, 6)
        p.rolls.append(d1 + d2)
        return d1 + d2  # no extra turn on doubles (no jail on this board)

    def collect_go_pay(self, p: Player) -> None:
        p.laps += 1
        # Unemployment draws use their own RNG so they never shift dice rolls.
        if self.sp.unemployment > 0 and p.unemp_rng.random() < self.sp.unemployment:
            self.unemployment_events += 1
            self.log(f"    P{p.id} passes GO but is UNEMPLOYED: $0")
            return
        p.cash += self.sp.go_pay
        self.ledger.go_paid += self.sp.go_pay
        self.log(f"    P{p.id} passes GO: +${self.sp.go_pay}")

    def take_turn(self, p: Player) -> None:
        p.turns_taken += 1
        total = self.roll(p)
        p.distance += total
        new_pos = p.pos + total
        if new_pos >= self.board.size:  # rolls are <= 12 < board size: at most one lap
            new_pos -= self.board.size
            self.collect_go_pay(p)
        p.pos = new_pos
        space = self.board[new_pos]
        self.log(f"  P{p.id} rolls {total} -> {space.name}  (cash ${p.cash:,}, "
                 f"reserve ${S.reserve(self, p):,.0f})")

        if space.kind != "go":
            owner = self.owner[new_pos]
            if owner is None:
                if S.should_buy(self, p, new_pos):
                    self.buy(p, new_pos)
                else:
                    self.log(f"    P{p.id} passes on {space.name} "
                             f"(${B.price(space, self.price_index):,})")
            elif owner != p.id and not self.mortgaged[new_pos]:
                amount = self.rent(new_pos, total)
                self.log(f"    P{p.id} owes ${amount:,} rent to P{owner}")
                self.pay(p, self.players[owner], amount)

        if not p.bankrupt:
            S.try_unmortgage(self, p)
            S.try_build(self, p)

        if self.check_invariants:
            self.assert_invariants()

    # ------------------------------------------------------------- main loop

    def run(self) -> GameResult:
        self.record_checkpoint(game_over=False)  # round 0
        while self.end_reason is None:
            self.round += 1
            self.log(f"--- Round {self.round} | price index {self.price_index:,.4f} ---")
            for p in self.players:
                if p.bankrupt:
                    continue
                self.take_turn(p)
                if len(self.active_players()) == 1:
                    self.end_reason = "winner"
                    self.winner_id = self.active_players()[0].id
                    break
            if self.end_reason is None:
                self.price_index = next_price_index(self.price_index, self.round, self.sp, self.cfg)
                if self.round % self.cfg.rounds_per_month == 0:
                    self.record_checkpoint(game_over=False)
                if self.round >= self.cfg.max_rounds:
                    self.end_reason = "timeout"

        self.fill_timeseries_after_end()
        self.log(f"=== Game over after {self.round} rounds: {self.end_reason}"
                 + (f" (P{self.winner_id} wins)" if self.winner_id is not None else "") + " ===")
        return GameResult(self.summary(), self.timeseries)

    # ---------------------------------------------------------- measurements

    def net_worths(self) -> List[int]:
        return [M.net_worth(self, p) for p in self.players]

    def snapshot(self, round_number: int, game_over: bool) -> List[Dict[str, object]]:
        nws = self.net_worths()
        gini = M.gini(nws)
        total_cash = sum(p.cash for p in self.players)
        n_active = len(self.active_players())
        rows = []
        for p, nw in zip(self.players, nws):
            rows.append({
                "scenario": self.scenario, "seed": self.seed,
                "round": round_number, "month": round_number / self.cfg.rounds_per_month,
                "price_index": self.price_index, "total_cash": total_cash,
                "n_active": n_active, "gini": gini, "game_over": game_over,
                "player": p.id, "bankrupt": p.bankrupt, "cash": p.cash,
                "net_worth": nw, "real_net_worth": nw / self.price_index,
            })
        return rows

    def record_checkpoint(self, game_over: bool) -> None:
        self.timeseries.extend(self.snapshot(self.round, game_over))

    def fill_timeseries_after_end(self) -> None:
        """Carry final values forward to max_rounds so averages over games aren't
        biased by games that ended early. Rows after the end get game_over=True."""
        if self.end_reason == "timeout":
            return
        rpm = self.cfg.rounds_per_month
        # The checkpoint at the end round itself wasn't recorded (the game
        # stopped mid-round), so start at the first boundary >= the end round.
        next_checkpoint = -(-self.round // rpm) * rpm
        for r in range(next_checkpoint, self.cfg.max_rounds + 1, rpm):
            self.timeseries.extend(self.snapshot(r, game_over=True))

    def summary(self) -> Dict[str, object]:
        nws = self.net_worths()
        n = len(self.players)
        bankrupt_rounds = [p.bankrupt_round for p in self.players if p.bankrupt]
        n_bankrupt = len(bankrupt_rounds)
        # Rounds per lap = board size / average spaces moved per turn. (Counting
        # completed laps instead would ignore the unfinished last lap, which
        # biases the figure upward in short games.)
        laps = [self.board.size * p.turns_taken / p.distance
                for p in self.players if p.distance > 0]
        summary = {
            "scenario": self.scenario, "seed": self.seed,
            "end_reason": self.end_reason, "rounds_played": self.round,
            "winner_id": self.winner_id, "n_bankrupt": n_bankrupt,
            "bankruptcy_rate": n_bankrupt / n,
            "first_bankruptcy_round": min(bankrupt_rounds) if bankrupt_rounds else None,
            "final_price_index": self.price_index,
            "final_total_cash": sum(p.cash for p in self.players),
            "final_mean_nominal_net_worth": sum(nws) / n,
            "final_mean_real_net_worth": sum(nws) / n / self.price_index,
            "final_gini": M.gini(nws),
            "properties_bought": self.properties_bought,
            "houses_built": self.houses_built,
            "unemployment_events": self.unemployment_events,
            "avg_rounds_per_lap": sum(laps) / len(laps) if laps else None,
        }
        summary.update(self.horizon_measurements())
        return summary

    def horizon_measurements(self) -> Dict[str, object]:
        """Bankruptcy rate, mean real net worth, Gini and price index at each
        fixed horizon month, read from the (carried-forward) time series."""
        out: Dict[str, object] = {}
        rpm = self.cfg.rounds_per_month
        for m in self.cfg.horizon_months:
            rows = [r for r in self.timeseries if r["round"] == m * rpm]
            if not rows:  # horizon beyond max_rounds
                continue
            n = len(rows)
            out[f"bankruptcy_rate_m{m}"] = sum(r["bankrupt"] for r in rows) / n
            out[f"mean_real_net_worth_m{m}"] = sum(r["real_net_worth"] for r in rows) / n
            out[f"gini_m{m}"] = rows[0]["gini"]
            out[f"price_index_m{m}"] = rows[0]["price_index"]
            out[f"game_over_m{m}"] = rows[0]["game_over"]
        return out

    # ------------------------------------------------------------ invariants

    def assert_invariants(self) -> None:
        for p in self.players:
            assert p.cash >= 0, f"P{p.id} has negative cash"
            if p.bankrupt:
                assert p.cash == 0 and not self.properties_of(p.id)
        full_set = self.cfg.build_rule == "full_set"
        for i, h in enumerate(self.houses):
            assert 0 <= h <= B.HOTEL
            if h == 0:
                continue
            assert self.owner[i] is not None, "houses on a bank-owned street"
            assert not self.mortgaged[i], f"mortgaged street with houses: {self.board[i].name}"
            if full_set:
                # Under "any_owned" a gap can appear by *buying* a new street in
                # a group you've already built on; the even rule there is
                # enforced at each build/sale (see build_house / sell_house).
                peers = [self.houses[j] for j in self.build_peers(self.owner[i], i)]
                assert max(peers) - min(peers) <= 1, f"uneven building around {self.board[i].name}"
                group = self.group_of(i)
                assert self.owns_full_group(self.owner[i], i), "houses on a split group"
                assert not any(self.mortgaged[j] for j in group), "mortgage in improved group"
        for i, o in enumerate(self.owner):
            if o is None:
                assert self.houses[i] == 0 and not self.mortgaged[i]
        expected = (self.cfg.n_players * self.cfg.starting_cash + self.ledger.go_paid
                    - self.ledger.paid_to_bank + self.ledger.received_from_bank)
        assert sum(p.cash for p in self.players) == expected, "money leaked"
