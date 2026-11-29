"""The standardized player strategy (spec section 6).

Every player follows exactly these rules; only the reserve factor can differ
(and only in the optional saver/investor extension). Functions here decide
*what* to do and call `Game` methods to do it, so all money movement still
goes through the engine's bookkeeping.
"""
from __future__ import annotations

from typing import TYPE_CHECKING, Optional

import board as B

if TYPE_CHECKING:
    from game import Game, Player


# --- Safety reserve -----------------------------------------------------------

def danger_rent(game: "Game", player: "Player") -> int:
    """Highest rent `player` could owe right now on any active opponent's
    unmortgaged property. Utilities assume the worst roll (12)."""
    worst = 0
    for idx, owner in enumerate(game.owner):
        if owner is None or owner == player.id or game.mortgaged[idx]:
            continue
        worst = max(worst, game.rent(idx, dice_total=12))
    return worst


def reserve(game: "Game", player: "Player") -> float:
    """Cash the player tries to keep. Recalculated every time it is used."""
    factor = game.cfg.reserve_factor_for(player.id)
    return max(game.cfg.min_reserve * game.price_index, factor * danger_rent(game, player))


# --- Decisions on the player's own turn --------------------------------------

def should_buy(game: "Game", player: "Player", idx: int) -> bool:
    return player.cash - B.price(game.board[idx], game.price_index) >= reserve(game, player)


def try_unmortgage(game: "Game", player: "Player") -> None:
    """Unmortgage at most one property: the cheapest (tie -> lower index).
    If the cheapest isn't affordable, no other one is either."""
    pi = game.price_index
    candidates = [i for i in game.properties_of(player.id) if game.mortgaged[i]]
    if not candidates:
        return
    idx = min(candidates, key=lambda i: (B.unmortgage_cost(game.board[i], pi), i))
    if player.cash - B.unmortgage_cost(game.board[idx], pi) >= reserve(game, player):
        game.unmortgage(player, idx)


def build_return(space: B.Space, level: int) -> float:
    """Extra rent per dollar of house cost from adding one level (base values).

    Ambiguity resolved: "rent at current level" for an unimproved street is the
    table's base rent, not the doubled full-group rent.
    """
    return (space.rents[level + 1] - space.rents[level]) / space.house_cost


def try_build(game: "Game", player: "Player") -> None:
    """Build at most one house (or hotel upgrade) per turn, on the legal street
    with the best return per dollar (tie -> lower board index)."""
    candidates = [i for i in game.properties_of(player.id) if game.can_build(player.id, i)]
    if not candidates:
        return
    idx = max(candidates, key=lambda i: (build_return(game.board[i], game.houses[i]), -i))
    cost = B.house_cost(game.board[idx], game.price_index)
    if player.cash - cost >= reserve(game, player):
        game.build_house(player, idx)


# --- Liquidation ---------------------------------------------------------------

def _next_house_to_sell(game: "Game", player: "Player") -> Optional[int]:
    """Lowest house-cost group first (tie -> lower first index); within it, the
    player's own street with the most houses (tie -> higher index). Selling
    from the top keeps building even."""
    def owned(g):
        return [i for i in game.board.groups[g] if game.owner[i] == player.id]

    groups = [g for g in game.board.street_groups
              if any(game.houses[i] > 0 for i in owned(g))]
    if not groups:
        return None
    g = min(groups, key=lambda g: (game.board[game.board.groups[g][0]].house_cost,
                                   game.board.groups[g][0]))
    return max(owned(g), key=lambda i: (game.houses[i], i))


def liquidate(game: "Game", player: "Player", amount_owed: int) -> None:
    """Raise cash until `amount_owed` can be paid, or until nothing is left.

    1. Sell houses one at a time (evenly), cheapest house-cost group first.
    2. Mortgage unimproved properties, cheapest current price first.
    Railroads and utilities count as unimproved properties (ambiguity resolved).
    The caller declares bankruptcy if cash is still short afterwards.
    """
    while player.cash < amount_owed:
        idx = _next_house_to_sell(game, player)
        if idx is None:
            break
        game.sell_house(player, idx)

    if player.cash >= amount_owed:
        return

    pi = game.price_index
    # All of the player's houses are sold by now, so every unmortgaged property
    # is "unimproved"; can_mortgage applies the build rule's mortgage condition.
    candidates = [i for i in game.properties_of(player.id) if game.can_mortgage(i)]
    for idx in sorted(candidates, key=lambda i: (B.price(game.board[i], pi), i)):
        if player.cash >= amount_owed:
            break
        game.mortgage(player, idx)
