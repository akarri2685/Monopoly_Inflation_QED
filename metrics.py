"""Wealth measurements (spec section 8)."""
from __future__ import annotations

from typing import TYPE_CHECKING, Sequence

import board as B

if TYPE_CHECKING:
    from game import Game, Player


def net_worth(game: "Game", p: "Player") -> int:
    """cash + unmortgaged property at current price + (price - mortgage value)
    for mortgaged property + houses x current house cost (hotel = 5).
    Bankrupt players own nothing and have 0 cash, so they come out as 0."""
    if p.bankrupt:
        return 0
    pi = game.price_index
    total = p.cash
    for idx in game.properties_of(p.id):
        space = game.board[idx]
        value = B.price(space, pi)
        if game.mortgaged[idx]:
            value -= B.mortgage_value(space, pi)
        total += value
        if game.houses[idx]:
            total += game.houses[idx] * B.house_cost(space, pi)
    return total


def gini(values: Sequence[float]) -> float:
    """G = sum_i sum_j |x_i - x_j| / (2 n^2 mean);  0 if the mean is 0."""
    n = len(values)
    if n == 0:
        return 0.0
    xs = [float(v) for v in values]   # floats: hyperinflation values can exceed int64
    mean = sum(xs) / n
    if mean == 0:
        return 0.0
    diff = sum(abs(a - b) for a in xs for b in xs)
    return diff / (2 * n * n * mean)
