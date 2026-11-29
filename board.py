"""Board data (unscaled base values) and price-index scaling helpers.

The board is GO plus the 28 ownable properties. Base values are the standard
Monopoly numbers; every money amount is multiplied by the current price index
only at the moment it is used (see `scale`).
"""
from __future__ import annotations

import math
from dataclasses import dataclass
from typing import Dict, List, Tuple

RAILROAD_RENT = (25, 50, 100, 200)   # owner holds 1 / 2 / 3 / 4 railroads
UTILITY_MULT = (4, 10)               # owner holds 1 / 2 utilities
HOTEL = 5                            # building level 5 = hotel


@dataclass(frozen=True)
class Space:
    idx: int
    name: str
    kind: str                  # "go" | "street" | "railroad" | "utility"
    group: str
    price: int = 0
    rents: Tuple[int, ...] = ()  # base, 1H, 2H, 3H, 4H, hotel (streets only)
    house_cost: int = 0


# (name, kind, group, price, rents, house_cost) in board order, index 0 = GO.
_BASE = [
    ("GO", "go", "-", 0, (), 0),
    ("Mediterranean Avenue", "street", "brown", 60, (2, 10, 30, 90, 160, 250), 50),
    ("Baltic Avenue", "street", "brown", 60, (4, 20, 60, 180, 320, 450), 50),
    ("Reading Railroad", "railroad", "rail", 200, (), 0),
    ("Oriental Avenue", "street", "light_blue", 100, (6, 30, 90, 270, 400, 550), 50),
    ("Vermont Avenue", "street", "light_blue", 100, (6, 30, 90, 270, 400, 550), 50),
    ("Connecticut Avenue", "street", "light_blue", 120, (8, 40, 100, 300, 450, 600), 50),
    ("St. Charles Place", "street", "pink", 140, (10, 50, 150, 450, 625, 750), 100),
    ("Electric Company", "utility", "utility", 150, (), 0),
    ("States Avenue", "street", "pink", 140, (10, 50, 150, 450, 625, 750), 100),
    ("Virginia Avenue", "street", "pink", 160, (12, 60, 180, 500, 700, 900), 100),
    ("Pennsylvania Railroad", "railroad", "rail", 200, (), 0),
    ("St. James Place", "street", "orange", 180, (14, 70, 200, 550, 750, 950), 100),
    ("Tennessee Avenue", "street", "orange", 180, (14, 70, 200, 550, 750, 950), 100),
    ("New York Avenue", "street", "orange", 200, (16, 80, 220, 600, 800, 1000), 100),
    ("Kentucky Avenue", "street", "red", 220, (18, 90, 250, 700, 875, 1050), 150),
    ("Indiana Avenue", "street", "red", 220, (18, 90, 250, 700, 875, 1050), 150),
    ("Illinois Avenue", "street", "red", 240, (20, 100, 300, 750, 925, 1100), 150),
    ("B&O Railroad", "railroad", "rail", 200, (), 0),
    ("Atlantic Avenue", "street", "yellow", 260, (22, 110, 330, 800, 975, 1150), 150),
    ("Ventnor Avenue", "street", "yellow", 260, (22, 110, 330, 800, 975, 1150), 150),
    ("Water Works", "utility", "utility", 150, (), 0),
    ("Marvin Gardens", "street", "yellow", 280, (24, 120, 360, 850, 1025, 1200), 150),
    ("Pacific Avenue", "street", "green", 300, (26, 130, 390, 900, 1100, 1275), 200),
    ("North Carolina Avenue", "street", "green", 300, (26, 130, 390, 900, 1100, 1275), 200),
    ("Pennsylvania Avenue", "street", "green", 320, (28, 150, 450, 1000, 1200, 1400), 200),
    ("Short Line", "railroad", "rail", 200, (), 0),
    ("Park Place", "street", "dark_blue", 350, (35, 175, 500, 1100, 1300, 1500), 200),
    ("Boardwalk", "street", "dark_blue", 400, (50, 200, 600, 1400, 1700, 2000), 200),
]


class Board:
    def __init__(self, include_rail_util: bool = True):
        rows = [r for r in _BASE if include_rail_util or r[1] not in ("railroad", "utility")]
        self.spaces: List[Space] = [Space(i, *row) for i, row in enumerate(rows)]
        self.size = len(self.spaces)
        self.groups: Dict[str, List[int]] = {}
        for s in self.spaces:
            if s.kind != "go":
                self.groups.setdefault(s.group, []).append(s.idx)
        self.street_groups = [g for g, idxs in self.groups.items()
                              if self.spaces[idxs[0]].kind == "street"]

    def __getitem__(self, idx: int) -> Space:
        return self.spaces[idx]


def scale(amount: float, price_index: float) -> int:
    """Base amount x price index, rounded half-up to whole dollars, minimum $1.

    Half-up rounding (not Python's banker's rounding) is used so that results
    match ordinary hand calculation.
    """
    value = amount * price_index
    if not math.isfinite(value):
        raise OverflowError(f"Scaled amount is not finite: {amount} x {price_index}")
    return max(1, int(math.floor(value + 0.5)))


# --- Scaled money amounts --------------------------------------------------

def price(space: Space, pi: float) -> int:
    return scale(space.price, pi)


def house_cost(space: Space, pi: float) -> int:
    return scale(space.house_cost, pi)


def house_sale_value(space: Space, pi: float) -> int:
    # Houses sell back at half the current house cost.
    return scale(space.house_cost * 0.5, pi)


def mortgage_value(space: Space, pi: float) -> int:
    # Ambiguity resolved: 50% of the base price, then scaled and rounded once.
    return scale(space.price * 0.5, pi)


def unmortgage_cost(space: Space, pi: float) -> int:
    # Ambiguity resolved: 110% of the current (already rounded) mortgage value.
    return max(1, int(math.floor(mortgage_value(space, pi) * 1.10 + 0.5)))
