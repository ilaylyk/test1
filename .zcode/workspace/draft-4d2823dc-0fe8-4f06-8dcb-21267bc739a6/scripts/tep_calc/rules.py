"""The rules of the planner for the prices and the unit costs of 2028-2030, as they are given on the command line.

    --price-step milk=10        rubles added to the price of a tonne every year (10 rubles a tonne = 1 kopeck a kilogram)
    --price-ratio meat=1.025    the price of a product is multiplied by this every year
    --cost-ratio 1.03           every unit cost is multiplied by this every year

Every rule works on the rounded figure of the previous year, as a planner types the prices in. `Rules.notes` describes
the resulting economies in Russian, for «СВОД» and for the report.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from decimal import Decimal

from . import model as m

RU = {"milk": "молока", "meat": "мяса", "rape": "рапса", "grain": "зерновых"}  # in the genitive, as the notes read: «цена молока»


def ru(value, places: str = "1") -> str:
    """A figure as it is written in Russian: a comma for the decimals, a non-breaking space for the thousands."""
    return f"{m.q(m.dec(value), places):,}".replace(",", "\u00a0").replace(".", ",")


def parse_by_product(text: str | None) -> dict[str, Decimal]:
    """«milk=10,meat=1.025» -> {«milk»: 10, «meat»: 1.025}; an unknown product is a mistake."""
    out = {}
    for part in (text or "").split(","):
        if part.strip():
            name, _, value = part.partition("=")
            if name.strip() not in m.PRODUCTS or not value:
                raise SystemExit(f"expected «{', '.join(m.PRODUCTS)}=a number», got «{part}»")
            out[name.strip()] = Decimal(value)
    return out


@dataclass(frozen=True)
class Rules:
    step: dict[str, Decimal] = field(default_factory=dict)
    ratio: dict[str, Decimal] = field(default_factory=dict)
    cost_ratio: Decimal = m.ONE

    @classmethod
    def parse(cls, step: str | None, ratio: str | None, cost: str | None) -> "Rules":
        return cls(parse_by_product(step), parse_by_product(ratio), Decimal(cost) if cost else m.ONE)

    def economies(self, base: m.Inputs, base_totals: m.Totals, years) -> dict[int, m.Economy]:
        """The economy of every forecast year; empty when there are no rules (the prices and the costs of 2027 stay)."""
        if not self.step and not self.ratio and self.cost_ratio == m.ONE:
            return {}
        return m.grow_economies(base, base_totals, years, self.step, self.ratio, self.cost_ratio)

    def notes(self, economies: dict[int, m.Economy]) -> list[str]:
        """What the rules make of the prices and the unit costs, year by year."""
        years = sorted(economies)
        if not years:
            return ["Цены и себестоимость 2028-2030 — на уровне 2027 года, без индексации."]
        line = lambda values: " → ".join(f"{y} — {ru(v, '0.01')}" for y, v in zip(years, values))  # noqa: E731
        notes = []
        for name in m.PRODUCTS:
            if name in self.step:
                per_kg = f" (+{ru(self.step[name] / 10, '0.01')} коп./кг)" if name == "milk" else ""
                notes.append(f"Цена {RU[name]} без НДС: +{ru(self.step[name], '0.01')} руб./т в год{per_kg}: "
                             f"{line([economies[y].price[name] for y in years])} руб./т.")
            elif name in self.ratio:
                notes.append(f"Цена {RU[name]} без НДС: ×{ru(self.ratio[name], '0.000')} к предыдущему году: "
                             f"{line([economies[y].price[name] for y in years])} руб./т.")
        still = [RU[n] for n in m.PRODUCTS if n not in self.step and n not in self.ratio]
        if still:
            notes.append(f"Цены {', '.join(still)} — на уровне 2027 года.")
        notes.append(f"Себестоимость единицы: ×{ru(self.cost_ratio, '0.000')} к предыдущему году "
                     f"({ru((self.cost_ratio - 1) * 100, '0.1')} % в год) от среднегодовой 2027 года, руб./т: "
                     + "; ".join(f"{RU[n]} {line([economies[y].unit[n] for y in years])}" for n in m.PRODUCTS) + ".")
        return notes
