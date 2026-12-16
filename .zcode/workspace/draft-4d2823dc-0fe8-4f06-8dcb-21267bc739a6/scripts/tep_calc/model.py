"""The arithmetic of the customer's calculator: revenue = tonnes × price, cost = tonnes × unit cost.

The calculator of 2027 has three sheets per year (ВЫРУЧКА, СЕБЕСТОИМОСТЬ, ПРИБЫЛЬ ОТ РЕАЛИЗАЦИИ): a column per month and a
cumulative column after every month. This module repeats that arithmetic in Decimal for any year:

* the inputs of 2027 are read from the customer's workbook (`read_inputs`);
* the annual tonnes of the forecast years come from the form «форма сх 2026-2030» (`read_plan`) and are spread over the
  months in the proportions of 2027 (`spread`);
* the prices and the unit costs of 2028-2030 follow the rules of the planner (`grow_economies`: a step or a multiplier
  a year), or stay on the level of 2027 when there are none (`plan_year`).

Nothing is typed here: the figures live in the input workbooks only.
"""
from __future__ import annotations

from dataclasses import dataclass
from decimal import Decimal, ROUND_HALF_UP
from typing import Sequence

D = Decimal
ZERO = D(0)
ONE = D(1)
VAT = D("1.1")  # food products are taxed at 10 % in Belarus
BASE_FAT = D("3.6")  # milk is paid per credited tonne = physical tonnes × fat content / 3.6
THOUSAND = D(1000)

# The columns of the calculator: twelve months and a cumulative column after each of them.
MONTH_COLS = ("C", "D", "F", "H", "J", "L", "N", "P", "R", "T", "V", "X")
PERIOD_COLS = ("E", "G", "I", "K", "M", "O", "Q", "S", "U", "W", "Y")
ANNUAL = "Y"  # «ВСЕГО по году»
ALL_COLS = ("C", "E", "D", "G", "F", "I", "H", "K", "J", "M", "L", "O", "N", "Q", "P", "S", "R", "U", "T", "W", "V", "Y", "X")  # as on the sheet

PRODUCTS = ("milk", "meat", "rape", "grain")
RU = {"milk": "МОЛОКО", "meat": "МЯСО", "rape": "РАПС", "grain": "ЗЕРНОВЫЕ", "other": "ПРОЧИЕ"}

# The rows of the revenue sheet: the block of a product starts with the tonnes; only milk has the credited weight between
# the tonnes and the price.
REV_ROWS = {"milk": 5, "meat": 11, "rape": 16, "grain": 21}
REV_OFFSETS = {"milk": {"credited": 1, "price": 2, "vat": 3, "rev": 4, "rev_vat": 5},
               "meat": {"price": 1, "vat": 2, "rev": 3, "rev_vat": 4}}
REV_OFFSETS["rape"] = REV_OFFSETS["grain"] = REV_OFFSETS["meat"]
OTHER_REV_ROWS = {"rev": 26, "rev_vat": 27}  # «ПРОЧИЕ»: the revenue is typed in rubles
TOTAL_REV_ROWS = {"rev": 28, "rev_vat": 29}
FAT_CELL = "Z6"

# The rows of the cost sheet: the tonnes (a link to the revenue sheet), then the unit cost, then the cost itself.
COST_TONNES = {"milk": 5, "meat": 9, "rape": 12, "grain": 15}
COST_UNIT = {"milk": 7, "meat": 10, "rape": 13, "grain": 16}
COST_CREDITED_ROW = 6
OTHER_COST_ROW, TOTAL_COST_ROW = 18, 19

# The blocks of the profit sheet: the first row holds the revenue with VAT, then the VAT, the cost, the profit, the margin.
PROFIT_BLOCKS = {"milk": 5, "meat": 10, "livestock": 15, "rape": 20, "grain": 25, "plant": 30, "other": 35, "total": 40}
CONTROL_ROWS = (47, 49, 50, 55, 57, 58)  # «КОНТРОЛЬ»: the totals collected product by product
MARGIN_ROW, SALES_MARGIN_ROW = 44, 53

PLACES = {"milk": "1", "meat": "0.1", "rape": "0.1", "grain": "0.1"}  # precision of the monthly tonnes; whole tonnes of milk


def dec(value) -> Decimal:
    """A cell value as Decimal through its `str`: 60.2 is Decimal('60.2'), a whole number stays exact."""
    if isinstance(value, Decimal):
        return value
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise TypeError(f"not a number: {value!r}")
    return D(str(value))


def q(value: Decimal, places: str) -> Decimal:
    """Excel ROUND: half away from zero."""
    return value.quantize(D(places), rounding=ROUND_HALF_UP)


def number(value: Decimal):
    """A Decimal for a cell: an int when it is whole (Excel keeps 715 as 715)."""
    return int(value) if value == value.to_integral_value() else float(value)


def spread(base: Sequence[Decimal], total: Decimal, places: str) -> list[Decimal]:
    """The annual total over the months in the proportions of `base`, in the months that are not empty in `base`;
    the last of them takes what the rounding left (December for milk, October for grain)."""
    base_total = sum(base, ZERO)
    if min(base) < 0 or (not base_total and total):
        raise ValueError("the base year needs non-negative tonnes, and non-zero ones to spread a non-zero total")
    if not base_total:
        return [ZERO] * len(base)
    last = max(i for i, b in enumerate(base) if b > 0)
    months = [ZERO] * len(base)
    for i in range(last):
        months[i] = q(base[i] * total / base_total, places) if base[i] else ZERO
    months[last] = total - sum(months, ZERO)
    return months


def vat_price(price: Decimal) -> Decimal:
    """The price with VAT as the calculator types it: the price without VAT × 1.1, to a kopeck."""
    return q(price * VAT, "0.01")


def titles(year: int) -> dict[str, str]:
    return {"rev": f"ВЫРУЧКА {year}", "cost": f"СЕБЕСТОИМОСТЬ {year}", "profit": f"ПРИБЫЛЬ ОТ РЕАЛИЗАЦИИ {year}"}


def rev_row(name: str, kind: str) -> int:
    """The row of a line of a product on the revenue sheet: tonnes, credited, price, vat, rev, rev_vat."""
    return REV_ROWS[name] + (0 if kind == "tonnes" else REV_OFFSETS[name][kind])


@dataclass(frozen=True)
class Product:
    tonnes: list[Decimal]  # physical
    price: list[Decimal]  # without VAT, per tonne
    price_vat: list[Decimal]  # as typed in the calculator
    cost: list[Decimal]  # without VAT, per paid tonne


@dataclass(frozen=True)
class Inputs:
    products: dict[str, Product]
    fat: Decimal
    other_rev: list[Decimal]
    other_rev_vat: list[Decimal]
    other_cost: list[Decimal]


@dataclass(frozen=True)
class Totals:
    """The annual figures of one year, in rubles without VAT unless the name says otherwise."""

    tonnes: dict[str, Decimal]  # physical
    paid: dict[str, Decimal]  # what is paid for (milk in the credited weight)
    rev: dict[str, Decimal]
    rev_vat: dict[str, Decimal]
    cost: dict[str, Decimal]
    other_rev: Decimal
    other_rev_vat: Decimal
    other_cost: Decimal

    def vat(self, name: str) -> Decimal:
        return self.rev_vat[name] - self.rev[name]

    def profit(self, name: str) -> Decimal:
        return self.rev[name] - self.cost[name]

    @property
    def rev_total(self) -> Decimal:
        return sum(self.rev.values(), self.other_rev)

    @property
    def rev_vat_total(self) -> Decimal:
        return sum(self.rev_vat.values(), self.other_rev_vat)

    @property
    def cost_total(self) -> Decimal:
        return sum(self.cost.values(), self.other_cost)

    @property
    def profit_livestock(self) -> Decimal:
        return self.profit("milk") + self.profit("meat")

    @property
    def profit_plant(self) -> Decimal:
        return self.profit("rape") + self.profit("grain")

    @property
    def profit_other(self) -> Decimal:
        return self.other_rev - self.other_cost

    @property
    def profit_total(self) -> Decimal:
        return self.rev_total - self.cost_total

    @property
    def profitability(self) -> Decimal:
        """The profit from sales / the cost of the sold products (as the calculator: a fraction, 0.0346 = 3.46 %)."""
        return self.profit_total / self.cost_total

    @property
    def sales_profitability(self) -> Decimal:
        """The profit from sales / the revenue with VAT."""
        return self.profit_total / self.rev_vat_total


def paid_tonnes(inputs: Inputs, name: str, month: int) -> Decimal:
    t = inputs.products[name].tonnes[month]
    return t * inputs.fat / BASE_FAT if name == "milk" else t


def compute(inputs: Inputs) -> Totals:
    """The year by the formulas of the calculator."""
    tonnes, paid, rev, rev_vat, cost = {}, {}, {}, {}, {}
    for name, p in inputs.products.items():
        weigh = [paid_tonnes(inputs, name, month) for month in range(len(p.tonnes))]
        paid[name] = sum(weigh, ZERO)
        tonnes[name] = sum(p.tonnes, ZERO)
        rev[name] = sum((w * price for w, price in zip(weigh, p.price)), ZERO)
        rev_vat[name] = sum((w * price for w, price in zip(weigh, p.price_vat)), ZERO)
        cost[name] = sum((w * c for w, c in zip(weigh, p.cost)), ZERO)
    return Totals(tonnes, paid, rev, rev_vat, cost, sum(inputs.other_rev, ZERO),
                  sum(inputs.other_rev_vat, ZERO), sum(inputs.other_cost, ZERO))


def annual_cells(t: Totals, year: int = 2027) -> dict[tuple[str, str], Decimal]:
    """The annual cells of the three sheets of the calculator for a year -> the value the model expects."""
    sh = titles(year)
    cells: dict[tuple[str, str], Decimal] = {}

    def put(sheet: str, row: int, value: Decimal) -> None:
        cells[(sheet, f"{ANNUAL}{row}")] = value

    for name in PRODUCTS:  # ВЫРУЧКА
        put(sh["rev"], rev_row(name, "tonnes"), t.tonnes[name])
        put(sh["rev"], rev_row(name, "rev"), t.rev[name])
        put(sh["rev"], rev_row(name, "rev_vat"), t.rev_vat[name])
    put(sh["rev"], rev_row("milk", "credited"), t.paid["milk"])
    put(sh["rev"], OTHER_REV_ROWS["rev"], t.other_rev)
    put(sh["rev"], OTHER_REV_ROWS["rev_vat"], t.other_rev_vat)
    put(sh["rev"], TOTAL_REV_ROWS["rev"], t.rev_total)
    put(sh["rev"], TOTAL_REV_ROWS["rev_vat"], t.rev_vat_total)

    for name in PRODUCTS:  # СЕБЕСТОИМОСТЬ
        put(sh["cost"], COST_TONNES[name], t.tonnes[name])
        put(sh["cost"], COST_UNIT[name] + 1, t.cost[name])
    put(sh["cost"], COST_CREDITED_ROW, t.paid["milk"])
    put(sh["cost"], OTHER_COST_ROW, t.other_cost)
    put(sh["cost"], TOTAL_COST_ROW, t.cost_total)

    def group(names: tuple[str, ...]) -> tuple[Decimal, Decimal, Decimal]:  # the revenue with VAT, the VAT, the cost
        vat = sum((t.rev_vat[n] for n in names), ZERO)
        return vat, vat - sum((t.rev[n] for n in names), ZERO), sum((t.cost[n] for n in names), ZERO)

    blocks = {  # the block of the profit sheet -> (revenue with VAT, VAT, cost) and the profit
        "milk": (*group(("milk",)), t.profit("milk")), "meat": (*group(("meat",)), t.profit("meat")),
        "livestock": (*group(("milk", "meat")), t.profit_livestock),
        "rape": (*group(("rape",)), t.profit("rape")), "grain": (*group(("grain",)), t.profit("grain")),
        "plant": (*group(("rape", "grain")), t.profit_plant),
        "other": (t.other_rev_vat, t.other_rev_vat - t.other_rev, t.other_cost, t.profit_other),
        "total": (t.rev_vat_total, t.rev_vat_total - t.rev_total, t.cost_total, t.profit_total),
    }
    for name, (rev_vat, vat, cost, profit) in blocks.items():  # ПРИБЫЛЬ ОТ РЕАЛИЗАЦИИ
        for offset, value in enumerate((rev_vat, vat, cost, profit)):
            put(sh["profit"], PROFIT_BLOCKS[name] + offset, value)
    put(sh["profit"], MARGIN_ROW, t.profitability)
    put(sh["profit"], SALES_MARGIN_ROW, t.sales_profitability)
    for row, value in zip(CONTROL_ROWS, (t.rev_vat_total, t.cost_total, t.profit_total) * 2):
        put(sh["profit"], row, value)
    return cells


# ---- reading the inputs -------------------------------------------------------------------------------


def check_layout(wb, year: int = 2027) -> None:
    """Stop when the sheets are not the calculator this module knows (the blocks are found by their names)."""
    sh = titles(year)
    rev, cost, profit = (wb[t] for t in sh.values())
    for ws, rows in ((rev, {**REV_ROWS, "other": 26}), (cost, {"milk": 5, "meat": 9, "rape": 12, "grain": 15, "other": 18})):
        for name, r in rows.items():
            label = str(ws[f"A{r}"].value or "").split("\n")[0].strip()
            if label != RU[name]:
                raise SystemExit(f"{ws.title}: A{r} is {label!r}, expected «{RU[name]}» — not the layout of the calculator of 2027")
    for r, label in ((5, "МОЛОКО"), (10, "МЯСО"), (20, "РАПС"), (25, "ЗЕРНОВЫЕ"), (35, "ПРОЧИЕ"), (40, "ВСЕГО")):
        if str(profit[f"A{r}"].value or "").strip() != label:
            raise SystemExit(f"{profit.title}: A{r} is {profit[f'A{r}'].value!r}, expected «{label}» — not the layout of the calculator of 2027")
    if str(rev["C3"].value).strip() != f"{year} год":
        raise SystemExit(f"{rev.title}: C3 is {rev['C3'].value!r}, expected «{year} год»")


def read_inputs(wb, year: int = 2027) -> Inputs:
    """The typed inputs of the three sheets of a year: the months only, the cumulative columns are formulas."""
    rev, cost = (wb[sh] for sh in (titles(year)["rev"], titles(year)["cost"]))

    def row(ws, r: int) -> list[Decimal]:
        return [dec(ws[f"{c}{r}"].value) for c in MONTH_COLS]

    products = {name: Product(row(rev, rev_row(name, "tonnes")), row(rev, rev_row(name, "price")),
                              row(rev, rev_row(name, "vat")), row(cost, COST_UNIT[name])) for name in PRODUCTS}
    return Inputs(products, dec(rev[FAT_CELL].value), row(rev, OTHER_REV_ROWS["rev"]),
                  row(rev, OTHER_REV_ROWS["rev_vat"]), row(cost, OTHER_COST_ROW))


def check_against_cache(wb_values, year: int, totals: Totals) -> None:
    """The model must show what the workbook shows in its annual cells (to a kopeck)."""
    for (title, cell), expected in annual_cells(totals, year).items():
        shown = wb_values[title][cell].value
        if shown is None or abs(dec(shown) - expected) > D("0.005"):
            raise SystemExit(f"{title}!{cell}: the workbook shows {shown!r}, the model computes {expected} — the calculator is not reproduced")


# ---- the forecast years --------------------------------------------------------------------------------


FORM_SHEET = "ТЭП"
FORM_ROWS = {"milk_t": 18, "meat_t": 19, "grain_harvest": 34, "corn_harvest": 35, "rape_harvest": 36}
FORM_LABELS = {
    "milk_t": "Реализация молока",
    "meat_t": "Реализация КРС на убой",
    "grain_harvest": "Валовый сбор зерновых и зернобобовых (без кукурузы) (бункерный вес)",
    "corn_harvest": "Валовый сбор кукурузы на зерно (бункерный вес)",
    "rape_harvest": "Валовый сбор рапса (бункерный вес)",
}
FORM_YEAR_COLS = {2025: "C", 2026: "D", 2027: "F", 2028: "I", 2029: "K", 2030: "M"}  # the year, then «% ... к ...»


@dataclass(frozen=True)
class Targets:
    """What the form plans for a year: the sold tonnes of milk and cattle, the harvest of rapeseed and grain."""

    milk_t: Decimal
    meat_t: Decimal
    rape_t: Decimal
    grain_t: Decimal


def form_year_columns(ws_formulas, ws_values) -> dict[int, str]:
    """The column of every plan year by the header of row 8 («2028 год\n(план)»)."""
    cols = {}
    for ci in range(3, ws_formulas.max_column + 1):
        head = str(ws_formulas.cell(row=8, column=ci).value or "")
        if " год" in head and "(план)" in head:
            cols[int(head[:4])] = ws_formulas.cell(row=8, column=ci).column_letter
    for year in (2027, 2028, 2029, 2030):
        if year not in cols:
            raise SystemExit(f"the form has no column «{year} год (план)» in row 8")
        if year > 2027 and ws_values[f"{cols[year]}18"].value is None:
            raise SystemExit(f"{FORM_SHEET}!{cols[year]}18 has no calculated value — the form was not calculated")
    return cols


@dataclass(frozen=True)
class Plan:
    """What the form plans: the sold tonnes of every year and the shares of the harvest the crop is sold in (those of 2027)."""

    targets: dict[int, Targets]
    rape_share: Decimal  # of the rapeseed harvest (row 36)
    grain_share: Decimal  # of the harvest of grain and corn (rows 34 + 35)


def read_plan(ws_formulas, ws_values, base: Inputs) -> Plan:
    """The plan of the form: the sold tonnes of rows 18-19 as they are for every year; rapeseed and grain are sold in the
    share of the harvest they were in 2027, to a tenth of a tonne."""
    for key, r in FORM_ROWS.items():
        label = str(ws_formulas[f"A{r}"].value or "").split("\n")[0].strip()
        if label != FORM_LABELS[key]:
            raise SystemExit(f"{FORM_SHEET}!A{r} is {label!r}, expected «{FORM_LABELS[key]}» — not the form this module knows")
    cols = form_year_columns(ws_formulas, ws_values)

    def cell(key: str, year: int) -> Decimal:
        v = ws_values[f"{cols[year]}{FORM_ROWS[key]}"].value
        if v is None:
            raise SystemExit(f"{FORM_SHEET}!{cols[year]}{FORM_ROWS[key]} has no calculated value")
        return dec(v)

    rape_share = sum(base.products["rape"].tonnes, ZERO) / cell("rape_harvest", 2027)
    grain_share = sum(base.products["grain"].tonnes, ZERO) / (cell("grain_harvest", 2027) + cell("corn_harvest", 2027))
    targets = {year: Targets(
        milk_t=cell("milk_t", year), meat_t=cell("meat_t", year),
        rape_t=q(cell("rape_harvest", year) * rape_share, PLACES["rape"]),
        grain_t=q((cell("grain_harvest", year) + cell("corn_harvest", year)) * grain_share, PLACES["grain"]),
    ) for year in (2027, 2028, 2029, 2030)}
    return Plan(targets, rape_share, grain_share)


@dataclass(frozen=True)
class Economy:
    """The prices and the unit costs of a forecast year: without VAT, per paid tonne, the same in every month."""

    price: dict[str, Decimal]
    unit: dict[str, Decimal]
    other_cost_index: Decimal = ONE  # «ПРОЧИЕ» are amounts, their cost is indexed; their revenue is not


def economy_of(inputs: Inputs, totals: Totals) -> Economy:
    """The annual average prices and unit costs of a year (the starting point of the rules); a product that was not sold
    keeps the price and the unit cost typed for it."""
    price, unit = {}, {}
    for n in PRODUCTS:
        price[n] = totals.rev[n] / totals.paid[n] if totals.paid[n] else inputs.products[n].price[0]
        unit[n] = totals.cost[n] / totals.paid[n] if totals.paid[n] else inputs.products[n].cost[0]
    return Economy(price, unit)


def grow_economies(base: Inputs, base_totals: Totals, years: Sequence[int], step: dict[str, Decimal] | None = None,
                   ratio: dict[str, Decimal] | None = None, cost_ratio: Decimal = ONE) -> dict[int, Economy]:
    """The economies of the forecast years from the rules of the planner, every year applied to the rounded figure of
    the previous one: `step` — rubles added to the price of a tonne («+1 kopeck a kilogram» = 10), `ratio` — the price
    multiplier of a product, `cost_ratio` — the multiplier of every unit cost («+3 %» = 1.03)."""
    step, ratio = step or {}, ratio or {}
    if cost_ratio <= 0 or any(v <= 0 for v in ratio.values()) or any(v < 0 for v in step.values()):
        raise ValueError("the multipliers must be positive, the steps not negative")
    current, out = economy_of(base, base_totals), {}
    for year in years:
        current = Economy(
            {n: q(current.price[n] * ratio.get(n, ONE) + step.get(n, ZERO), "0.01") for n in PRODUCTS},
            {n: q(current.unit[n] * cost_ratio, "0.01") for n in PRODUCTS},
            q(current.other_cost_index * cost_ratio, "0.000001"))
        out[year] = current
    return out


def plan_year(base: Inputs, base_totals: Totals, targets: Targets, economy: Economy | None = None) -> Inputs:
    """The inputs of a forecast year.

    Without an economy the prices stay as they were typed in 2027 and every product keeps the average unit cost of 2027,
    so its unit margin too. With an economy the price of every month is the price of the economy (the price with VAT is
    counted from it, to a kopeck, as the calculator types it) and so is the unit cost.
    """
    products = {}
    for name, p in base.products.items():
        tonnes = spread(p.tonnes, getattr(targets, f"{name}_t"), PLACES[name])
        if min(tonnes) < 0:
            raise ValueError(f"{name}: the annual total is too small for the proportions of the base year")
        if economy is None:
            price, price_vat, unit = list(p.price), list(p.price_vat), q(base_totals.cost[name] / base_totals.paid[name], "0.01")
        else:
            price = [economy.price[name]] * len(p.tonnes)
            price_vat, unit = [vat_price(v) for v in price], economy.unit[name]
        products[name] = Product(tonnes, price, price_vat, [unit] * len(p.tonnes))
    other_cost_index = ONE if economy is None else economy.other_cost_index
    return Inputs(products, base.fat, list(base.other_rev), list(base.other_rev_vat),
                  [q(v * other_cost_index, "0.01") for v in base.other_cost])


def all_totals(base: Inputs, plan: Plan | dict[int, Targets], economies: dict[int, Economy] | None = None) -> dict[int, Totals]:
    """2027 as it is plus the forecast years; a year without an economy keeps the prices and the costs of 2027."""
    base_totals = compute(base)
    out = {2027: base_totals}
    for year, t in sorted(getattr(plan, "targets", plan).items()):
        if year != 2027:
            out[year] = compute(plan_year(base, base_totals, t, (economies or {}).get(year)))
    return out


# ---- the figures of the form ------------------------------------------------------------------------------


FORM_ROWS_OUT = {"rev_vat": 46, "rev": 47, "cost": 48, "profit": 49, "plant": 50, "livestock": 51, "profitability": 52,
                 "sales": 54, "headcount": 55, "rev_per_worker": 57}
PERCENT_COLS = {2026: "E", 2027: ("G", "H"), 2028: "J", 2029: "L", 2030: ("N", "O")}  # «% ... к ...» after the year column


def form_figures(t: Totals) -> dict[str, Decimal]:
    """Rows 46-54 of the form for one year: thousand rubles as whole numbers, as the column of 2027 is typed.

    The profit is the difference of the rounded revenue and cost (D49 = D47 - D48 in the form), so the form adds up as it
    is printed; the percentages are counted from these rounded figures.
    """
    f = {"rev_vat": q(t.rev_vat_total / THOUSAND, "1"), "rev": q(t.rev_total / THOUSAND, "1"), "cost": q(t.cost_total / THOUSAND, "1"),
         "plant": q(t.profit_plant / THOUSAND, "1"), "livestock": q(t.profit_livestock / THOUSAND, "1")}
    f["profit"] = f["rev"] - f["cost"]
    f["profitability"] = q(f["profit"] / f["cost"] * 100, "0.1")
    f["sales"] = q(f["profit"] / f["rev_vat"] * 100, "0.1")
    return f
