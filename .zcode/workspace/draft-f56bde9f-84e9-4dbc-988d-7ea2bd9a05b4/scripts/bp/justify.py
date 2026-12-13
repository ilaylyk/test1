"""«ОБОСНОВАНИЕ ТЕМПОВ»: factor analysis of the plan of 2027 against the estimate of 2026 (section 6 of the technical spec).

Layout of the sheet: A — number, B — indicator, C — unit, D — 2026 (estimate) or the base of the block, E — 2027 (plan),
F — growth in % (a rate gets its change in p.p.), G..I — additional columns of the block (e.g. the chain substitution
«volume × price»), J — «фактор → влияние на показатель». The texts are live formulas of the neighbouring numbers — {key},
{key@0}, {key%}, {keyΔ}, {key#}, {key@H} — so doc_factors.py takes the ready wording from the recalculated sheet into the
Word document. The last block is the registry: every growth cell of the visible forms maps to a justified row, and verify.py
checks that each growth reaching 103 % has a text."""
import math
import re
from decimal import Decimal, ROUND_HALF_UP

from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter

from .cash import CASH_26, CASH_M
from .common import ASM, BORDER, HEAD_FILL, q, ref, sign_block
from .core import COST74, PLAN77, REV75
from .crops import BAL, FEED, R4
from .labor import P54, T37
from .livestock import C25, T28
from .misc import DBST, F49, F51, F52, F53, F55, ZP
from .mz import CALCMZ, KEYS as MZ_KEYS, MZ, OTHERS as MZ_OTHERS, ZATR
from .sources import (HC_ACTUAL_11M_2026, HC_2027, HC_FORM_2027, HC_TOTAL_2027, REV_2027, VA_TOTAL_2027, WAGE_TARGET_CUM, fact_value,
                      rev_emp_rate)
from .summary import S20, S68, T13, VP

JUST = "ОБОСНОВАНИЕ ТЕМПОВ"
P10, S21, M19 = "ЦЕНЫ РАСТЕНИЕВОДСТВО 10", "СВОД РЕАЛИЗАЦИЯ 21", "МОЛОКО 19"
X = "х"
RATE, DIFF, DELTA = "rate", "diff", "delta"  # growth in % / change of a rate in p.p. / change of an amount
DEFAULT_COLS = ("2026 г. (оценка)", "2027 г. (план)", "темп, % (доли и рентабельность — п.п.)", "", "", "")
REGISTRY_COLS = ("2026 г. (оценка)", "2027 г. (план)", "темп, % / п.п.", "≥ 103 %", "Форма, ячейка темпа", "")
TEXT_HEAD = "Фактор → влияние на показатель"
WIDTHS = {"A": 4.5, "B": 62, "C": 12, "D": 14, "E": 14, "F": 12, "G": 15, "H": 15, "I": 15, "J": 100}
LINE, TEXT_CHARS, LABEL_CHARS, PAR_CHARS = 12.8, 84, 56, 185  # a line height in pt; characters per line by font size
PH = re.compile(r"\{([^{}]+)\}")
NUM, INT = "#,##0.0", "#,##0"


def two(sheet, row, d="D", e="E"):
    """2026 / 2027 cells of a two-year form."""
    return f"={ref(sheet, f'{d}{row}')}", f"={ref(sheet, f'{e}{row}')}"


def cells(sheet, d_addr, e_addr):
    return f"={ref(sheet, d_addr)}", f"={ref(sheet, e_addr)}"


def font(size, bold=False, italic=False):
    return Font(name="Times New Roman", size=size, bold=bold, italic=italic)


def _est(template):
    return len(PH.sub("1 234 567,8", template or ""))


def _ranges(nums):
    """Row numbers of one form as compact ranges: 8, 12–14, 20."""
    out, start, prev = [], None, None
    for n in sorted(nums):
        if start is not None and n != prev + 1:
            out.append(f"{start}" if start == prev else f"{start}–{prev}")
            start = n
        if start is None:
            start = n
        prev = n
    return ", ".join(out + [f"{start}" if start == prev else f"{start}–{prev}"]) if start is not None else ""


MOD_FMT = {"%": "+0.0 %;-0.0 %;0.0 %", "Δ": "+#,##0.0;-#,##0.0;0.0", "#": "0.0"}  # a space before the % sign, as in Russian texts
NBSP = "\u00a0"
KNOWN = {  # growth cells of the sheets of the programme that do not equal the justified row: reported, not corrected
    (R4, 20): "формула листа =K21+K22 складывает темпы сои и рапса (856,8 % вместо 91,2 %) — ошибка листа",
    (T13, 27): "ТАБЛИЦА 13 берёт площадь многолетних трав из СТРУКТУРЫ ПЛОЩАДЕЙ (927 → 920 га), 6.8 — из РАСТЕНИЕВОДСТВО 4 (987 → 970)",
}


def _round(v, digits):
    """As Excel's TEXT: half away from zero on the decimal representation of the number."""
    return float(Decimal(repr(v)).quantize(Decimal(1).scaleb(-digits), rounding=ROUND_HALF_UP))


def fmt_ru(v, code):
    """Python twin of Excel's TEXT for the format codes of this sheet; the number as in a Russian document."""
    if v is None:
        return X
    if isinstance(v, str):
        return v
    pos, sep, rest = code.partition(";")
    neg, sep2, zero = rest.partition(";")
    percent = "%" in pos
    v = _round(v * 100 if percent else v, len(pos.rstrip("% ").partition(".")[2]))
    section = zero if (v == 0 and sep2) else (neg if (v < 0 and sep) else pos)
    body = section.rstrip("%")
    sign = body[:1] if body[:1] in "+-" else ("-" if v < 0 else "")
    digits = len(body.partition(".")[2].rstrip(" "))
    out = f"{abs(v):,.{digits}f}".replace(",", NBSP) if "," in body else f"{abs(v):.{digits}f}"
    return sign + out.replace(".", ",") + (" %" if body.endswith(" ") else "%" if percent else "")


def render_text(template, value):
    """The same template as Sheet.live, the numbers taken from `value(name)` — the wording of the Word document (doc_factors.py)."""
    def sub(m):
        name, _, fmt = m.group(1).partition(":")
        mod = name[-1] if name[-1] in "%Δ#" else ""
        name = name[:-1] if mod else name
        if mod:
            e, d = value(name), value(name + "@0")
            if not (isinstance(e, (int, float)) and isinstance(d, (int, float))) or d == 0:
                raise ValueError(f"{m.group(1)}: {e!r} / {d!r} is not a number")
            v, fmt = {"%": (e - d) / d, "Δ": e - d, "#": e / d * 100}[mod], fmt or MOD_FMT[mod]
        else:
            v, fmt = value(name), fmt or NUM
        return fmt_ru(v, fmt)
    return PH.sub(sub, template)


class Values:
    """The numbers of the recalculated sheet under the names of the templates (a plain name — column E, @0 — D, @G..@I)."""

    def __init__(self, wb, sheet, rows, named):
        self.ws, self.wb, self.rows, self.named = wb[sheet], wb, rows, named

    def __call__(self, name):
        col = "E"
        if "@" in name:
            name, col = name.split("@")
            col = "D" if col == "0" else col.upper()
        if name in self.rows:
            return self.ws[f"{col}{self.rows[name]}"].value
        sheet, addr = self.named[name].rsplit("!", 1)
        return self.wb[sheet.strip("'").replace("''", "'")][addr].value


class Sheet:
    """Writer of the justification sheet: blocks of numbered rows with a live text, paragraphs and notes."""

    def __init__(self, wb):
        if JUST in wb.sheetnames:
            del wb[JUST]
        self.ws = wb.create_sheet(JUST, wb.index(wb[S68]) + 1)
        self.ws.sheet_view.showGridLines = False
        for col, width in WIDTHS.items():
            self.ws.column_dimensions[col].width = width
        self.blocks, self.rows, self.named = [], {}, {}

    def name(self, name, sheet, addr):
        self.named[name] = ref(sheet, addr)

    def block(self, key, title, cols=DEFAULT_COLS):
        self.blocks.append({"key": key, "title": title, "cols": tuple(cols), "raw": []})

    def row(self, key, label, unit, d, e, growth=RATE, text=None, extras=(), bold=False, fmt=NUM, indent=1, sub=False):
        if not (growth is None or growth in (RATE, DIFF, DELTA) or (isinstance(growth, str) and growth.startswith("="))):
            raise TypeError(f"row {key}: growth must be RATE, DIFF, DELTA, None or a formula; the text goes through text=")
        self.blocks[-1]["raw"].append({"kind": "row", "key": key, "label": label, "unit": unit, "d": d, "e": e, "growth": growth,
                                       "text": text, "extras": list(extras), "bold": bold, "fmt": fmt, "indent": indent, "sub": sub})

    def text(self, template, kind="text"):
        self.blocks[-1]["raw"].append({"kind": kind, "text": template})

    # ---------------------------------------------------------------- references and live texts
    def _ref(self, name):
        col = "E"  # without a suffix the plan column; @0 — the column of 2026, @G/@H/@I — the additional columns of the row
        if "@" in name:
            name, col = name.split("@")
            col = "D" if col == "0" else col.upper()
        if name in self.rows:
            return f"${col.upper()}${self.rows[name]}"
        return self.named[name]

    def live(self, template):
        parts = []
        for i, part in enumerate(PH.split(template)):
            if i % 2 == 0:
                if part:
                    parts.append('"' + part.replace('"', '""') + '"')
                continue
            name, _, fmt = part.partition(":")
            mod = name[-1] if name[-1] in "%Δ#" else ""
            name = name[:-1] if mod else name
            if mod:
                e, d = self._ref(name), self._ref(name + "@0")
                expr = {"%": f"({e}-{d})/{d}", "Δ": f"{e}-{d}", "#": f"({e}/{d})*100"}[mod]
                fmt = fmt or MOD_FMT[mod]
            else:
                expr, fmt = self._ref(name), fmt or NUM
            parts.append(f'TEXT({expr},"{fmt}")')
        return "=" + "&".join(parts)

    # ---------------------------------------------------------------- layout and rendering
    def layout(self):
        r = 5
        for b in self.blocks:
            b["header"], b["items"] = r, []
            r += 1
            for it in b["raw"]:
                it["row"] = r
                b["items"].append(it)
                if it["kind"] == "row" and it["key"]:
                    self.rows.setdefault(it["key"], r)
                r += 1
            r += 1
        self.end = r

    def _put(self, col, r, v, align, fmt=None, bold=False, size=11, italic=False, fill=None):
        c = self.ws[f"{col}{r}"]
        v = v(r) if callable(v) else v  # a callable gets the row number: formulas may need the rows of other lines
        c.value = v
        if isinstance(v, (int, float)) or (isinstance(v, str) and v.startswith("=")):
            c.number_format = fmt or NUM
        c.font = font(size, bold, italic)
        c.border = BORDER
        c.alignment = Alignment(horizontal=align, vertical="top" if align == "left" else "center", wrap_text=True)
        if fill:
            c.fill = fill

    @staticmethod
    def _growth(it):
        r, kind = it["row"], it["growth"]
        if kind is None:
            return X, None
        if isinstance(kind, str) and kind.startswith("="):
            return kind, "0.0"
        texts = f"NOT(ISNUMBER(D{r})),NOT(ISNUMBER(E{r}))"
        if kind == RATE:  # a ratio makes sense for a positive base and a non-negative plan only: a loss turning into a profit is "х"
            return f'=IF(OR({texts},N(D{r})<=0,N(E{r})<0),"{X}",ROUND(E{r}/D{r}*100,1))', "0.0"
        return f'=IF(OR({texts}),"{X}",ROUND(E{r}-D{r},1))', "+0.0;-0.0;0.0" if kind == DIFF else "+#,##0.0;-#,##0.0;0.0"

    def render(self):
        ws = self.ws
        for i in (1, 2, 3):  # the title rows
            ws.merge_cells(start_row=i, start_column=1, end_row=i, end_column=10)
        self._put("A", 1, 'Обоснование темпов роста показателей бизнес-плана филиала "Бубны" УП "МИНГАЗ" на 2027 год '
                         "(факторный анализ: фактор → влияние на показатель)", "left", bold=True, size=14)
        self._put("A", 2, "Графы «2026» и «2027» — ссылки на формы бизнес-плана; текст обоснования — формулы от этих чисел "
                         "(меняется план — меняется формулировка). Реестр темпов роста — в конце листа.", "left", size=9, italic=True)
        self._put("A", 3, "тыс. руб., если единица измерения не указано иначе; «х» — показатель не применяется; у цен изменение показано "
                         "в процентах, у рентабельности и долей — в пунктах", "left", size=9, italic=True)
        for i, h in enumerate((22, 26, 26), 1):
            ws.row_dimensions[i].height = h
        for i, text in enumerate(["№", "Показатель", "Ед. изм.", *DEFAULT_COLS[:3], "", "", "", TEXT_HEAD], 1):
            self._put(get_column_letter(i), 4, text, "center", bold=True, size=10, fill=HEAD_FILL)
        ws.row_dimensions[4].height = 30
        for b in self.blocks:
            self._render_block(b)

    def _render_block(self, b):
        ws, r = self.ws, b["header"]
        registry = b["key"] == "registry"
        for i in range(1, 11):
            self._put(get_column_letter(i), r, None, "center", fill=HEAD_FILL)
        self._put("B", r, b["title"], "left", bold=True, size=12, fill=HEAD_FILL)
        for col, text in zip("DEFGHI", b["cols"]):
            self._put(col, r, text or None, "center", bold=True, size=10, fill=HEAD_FILL)
        self._put("J", r, "Обоснование (из разделов А–Л)" if registry else TEXT_HEAD, "center", bold=True, size=10, fill=HEAD_FILL)
        ws.row_dimensions[r].height = 44 if any(b["cols"][3:]) else 24
        n = 0
        for it in b["items"]:
            r = it["row"]
            if it["kind"] != "row":
                self._put("A", r, None, "center")
                self._put("B", r, self.live(it["text"]), "left", size=10, italic=it["kind"] == "note")
                for col in "CDEFGHIJ":
                    self._put(col, r, None, "left", size=10)
                ws.merge_cells(f"B{r}:J{r}")  # after the styles: a merged cell takes the style of its top-left cell
                ws.row_dimensions[r].height = LINE * max(1, math.ceil(_est(it["text"]) / PAR_CHARS))
                continue
            if not it["sub"]:
                n += 1
            label = it["label"]
            self._put("A", r, "" if it["sub"] else n, "center", bold=it["bold"])
            self._put("B", r, label if label.startswith("=") else " " * 3 * it["indent"] + label, "left", bold=it["bold"])
            self._put("C", r, it["unit"], "center")
            self._put("D", r, it["d"], "right", fmt=it["fmt"], bold=it["bold"])
            self._put("E", r, it["e"], "right", fmt=it["fmt"], bold=it["bold"])
            f, fmt = self._growth(it)
            self._put("F", r, f, "right", fmt=fmt, bold=it["bold"])
            for col, v in zip("GHI", it["extras"]):
                self._put(col, r, v, "right", fmt=it["fmt"])
            text = it["text"]
            self._put("J", r, text if text and text.startswith("=") else (self.live(text) if text else None), "left", size=10)
            lines = max(math.ceil(len(str(label)) / LABEL_CHARS), math.ceil(_est(text) / TEXT_CHARS), 1)
            ws.row_dimensions[r].height = 15 if lines == 1 else LINE * lines + 3
        if registry:  # the place of the growth cells spans two columns; the row is as tall as the justified row
            for it in b["items"]:
                r, src = it["row"], it["source"]
                ws.merge_cells(f"H{r}:I{r}")
                ws[f"F{r}"].number_format = ws[f"F{src}"].number_format  # a rate keeps its p.p. format
                ws[f"H{r}"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                lines = max(math.ceil(len(str(ws[f"H{r}"].value)) / 30), math.ceil(ws.row_dimensions[src].height / LINE))
                ws.row_dimensions[r].height = LINE * lines + 3


def _by_key(rows, keys):
    """Source of a monthly layout: its rows and the map are taken from the row map of the build registry."""
    m = {rows[k]: v for k, v in keys.items() if k in rows}
    return {"rows": sorted(m), "map": m}


def growth_sources(cash_rows, forms, mz=None):
    """Growth columns of the visible forms: form, column, rows, rows where the cell is a difference (p.p.), map row -> key.
    `mz` — the material costs by article (the two annual tables); without it they are not built."""
    k68 = {6: "herd", 7: "cows", 8: "milk_total", 9: "milk_yield", 10: "fat", 11: "calves", 12: "gain_total", 13: "adg", 14: "milk_sold",
           15: "meat_sold", 17: "area_grain", 18: "area_rapeseed", 19: "area_soya", 20: "area_flax", 21: "area_corn", 22: "area_annual",
           23: "area_grasses", 24: "area_corn_silage", 25: "yield_all", 26: "yield_grain", 27: "yield_annual", 28: "yield_grasses",
           29: "yield_corn_silage", 30: "gross_all", 31: "hay", 32: "haylage", 33: "kernel_haylage", 34: "silage", 35: "feed_units",
           36: "feed_units_head", 38: "vp_cur", 40: "vp_comp", 41: "hc", 42: "vp_comp_emp", 43: "revenue", 45: "revenue_net", 46: "cost",
           47: "profit", 48: "other_rev", 49: "ros", 50: "net", 51: "hc", 52: "wage", 53: "rev_emp", 54: "receivables", 55: "payables",
           57: "help", 58: "help", 60: "va_emp", 61: "invest"}
    k13 = {9: "herd", 11: "cows", 12: "milk_total", 13: "milk_yield", 14: "fat", 15: "calves", 16: "gain_total", 17: "grow", 18: "adg",
           19: "milk_sold", 20: "meat_sold", 22: "area_grain", 23: "area_rapeseed", 24: "area_soya", 25: "area_corn_all",
           26: "area_annual", 27: "area_grasses", 28: "yield_grain", 29: "yield_rapeseed", 30: "yield_annual", 31: "yield_grasses",
           32: "yield_corn", 33: "yield_corn_silage", 34: "gross_grain", 35: "gross_rapeseed", 36: "gross_corn", 37: "hay",
           38: "haylage", 39: "kernel_haylage", 40: "silage", 45: "vp_cur", 46: "vp_comp", 52: "hc", 53: "vp_comp_emp", 54: "output",
           55: "revenue", 56: "revenue_net", 57: "rev_emp", 60: "cost", 61: "mat_net", 62: "other_el", 63: "va", 64: "va_emp",
           65: "profit", 66: "subsidy", 67: "smeta", 68: "profit_current", 69: "inv_inc", 70: "inv_other", 71: "inv_exp",
           72: "lease_sub", 73: "interest", 74: "lease", 75: "profit_fin_inv", 76: "net", 77: "ros", 78: "ros_sales", 79: "cost_all",
           80: "depr", 81: "labor", 82: "contrib", 83: "other_el", 84: "mat", 90: "hc", 91: "wage", 95: "fund", 106: "invest"}
    k77 = {6: "crops_rev", 18: "liv_rev", 27: "other_rev", 33: "revenue", 35: "cost", 37: "crops_cost", 38: "liv_cost", 39: "other_cost",
           40: "taxes", 42: "crops_tax", 43: "liv_tax", 45: "smeta_cost", 46: "profit", 48: "crops_profit", 49: "liv_profit",
           50: "other_profit"}
    k54 = {6: "revenue", 7: "taxes", 8: "revenue_net", 9: "cost", 10: "smeta_cost", 11: "profit", 12: "profit_current", 13: "smeta",
           14: "subsidy", 15: "inv_result", 16: "inv_exp", 17: "inv_inc", 18: "lease_sub", 19: "lease", 20: "interest", 25: "net",
           28: "net_income", 30: "ros", 31: "ros_sales"}
    k37 = {7: "hc", 8: "hc", 9: "workers", 10: "specialists", 11: "managers", 12: "clerks", 14: "aup", 15: "aup_share", 24: "fund_all",
           25: "fund", 26: "contract", 27: "wage", 28: "wage", 30: "tariff"}
    dbst, zp = forms["dbst"], forms["zp"]
    k_dbst = {"rev": "revenue", "tax": "taxes", "rev_net": "revenue_net", "cost": "cost", "mz_s": "cost_mat", "labor_s": "cost_labor",
              "soc_s": "cost_soc", "depr_s": "cost_depr", "profit": "profit", "net": "net", "ros": "ros", "ros_sales": "ros_sales",
              "hc": "hc", "rev_c": "revenue", "rev_emp": "rev_emp", "vp": "vp_cur", "mat_all": "mat", "va": "va", "va_c": "va",
              "va_emp": "va_emp", "cost_all": "cost_all", "mz": "mat", "labor": "labor", "contrib": "contrib", "depr": "depr",
              "other": "other_el", "c_purch": "purch", "c_p_zoo": "p_zoo", "c_p_vet": "p_vet", "c_p_agro": "p_agro",
              "c_p_eng": "p_eng", "c_fuel": "fuel", "c_energy": "energy", "c_services": "services"}
    k_zp = {"hc": "hc", "fund": "fund", "contract": "contract", "fund_all": "fund_all", "contrib": "contrib", "full": "fund_soc",
            "wage": "wage", "rev": "revenue", "rev_c": "revenue", "va": "va", "va_c": "va", "rev_emp": "rev_emp", "va_emp": "va_emp",
            "share": "share"}
    f51, f52, f53, f55, f49 = forms["51"], forms["52"], forms["53"], forms["55"], forms["49"]
    cash = {"crops": "crops_rev", "milk": "milk_rev", "milk_t": "milk_kw", "meat": "meat_rev", "meat_t": "meat_sold",
            "liv": "liv_rev", "other": "other_rev", "revenue": "revenue", "revenue_c": "revenue", "subsidy": "subsidy",
            "other_inc": "other_inc", "income": "income", "payroll": "payroll", "purch": "purch", "p_zoo": "p_zoo", "p_vet": "p_vet",
            "p_agro": "p_agro", "p_eng": "p_eng", "p_canteen": "p_canteen", "fuel": "fuel", "energy": "energy", "services": "services",
            "smeta": "smeta", "interest": "interest", "expense": "expense", "invest": "invest_fs", "mingaz": "mingaz", "depr": "depr"}
    out = [
        {"form": S68, "short": "6.8", "col": "J", "rows": list(k68), "diff": [49], "map": k68},
        {"form": T13, "short": "Т13", "col": "F", "rows": list(range(9, 41)) + list(range(45, 85)) + [90, 91, 95, 106],
         "diff": [51, 77, 78], "map": k13},
        {"form": PLAN77, "short": "7.7", "col": "D", "rows": list(k77), "diff": [], "map": k77},
        {"form": P54, "short": "ПРИБЫЛЬ 54", "col": "I", "rows": list(k54), "diff": [30, 31], "map": k54},
        {"form": T37, "short": "ТРУД 37", "col": "I", "rows": list(k37), "diff": [15], "map": k37},
        {"form": T28, "short": "табл. 28", "col": "G", "rows": [6, 7], "diff": [], "map": {6: "feed_milk", 7: "feed_gain"}},
        {"form": CASH_M, "short": "денеж. бюджет", "col": "E", "diff": [], **_by_key(cash_rows, cash)},
        {"form": DBST, "short": "ДБ-ст", "col": "E", "diff": [dbst["ros"], dbst["ros_sales"]], **_by_key(dbst, k_dbst)},
        {"form": ZP, "short": "Зар. плата", "col": "E", "diff": [zp["share"]], **_by_key(zp, k_zp)},
        {"form": F51, "short": "51", "col": "F", "diff": [],
         "rows": [f51["total"], f51["mz"], f51["rest"], *f51["kinds"], f51["feeds"], f51["own_feed"], f51["var"], f51["fixed"], 22, 23, 25, 32, 33],
         "map": {f51["total"]: "cost_all", f51["mz"]: "mat", f51["rest"]: "mat_rest", f51["feeds"]: "mat_feeds",
                 f51["own_feed"]: "own_feed", f51["var"]: "var", f51["fixed"]: "fixed", 22: "labor", 23: "contrib", 25: "other_el",
                 32: "mat_intensity", 33: "cost_per_ruble", **{r: "mat_rest" for r in f51["kinds"]}}},
        {"form": F52, "short": "52", "col": "M", "diff": [], "rows": [5, 6, f52["va"], f52["hc"], f52["va_emp"]],
         "map": {5: "output", 6: "mat_net", f52["va"]: "va", f52["hc"]: "hc", f52["va_emp"]: "va_emp"}},
        {"form": F53, "short": "53", "col": "F", "diff": [], **_by_key(f53, {"dep": "depr", "inv": "invest_fs"})},
        {"form": F55, "short": "55", "col": "G", "diff": [],
         "rows": sorted([*(f55[k] for k in ("vat", "accrued", "credit", "materials", "capex", "profit", "soc", "total")), 30]),
         "map": {f55["vat"]: "vat", f55["accrued"]: "taxes", f55["credit"]: "vat_credit", f55["materials"]: "purch",
                 f55["capex"]: "invest", f55["profit"]: "taxes_profit", f55["soc"]: "contrib", f55["total"]: "taxes_total",
                 30: "contrib"}},
        {"form": F49, "short": "49", "col": "G", "diff": [],
         **_by_key(f49, {"total": "repair", "livestock": "repair_liv", "engineering": "repair_eng"})},
        {"form": C25, "short": "25", "col": "Y", "diff": [], "rows": [9, 12], "map": {9: "milk_ucost", 12: "meat_ucost"}},
        {"form": VP, "short": "ВП2026", "col": "L", "diff": [], "rows": list(range(9, 41)),
         "map": {9: "vpw_milk", 10: "vpw_grow", 11: "vp_liv", 12: "vp_liv", 13: "vp_liv", 15: "vpw_wheat", 16: "vpw_triticale",
                 17: "vpw_barley", 19: "vpw_soya", 20: "vpw_corn", 23: "vpw_grass", 24: "vpw_grass_annual", 25: "vpw_hay",
                 26: "vpw_corn_silage", 30: "vpw_rapeseed", 31: "vpw_straw", 33: "vpw_grass_seeds", 35: "vpw_flax", 36: "vpw_wip",
                 38: "vpw_wip2", 39: "vp_crops", 40: "vp_comp"}},
        {"form": S20, "short": "СВОД 20", "col": "E", "diff": [], "rows": [6, 7, 8, 9, 10, 11, 13, 14],
         "map": {6: "milk_yield", 7: "adg", 8: "adg", 9: "meat_weight", 10: "meat_weight", 11: "calves_rate", 13: "density_herd",
                 14: "density_cows"}},
        {"form": R4, "short": "табл. 4", "col": "K", "diff": [], "rows": [5, 6, 7, 9, 10, 12, 18, 19, 20, 21, 22, 23],
         "map": {5: "gross_all", 6: "gross_grain", 7: "gross_winter", 9: "gross_triticale", 10: "gross_wheat", 12: "gross_spring",
                 18: "gross_lupin", 19: "gross_corn", 20: "gross_tech", 21: "gross_soya", 22: "gross_rapeseed", 23: "gross_rapeseed"}},
        {"form": M19, "short": "МОЛОКО 19", "col": "M", "diff": [], "rows": list(range(8, 27)),
         "map": {r: "milk_total" for r in range(8, 27)}},
    ]
    if mz:
        zt = mz["zt_elements"]
        out += [{"form": MZ, "short": "МАТЗАТРАТЫ", "col": mz["col"], "diff": [], "rows": mz["mz_rows"],
                 "map": dict(zip(mz["mz_rows"], MZ_KEYS))},
                {"form": ZATR, "short": "ЗАТРАТЫ", "col": mz["col"], "diff": [],
                 "rows": mz["zt_articles"] + [zt["labor"], zt["contrib"], zt["mz_depr"], *(zt[k] for k in MZ_OTHERS)],
                 "map": {**dict(zip(mz["zt_articles"], MZ_KEYS)), zt["labor"]: "labor", zt["contrib"]: "contrib",
                         zt["mz_depr"]: "mz_depr", **{zt[k]: k for k in MZ_OTHERS}}}]
    return out


# facts of 2025 (business plan of 2026, «РАСТЕНИЕВОДСТВО 4», «факт 2025 год») and the plan of 2027 of the branch form
# (форма сх 2026–2030, the sheet «ТЭП (2)» of 08.12.2026): typed — these files are not parts of the workbook. The headcount of 2027
# is taken in the edition of 13.12.2026 (bp/sources.HC_REVISION); the revenue and the value added per a worker of the form follow
# it as in the sheet of the form (F56 = F45 / F54, F58 = F57 / F54).
Y2025 = {"grain": 56.24, "winter": 60.47, "rapeseed": 24.6, "corn": 75.67, "soya": 16.23}
TEP = {"revenue": 17775, "rev_net": 16159, "cost": 15618, "profit": 541, "profit_crops": 358, "profit_liv": 131, "net": 304,
       "ros": 3.5, "hc": HC_TOTAL_2027, "rev_emp": 17775 / HC_TOTAL_2027, "va": 4780, "va_emp": 4780 / HC_TOTAL_2027,
       "vp": 23094.07, "vp_crops": 8895.03,
       "vp_liv": 14199.04, "milk_total": 9371, "milk_yield": 7854, "gain": 776.9, "adg": 790, "milk_sold": 8808, "meat_sold": 693.2,
       "yield": 54.4, "rapeseed_yield": 40, "gross_grain": 4895, "gross_corn": 4750, "gross_rapeseed": 1600}
HC_CUT = HC_FORM_2027 - HC_TOTAL_2027  # the headcount of 2027 taken off the form of 08.12.2026 by the revision of 13.12.2026
WAGE_GROWTH_2027 = WAGE_TARGET_CUM[3] / fact_value("wage") * 100  # the average wage of 2027 to the estimate of 2026 (109,8 %)
K_REV = rev_emp_rate() / WAGE_GROWTH_2027  # the rate of the revenue per a worker to the rate of the average wage
K_VA = VA_TOTAL_2027 / HC_TOTAL_2027 / fact_value("va_emp") * 100 / WAGE_GROWTH_2027  # the same for the value added per a worker
FORM_EDITION = "численность 2027 года — в редакции от 13.12.2026"  # of the block Л: the form is corrected for the headcount
HIST = "Источник: бизнес-план 2026 года, лист «РАСТЕНИЕВОДСТВО 4» (факт 2025 года); данные 2024 года в исходных файлах отсутствуют."
PURCH = ("По плану закупок (К_ЗАКУПКИ 2027, лист «ПЛАН ЗАКУПОК 2027»); база 2026 года — план закупок 2026 года: оценка исполнения "
         "в разрезе статей отсутствует.")
BACK = "План 2026 года — обратный расчёт от оценки и процента выполнения."


def build(wb, a, cash_rows, forms, mz=None):
    """The sheet and its registry: blocks, rows and the growth sources (for verify.py and doc_factors.py)."""
    s = Sheet(wb)
    s.name("agro_ha", "ЗЕМЛЕПОЛЬЗОВАНИЕ", "B6")
    k68, k13, k77, k37 = (lambda row: two(S68, row)), (lambda row: two(T13, row)), (lambda row: two(PLAN77, row, "B", "C")), \
        (lambda row: two(T37, row))
    p75 = lambda d, e: cells(REV75, d, e)
    cash = lambda key: (f"={q(CASH_M)}!C{cash_rows[key]}", f"={q(CASH_M)}!X{cash_rows[key]}")
    f51, f55, f49 = forms["51"], forms["55"], forms["49"]
    k51 = lambda key: (f"={q(F51)}!D{f51[key]}", f"={q(F51)}!E{f51[key]}")
    k53 = lambda row: cells(F53, f"D{row}", f"E{row}")
    k55 = lambda key: cells(F55, f"E{f55[key]}", f"F{f55[key]}")
    k49 = lambda key: cells(F49, f"E{f49[key]}", f"F{f49[key]}")
    db = lambda key: (f"={q(DBST)}!C{forms['dbst'][key]}", f"={q(DBST)}!X{forms['dbst'][key]}")
    r4_area, r4_yield, r4_gross = (lambda row: two(R4, row, "C", "H")), (lambda row: two(R4, row, "D", "I")), \
        (lambda row: two(R4, row, "E", "J"))
    # chain substitution of the revenue: the change, the part of the volume and the part of the price (VAT 10 %)
    chain = lambda q, p: (lambda J: f"=E{J}-D{J}",
                          lambda J: f"=ROUND(($E${s.rows[q]}-$D${s.rows[q]})*$D${s.rows[p]}*1.1/1000,1)",
                          lambda J: f"=ROUND($E${s.rows[q]}*($E${s.rows[p]}-$D${s.rows[p]})*1.1/1000,1)")

    # ---- А. контрольные цифры
    s.block("control", "А. Контрольные цифры бизнес-плана на 2027 год и их обоснование")
    s.row("revenue", "Выручка от реализации продукции, работ, услуг (с НДС)", "тыс. руб.", *k68(43), bold=True,
          text="Прирост {revenueΔ} тыс. руб. ({revenue%}): молоко {milk_revΔ} (продажи {milk_sold%}, жирность {fat%}, цена зачётной "
               "тонны {price_milk%}), мясо КРС {meat_revΔ} (продажи {meat_sold%}), растениеводство {crops_revΔ} (рапс: урожайность "
               "52,9 → 40 ц/га), прочие {other_revΔ}. Разложение на объём и цену — блок В.")
    s.row("rev_emp", "Выручка на 1 среднесписочного работающего", "тыс. руб./чел.", *k68(53),
          text=f"Выручка {{revenue%}} при численности {{hc%}}: {{rev_emp@0}} → {{rev_emp}} ({{rev_emp%}}) — не ниже оценки 2026 года, "
               f"условие согласования плана. При численности формы от 08.12.2026 ({fmt_ru(HC_FORM_2027, INT)} чел.) выручка на "
               f"работающего снижалась до {fmt_ru(REV_2027 / HC_FORM_2027, NUM)} ({fmt_ru(rev_emp_rate(HC_FORM_2027), '0.0')} %), "
               "поэтому 13.12.2026 численность пересмотрена. Пояснение — блок И.")
    s.row("cost", "Себестоимость реализованной продукции", "тыс. руб.", *k68(46),
          text="Прирост {costΔ} ({cost%}): животноводство {liv_costΔ}, растениеводство {crops_costΔ}; по элементам — "
               "оплата труда {labor%}, материальные затраты {mat%}, амортизация {depr%}.")
    s.row("profit", "Прибыль от реализации", "тыс. руб.", *k68(47),
          text="{profitΔ}: выручка без налогов {revenue_netΔ} при себестоимости {costΔ}; животноводство {liv_profit@0} → {liv_profit}, "
               "растениеводство {crops_profitΔ}.")
    s.row("ros_sales", "Рентабельность продаж", "%", *cells(P54, "D31", "E31"), DIFF,
          "Прибыль {profit%} при выручке {revenue%} → рентабельность продаж {ros_salesΔ} п.п.")
    s.row("net", "Чистая прибыль", "тыс. руб.", *k68(50),
          text="{netΔ}: от реализации {profitΔ}, дотации и надбавки {subsidyΔ}, инвестиционные доходы {inv_incΔ} при росте расходов по смете "
               "на {smetaΔ:#,##0.0}; финансовая и инвестиционная деятельность — {profit_fin_invΔ} (мост — ПРИБЫЛЬ 54).")
    s.row("wage", "Среднемесячная заработная плата", "руб.", *k68(52),
          text="{wage@0} → {wage} руб. ({wage%}): контрольная цифра формы сх; помесячный график — лист «Зар плата». Соотношение с "
               "производительностью труда — блок И.")
    s.row("hc", "Среднесписочная численность", "чел.", *k68(51),
          text=f"{{hc%}} ({{hcΔ}} чел.) к оценке 2026 года; к форме от 08.12.2026 — на {fmt_ru(HC_CUT, INT)} чел. меньше: численность "
               f"уточнена по фактическому наличию (январь–ноябрь 2026 года — {fmt_ru(HC_ACTUAL_11M_2026, NUM)}), с января — "
               f"{fmt_ru(HC_2027[0], NUM)} чел.; приём — сезонные полевые работы с апреля и инвестиционные проекты с выходом на "
               "мощность в 2028 году. Помесячно — К_ДОПУЩЕНИЯ 2027.")
    s.row("va_emp", "Добавленная стоимость на 1 среднесписочного работающего", "тыс. руб./чел.", *k68(60),
          text="Добавленная стоимость {va%} при численности {hc%}: {va_emp@0} → {va_emp}. Пояснение — блок И (соотношение темпов).")

    # ---- Б. выполнение бизнес-плана 2026
    s.block("plan2026", "Б. Выполнение бизнес-плана 2026 года (оценка к плану) и перенос мер на 2027 год",
            ("план 2026 г.", "оценка 2026 г.", "% выполнения", "", "", ""))
    z = lambda addr: f"={ref(CASH_26, addr)}"
    s.row("crops_plan", "Растениеводство — выручка", "тыс. руб.", z("D15"), p75("F7", "U7")[0],
          text="Перевыполнение {crops_planΔ}: урожайность рапса 52,9 ц/га против 33 ц/га по плану 2026 года — валовой сбор "
               "2 117 т против 1 320 т; пшеница — 2 206 т против 2 320 т по плану.")
    s.row("liv_plan", "Животноводство — выручка", "тыс. руб.", z("D35"), p75("F17", "U17")[0],
          text="Недовыполнение {liv_planΔ} — объёмный фактор по молоку и мясу.")
    s.row("milk_plan", "молоко — выручка", "тыс. руб.", z("D37"), p75("F19", "U19")[0], sub=True,
          text="Продано {milk_t_plan} т против плана {milk_t_plan@0} т ({milk_t_plan#} % выполнения); надой 8 758 т.")
    s.row("milk_t_plan", "молоко — физический вес", "т", z("D38"), f"={ref(COST74, 'D18')}", sub=True,
          text="План продаж 2027 года {milk_sold} т ({milk_sold%} к оценке) обеспечен удоем {milk_yield} кг.")
    s.row("meat_plan", "мясо КРС — выручка", "тыс. руб.", z("D39"), p75("F20", "U20")[0], sub=True,
          text="Продано {meat_t_plan} т против плана {meat_t_plan@0} т ({meat_t_plan#} % выполнения): привес 684 т, 725 г.")
    s.row("meat_t_plan", "мясо КРС — объём", "т", z("D40"), p75("D20", "G20")[0], sub=True,
          text="План продаж 2027 года {meat_sold} т; привес {gain_total} т при среднесуточном {adg} г (показатели формы сх).")
    s.row("other_plan", "Прочая продукция, работы и услуги", "тыс. руб.", z("D42"), p75("F23", "U23")[0], text="По факту 2026 года.")
    s.row("revenue_plan", "Всего выручка", "тыс. руб.", z("D43"), p75("F29", "U29")[0], bold=True,
          text="Выручка выполнена на {revenue_plan#} % ({revenue_plan@0} → {revenue_plan} тыс. руб.).")
    s.row("cost_plan", "Себестоимость реализованной продукции", "тыс. руб.", lambda J: f"=ROUND(E{J}/0.926,0)",
          f"={ref(PLAN77, 'B35')}", text="{cost_plan#} %. " + BACK)
    s.row("profit_plan", "Прибыль от реализации", "тыс. руб.", lambda J: f"=ROUND(E{J}/1.055,0)", f"={ref(PLAN77, 'B46')}",
          text="{profit_plan#} %. " + BACK)
    s.row("taxes_plan", "Налоги и сборы, исчисляемые из выручки", "тыс. руб.",
          lambda J: f"=D{s.rows['revenue_plan']}-D{s.rows['cost_plan']}-D{s.rows['profit_plan']}",
          lambda J: f"=E{s.rows['revenue_plan']}-E{s.rows['cost_plan']}-E{s.rows['profit_plan']}", sub=True,
          text="Расчётно: выручка − себестоимость − прибыль. {taxes_plan%} к плану при выручке {revenue_plan%}; по оценке ставка "
               "10 % применена ко всей товарной продукции.")
    s.row("tax_rate_plan", "доля налогов из выручки в выручке", "%",
          lambda J: f"=ROUND(D{s.rows['taxes_plan']}/D{s.rows['revenue_plan']}*100,2)",
          lambda J: f"=ROUND(E{s.rows['taxes_plan']}/E{s.rows['revenue_plan']}*100,2)", DIFF, sub=True,
          text="Отношение строки выше к выручке; доля выше 1/11 означает ставку 20 % по части продукции.")
    s.row("ros_plan", "Рентабельность продаж", "%", lambda J: f"=ROUND(E{J}-0.3,1)", f"={ref(P54, 'D31')}", DIFF,
          "{ros_planΔ} п.п.")
    s.text("Выводы. 1) Недовыполнение выручки ({revenue_planΔ} тыс. руб.) полностью приходится на животноводство: молоко {milk_planΔ} и "
           "мясо КРС {meat_planΔ} тыс. руб. — продано {milk_t_plan} т молока против {milk_t_plan@0} т и {meat_t_plan} т мяса против "
           "{meat_t_plan@0} т по плану (недобор надоя и привеса). Растениеводство перевыполнено на {crops_planΔ:#,##0.0} тыс. руб. за счёт "
           "урожайности рапса (52,9 ц/га против 33 по плану).")
    s.text("2) Себестоимость выполнена на {cost_plan#} % — выше, чем выручка ({revenue_plan#} %): затраты снижались медленнее выручки. "
           "Прибыль от реализации составила {profit_plan#} % плана за счёт налогов из выручки ({taxes_plan#} % плана); рентабельность "
           "продаж — {ros_planΔ} п.п. к плану. При этом отрасль КРС на мясо оставалась убыточной ({meat_profit@0} тыс. руб.); "
           "прибыль обеспечена молоком ({milk_profit@0}) и растениеводством ({crops_profit@0} тыс. руб.).")
    s.text("3) Перенос на 2027 год: план продаж молока {milk_sold} т и мяса {meat_sold} т обеспечен удоем "
           "{milk_yield} кг и привесом {gain_total} т; сенажные траншеи ТФ «Поня» вводятся с 01.2027; затраты на 1 т мяса снижаются до "
           "{meat_ucost} руб/т; урожайность рапса возвращена к средней (40 ц/га).")

    # ---- В. выручка: объём × цена
    s.block("revenue", "В. Выручка 2027 года: разложение темпа на объём и цену (метод цепных подстановок, выручка с НДС)",
            ("2026 г. (оценка)", "2027 г. (план)", "темп, %", "изменение, тыс. руб.", "в т. ч. за счёт объёма", "в т. ч. за счёт цены"))
    s.row("milk_rev", "Молоко — выручка", "тыс. руб.", *p75("F19", "U19"), bold=True, extras=chain("milk_kw", "price_milk"),
          text="Зачётный вес {milk_kw%} × цена зачётной тонны {price_milk%}: за счёт объёма {milk_rev@H}, за счёт цены {milk_rev@I}; "
               "итого {milk_rev@G} тыс. руб.")
    s.row("milk_sold", "продажа молока (физический вес)", "т", *k68(14),
          text="Надой {milk_total%} при товарности {milk_share@0} → {milk_share} % (расход молока на кормление молодняка); равен "
               "показатели — по форме сх.")
    s.row("milk_share", "товарность — доля продажи в надое", "%",
          lambda J: f"=ROUND({ref(COST74, 'D18')}/{ref(S68, 'D8')}*100,1)",
          lambda J: f"=ROUND({ref(COST74, 'G18')}/{ref(S68, 'E8')}*100,1)", DIFF, text="Отношение строки выше к валовому надою.")
    s.row("milk_kw", "зачётный вес молока", "т", *p75("D19", "G19"),
          text="Физический вес × жирность / 3,6: физический вес {milk_sold%}, жирность {fat@0:0.00} → {fat:0.00} %.")
    s.row("price_milk", "цена 1 т зачётного веса без НДС", "руб.", *p75("E19", "T19"),
          text="Таблица 22 (СВОД РЕАЛИЗАЦИЯ 21): {price_milk22@0:0.000} → {price_milk22:0.000} руб/кг ({price_milk22%}); в модели — цена "
               "в расчёте выручки — {price_milk@0:0.0} → {price_milk:0.0} руб/т зачётного веса ({price_milk%}).")
    s.row("meat_rev", "Мясо КРС — выручка", "тыс. руб.", *p75("F20", "U20"), bold=True, extras=chain("meat_sold", "price_meat"),
          text="Объём {meat_sold%} и цена за тонну {price_meat%}: за счёт объёма {meat_rev@H}, за счёт цены {meat_rev@I}; итого {meat_rev@G}.")
    s.row("meat_sold", "продажа мяса КРС", "т", *p75("D20", "G20"),
          text="Привес {gain_total%} (среднесуточный {adg%}) — откормочные площадки и здание молодняка ТФ «Забродье» (выход на мощность "
               "07.2028, эффект 2027 года частичный).")
    s.row("price_meat", "цена 1 т без НДС", "руб.", *p75("E20", "T20"),
          text="В расчёте выручки — цена за тонну {price_meat@0:0.0} → {price_meat:0.0} руб. ({price_meat%}); таблица 22: "
               "{price_cattle@0:0.00} → {price_cattle:0.00} руб/кг ({price_cattle%}). Расхождение знака изменения ({price_meat%} в "
               "расчёте против {price_cattle%} по таблице 22) — к уточнению.")
    s.row("liv_rev", "Животноводство — выручка", "тыс. руб.", *p75("F17", "U17"),
          text="Молоко {milk_revΔ} и мясо КРС {meat_revΔ} тыс. руб.")
    s.row("crops_rev", "Растениеводство — выручка", "тыс. руб.", *p75("F7", "U7"), bold=True,
          extras=[lambda J: f"=E{J}-D{J}", X, X],
          text="Оценка 2026 года в разрезе культур не раскрыта — на объём и цену не разлагается ({crops_rev@G} тыс. руб.). 2027: рапс "
               "{rapeseed_rev} (1 440 т, 1 254 руб/т без НДС), пшеница {wheat_rev}, тритикале {triticale_rev}, соя {soya_rev} "
               "(площадь 20 → 150 га).")
    s.row("wheat_rev", "пшеница", "тыс. руб.", X, f"={ref(REV75, 'U8')}", sub=True,
          text="900 т × 450 руб/т без НДС (таблица 10: 0,43 → 0,45 руб/кг).")
    s.row("triticale_rev", "тритикале", "тыс. руб.", X, f"={ref(REV75, 'U10')}", sub=True,
          text="675 т × 320 руб/т без НДС (таблица 10: 0,30 → 0,32 руб/кг).")
    s.row("soya_rev", "соя", "тыс. руб.", X, f"={ref(REV75, 'U13')}", sub=True,
          text="340 т × 1 150 руб/т без НДС (таблица 10: 1,13 → 1,15 руб/кг).")
    s.row("rapeseed_rev", "рапс", "тыс. руб.", X, f"={ref(REV75, 'U15')}", sub=True,
          text="1 440 т × 1 254 руб/т без НДС (таблица 10: 1,24 → 1,26 руб/кг; средняя цена реализации 1 254 руб/т); валовой сбор "
               "1 600 т против 2 117 т в 2026 году.")
    s.row("other_rev", "Прочая продукция, работы и услуги", "тыс. руб.", *p75("F23", "U23"),
          text="Прочие работы и услуги: {other_rev@0} → {other_rev} тыс. руб.")
    s.row(None, "Итого выручка", "тыс. руб.", *p75("F29", "U29"), bold=True, extras=[lambda J: f"=E{J}-D{J}", X, X],
          text="Итог блока: {revenueΔ} тыс. руб., {revenue%}.")
    s.row("taxes", "Налоги и сборы, исчисляемые из выручки (НДС)", "тыс. руб.", *cells(P54, "D7", "E7"),
          text="Следуют за выручкой ({revenue%}): ставка 10 % на всю товарную продукцию, прочие работы и услуги — 20 %.")
    s.row("crops_tax", "в т. ч. продукции растениеводства", "тыс. руб.", *k77(42), sub=True, text="НДС 10 % на всю продукцию растениеводства.")
    s.row("liv_tax", "в т. ч. продукции животноводства", "тыс. руб.", *k77(43), sub=True, text="НДС 10 %.")
    s.row("revenue_net", "Выручка без налогов и сборов", "тыс. руб.", *cells(P54, "D8", "E8"), text="Выручка минус строка налогов.")

    # ---- Г. животноводство
    s.block("livestock", "Г. Животноводство")
    s.row("herd", "Поголовье КРС на конец года", "гол.", *k68(6),
          text="Приплод {calves%} и сохранность молодняка; рост стада — под здание для содержания молодняка ТФ «Забродье» "
               "(3 800 гол. в 2026 году → 4 150 гол. к 2030 году).")
    s.row("cows", "в т. ч. коровы", "гол.", *k68(7), sub=True,
          text="Без изменения ({cows} гол.): фермы укомплектованы, надой растёт за счёт продуктивности.")
    s.row("density_herd", "Поголовье КРС на 100 га сельхозугодий", "гол.", *two(S20, 13, "C", "D"), sub=True,
          text="Поголовье {herd%} при площади сельхозугодий {agro_ha:0} га.")
    s.row("density_cows", "в т. ч. коров", "гол.", *two(S20, 14, "C", "D"), sub=True,
          text="Площадь сельхозугодий без изменения — {agro_ha:0} га (в оценке 2026 года — та же площадь по форме сх); "
               "коровы без изменения ({cows} гол.).")
    s.row("milk_total", "Валовый надой молока", "т", *k68(8), bold=True,
          text="Надой {milk_total%} ({milk_total@0} → {milk_total} т) при поголовье коров без изменения — за счёт удоя {milk_yield%}; "
               "показатели — по форме сх. Фактор — сенажные траншеи ТФ «Поня» (ввод 01.2027): снижение потерь кормов, "
               "полнорационное кормление.")
    s.row("milk_yield", "Удой на 1 фуражную корову", "кг", *k68(9),
          text="{milk_yield@0} → {milk_yield} кг ({milk_yield%}); показатель — по форме сх. В таблице 19 удой — валовый надой "
               "за вычетом молока на выпойку в расчёте на корову; помесячная структура — по оценке 2026 года.")
    s.row("fat", "Жирность молока", "%", *k68(10), fmt="0.00",
          text="{fat@0:0.00} → {fat:0.00} %: рацион на сенаже нового заготовления (ТФ «Поня»); через зачётный вес даёт часть прироста "
               "выручки молока.")
    s.row("calves", "Валовой приплод", "гол.", *k68(11),
          text="Выход телят на 100 коров {calves_rate%} — итог работы с воспроизводством стада; приплод — база роста поголовья и привеса.")
    s.row("calves_rate", "выход телят на 100 коров", "гол.", *two(S20, 11, "C", "D"), sub=True, text="Данные листа СВОД ПРОИЗВОДСТВО 20.")
    s.row("gain_total", "Валовой привес КРС", "т", *k68(12), bold=True, text="Среднесуточный привес {adg%} × поголовье на выращивании и откорме.")
    s.row("adg", "Среднесуточный привес КРС", "г", *k68(13),
          text="{adg@0} → {adg} г ({adg%}): типовые рационы (ПРИВЕС 18); выход на проектные показатели откормочных площадок и здания "
               "молодняка ТФ «Забродье» — 07.2028, в 2027 году эффект частичный.")
    s.row("grow", "Продукция выращивания КРС", "т", *k13(17), text="Привес {gain_total%} + приплод (вес телят при рождении) − падёж.")
    s.row("meat_weight", "Средний живой вес 1 реализованной головы", "кг", *two(S20, 9, "C", "D"),
          text="Откорм по проектным рационам: сдвиг реализуемого поголовья к высшим весовым категориям.")
    s.name("hay_need", FEED, "D38")  # the hay is short to the requirement: the draft purchases the difference
    s.name("hay_stock", BAL, "C24")
    s.name("hay_buy", BAL, "E24")
    s.row("hay", "Заготовлено сена", "т", *k68(31),
          text="Заготовка по листу КОРМА. Потребность по РАСЧЕТ ПОТРЕБНОСТИ В КОРМАХ — {hay_need:0} т: запас на начало "
               "года {hay_stock:0} т, заготовка {hay:0} т, недостающие {hay_buy:0} т покупаются (БАЛАНС ПРОДУКЦИИ РАСТЕН. 17).")
    s.row("haylage", "Заготовлено сенажа", "т", *k68(32),
          text="Сенажные траншеи ТФ «Поня», ввод 01.2027: снижение потерь при заготовке и хранении.")
    s.row("kernel_haylage", "Заготовлено зерносенажа", "т", *k68(33), text="Не заготавливается.")
    s.row("silage", "Заготовлено силоса", "т", *k68(34),
          text="Кукуруза на силос и зелёный корм: {area_corn_silage@0} → {area_corn_silage} га при урожайности зелёной массы "
               "{yield_corn_silage@0:0.0} → {yield_corn_silage:0.0} ц/га.")
    s.row("feed_units", "Заготовлено всего кормовых единиц (травы)", "т к. е.", *k68(35),
          text="Показатель — по форме сх; структура рациона под продуктивность: удой {milk_yield%}, привес {adg%}.")
    s.row("feed_units_head", "На 1 условную голову", "ц к. е.", *k68(36), text="Показатель — по форме сх.")
    s.name("ration_conc", FEED, "B5")  # shares of the feeds in the rations, in feed units
    s.name("ration_silage", FEED, "B10")
    s.name("ration_haylage", FEED, "B7")
    s.name("ration_gain_conc", FEED, "B21")
    s.name("ration_gain_haylage", FEED, "B23")
    s.name("ration_gain_silage", FEED, "B25")
    s.row("feed_milk_total", "Расход кормов на производство молока", "т к. е.", *cells(T28, "C6", "F6"), sub=True,
          text="Надой {milk_total%} при расходе на 1 т {feed_milk%}: {feed_milk_total@0:0.0} → {feed_milk_total:0.0} т к. е.")
    s.row("feed_milk", "Расход кормов на 1 т молока", "т к. е.", *cells(T28, "D6", "E6"), fmt="0.00",
          text="{feed_milk@0:0.00} → {feed_milk:0.00} т к. е. на 1 т ({feed_milk%}): структура рациона по РАСЧЕТ ПОТРЕБНОСТИ В КОРМАХ — "
               "комбикорм {ration_conc:0.0} %, силос {ration_silage:0.0} %, сенаж {ration_haylage:0.0} % кормовых единиц.")
    s.row("feed_gain_total", "Расход кормов на производство привеса", "т к. е.", *cells(T28, "C7", "F7"), sub=True,
          text="Привес {gain_total%} при расходе на 1 т {feed_gain%}: {feed_gain_total@0:0.0} → {feed_gain_total:0.0} т к. е.")
    s.row("feed_gain", "Расход кормов на 1 т привеса", "т к. е.", *cells(T28, "D7", "E7"), fmt="0.00",
          text="{feed_gain@0:0.00} → {feed_gain:0.00} т к. е. на 1 т ({feed_gain%}): рационы откорма по РАСЧЕТ ПОТРЕБНОСТИ В КОРМАХ — "
               "сенаж {ration_gain_haylage:0.0} %, комбикорм {ration_gain_conc:0.0} %, силос {ration_gain_silage:0.0} % кормовых единиц; "
               "через стоимость кормов даёт затраты на 1 т привеса ниже (раздел Ж, себестоимость 1 т мяса). Оценка 2026 года — удельный "
               "расход проекта бизнес-плана; снижение расхода — к подтверждению зоотехнической службой.")
    s.text("Примечание: рост продажи молока — {milk_sold%}; валовый надой растёт на {milk_total%} ({milk_total@0} → {milk_total} т), "
           "удой — на {milk_yield%} ({milk_yield@0} → {milk_yield} кг); показатели — по форме сх.", "note")

    # ---- Д. растениеводство
    s.block("crops", "Д. Растениеводство: площади, урожайность, валовые сборы")
    for key, label, row, text, main in (
            ("area_grain", "Посевная площадь зерновых и зернобобовых", 6,
             "840 → 900 га: +110 га озимых (740 → 850) при сокращении яровых (люпин) 100 → 50 га.", True),
            ("area_winter", "в т. ч. озимые", 7,
             "Расширение на 110 га — высвобождение пашни (кукуруза на силос и з/м −100 га, промежуточные культуры −100 га, люпин −50 га).",
             False),
            ("area_wheat", "пшеница озимая", 10, "400 → 350 га.", False),
            ("area_triticale", "тритикале озимая", 9, "340 → 450 га: структура озимых в пользу тритикале.", False),
            ("area_barley", "ячмень озимый", 11, "Новая культура: 50 га, 45 ц/га.", False),
            ("area_spring", "яровые (люпин)", 12, "100 → 50 га: урожайность 2026 года 6,1 ц/га.", False),
            ("area_corn", "Кукуруза на зерно", 19, "400 → 500 га: перевод 100 га с кукурузы на силос и зелёный корм.", True)):
        s.row(key, label, "га", *r4_area(row), text=text, fmt=INT, sub=not main)
    s.row("area_corn_silage", "Кукуруза на силос и зелёный корм", "га", *k68(24),
          text="725 → 675 га (оценка 2026 года — по форме сх).", fmt=INT, sub=True)
    s.row("area_corn_all", "Кукуруза — всего", "га", *k13(25), text="1 175 га без изменения: перераспределение между зерном и силосом.", fmt=INT)
    s.row("area_rapeseed", "Рапс озимый", "га", *r4_area(22), text="Без изменения — 400 га.", fmt=INT)
    s.row("area_soya", "Соя", "га", *r4_area(21), text="20 → 150 га: расширение посевов (план 2026 года — 200 га, факт — 20 га).", fmt=INT)
    s.row("area_flax", "Лён", "га", *k68(20), text="Не возделывается.", fmt=INT)
    s.row("area_annual", "Однолетние травы", "га", *k68(22), text="Не возделываются.", fmt=INT)
    s.row("area_grasses", "Многолетние травы", "га", *k68(23),
          text="987 → 970 га (РАСТЕНИЕВОДСТВО 4); СТРУКТУРА ПЛОЩАДЕЙ и ТАБЛИЦА 13 дают 927 → 920 га — расхождение листов "
               "к уточнению.", fmt=INT)
    for key, label, row, text, main in (
            ("yield_grain", "Урожайность зерновых и зернобобовых (бункерный вес)", 6,
             "50,67 → 54,39 ц/га ({yield_grain%}): структурный фактор — доля люпина (6,1 ц/га в 2026 году, 100 га) снижается до 50 га "
             "при 20 ц/га; озимые 56,4 ц/га на уровне 2026 года (56,7) и ниже 2025 года (60,5). Средняя за 2025–2026 гг. — "
             "{avg_grain@0} ц/га, план — {avg_grain#} % к средней.", True),
            ("yield_winter", "Урожайность озимых", 7, "56,69 → 56,41 ц/га: на уровне 2026 года.", False),
            ("yield_wheat", "Урожайность пшеницы", 10, "55,15 → 56 ц/га.", False),
            ("yield_triticale", "Урожайность тритикале", 9, "58,5 → 58 ц/га: на уровне 2026 года.", False),
            ("yield_barley", "Урожайность ячменя", 11, "45 ц/га — новая культура.", False),
            ("yield_spring", "Урожайность яровых (люпина)", 18, "6,1 → 20 ц/га: 2026 год — низкая урожайность; 20 ц/га — уровень "
                                                               "технологической карты.", False),
            ("yield_corn", "Урожайность кукурузы на зерно", 19,
             "92,5 → 95 ц/га (+2,7 %): технологическая карта (РАСТЕНИЕВОДСТВО 4, МИНЕРАЛЬНЫЕ УДОБРЕНИЯ 7).", True),
            ("yield_soya", "Урожайность сои", 21, "24 → 25 ц/га.", False),
            ("yield_rapeseed", "Урожайность рапса озимого", 22,
             "52,92 → 40 ц/га: 2025 год — 24,6 ц/га; план — возврат к средней за 2025–2026 гг. ({avg_rapeseed@0} ц/га).",
             True)):
        s.row(key, label, "ц/га", *r4_yield(row), text=text, fmt="0.00", sub=not main)
    s.row("yield_all", "Урожайность зерновых и кукурузы на зерно", "ц/га", *k68(25), text="Отношение намолоченного к площади обеих культур.",
          fmt="0.00")
    s.row("yield_grasses", "Урожайность многолетних трав", "ц/га", *k68(28), text="По технологической карте кормовых угодий.", fmt="0.00")
    s.row("yield_corn_silage", "Урожайность зелёной массы кукурузы", "ц/га", *k68(29), text="284 ц/га против 292,9 в 2026 году.", fmt="0.00")
    s.row("yield_annual", "Урожайность однолетних трав", "ц/га", *k68(27), text="Не возделываются.", fmt="0.00")
    for key, label in (("y2025_grain", "Справочно: урожайность зерновых и зернобобовых, 2025 год — факт"),
                       ("y2025_winter", "Справочно: урожайность озимых, 2025 год — факт"),
                       ("y2025_rapeseed", "Справочно: урожайность рапса, 2025 год — факт"),
                       ("y2025_corn", "Справочно: урожайность кукурузы на зерно, 2025 год — факт"),
                       ("y2025_soya", "Справочно: урожайность сои, 2025 год — факт")):
        s.row(key, label, "ц/га", Y2025[key.split("_", 1)[1]], X, None, HIST, fmt="0.00")
    avg = lambda h, y: (lambda J: f"=ROUND(AVERAGE(D{s.rows[h]},D{s.rows[y]}),2)", lambda J: f"=E{s.rows[y]}")
    s.row("avg_grain", "Средняя урожайность зерновых за 2025–2026 гг.; план 2027 года к ней", "ц/га",
          *avg("y2025_grain", "yield_grain"), text="План к средней за два года; средняя за три года не рассчитана — данных 2024 года нет.",
          fmt="0.00")
    s.row("avg_rapeseed", "Средняя урожайность рапса за 2025–2026 гг.; план 2027 года к ней", "ц/га",
          *avg("y2025_rapeseed", "yield_rapeseed"),
          text="2026 год — рекордный (52,9 ц/га); план 40 ц/га — возврат к средней урожайности.", fmt="0.00")
    for key, label, row, text, main in (
            ("gross_grain", "Валовый сбор зерновых и зернобобовых", 6,
             "4 256 → 4 895 т: площадь {area_grain%} × урожайность {yield_grain%}.", True),
            ("gross_winter", "в т. ч. озимых", 7, "4 195 → 4 795 т: площадь +110 га.", False),
            ("gross_wheat", "в т. ч. пшеницы", 10, "2 206 → 1 960 т: площадь −50 га при урожайности 56 ц/га.", False),
            ("gross_triticale", "в т. ч. тритикале", 9, "1 989 → 2 610 т: площадь +110 га.", False),
            ("gross_barley", "в т. ч. ячменя", 11, "225 т с 50 га.", False),
            ("gross_spring", "в т. ч. яровых", 12, "61 → 100 т: площадь 100 → 50 га, урожайность 20 ц/га.", False),
            ("gross_lupin", "в том числе люпина", 18, "61 → 100 т: вся площадь яровых.", False),
            ("gross_corn", "Валовый сбор кукурузы на зерно", 19, "3 700 → 4 750 т: площадь {area_corn%} × урожайность {yield_corn%}.", True),
            ("gross_soya", "Валовый сбор сои", 21, "48 → 375 т: площадь {area_soya%} × урожайность {yield_soya%}.", True),
            ("gross_rapeseed", "Валовый сбор рапса озимого", 22,
             "2 117 → 1 600 т: урожайность {yield_rapeseed%} при той же площади.", True),
            ("gross_tech", "Валовый сбор технических культур (соя, рапс)", 20, "2 165 → 1 940 т.", False)):
        s.row(key, label, "т", *r4_gross(row), text=text, fmt=INT, sub=not main)
    s.row("gross_all", "Намолочено зерновых и кукурузы на зерно (бункерный вес)", "т", *k68(30),
          text="7 956 → 9 645 т: зерно 4 895 + кукуруза 4 750.", fmt=INT, bold=True)
    # gross output by product (ВП2026): the amount = the quantity of the programme x the comparable price x the index of the
    # industry; the indices bring the industries to the gross output of the form — the growth cells of that sheet
    s.name("vp_idx_liv", ASM, f"C{a.row['vp_idx_liv']}")
    s.name("vp_idx_crop", ASM, f"C{a.row['vp_idx_crop']}")
    s.text("Валовая продукция 2027 года по видам продукции = количество × сопоставимая цена × индекс отрасли (животноводство — "
           "{vp_idx_liv:0.000}, растениеводство — {vp_idx_crop:0.000}); индексы доводят продукцию отраслей до формы сх "
           "(103 % к оценке 2026 года). Оценка 2026 года — по ожидаемой валовой продукции филиала.", "note")
    IDX = " × сопоставимая цена × индекс отрасли."
    for key, label, row, text, fmt in (
            ("vpw_milk", "Валовая продукция животноводства: молоко", 9, "Количество {milk_total%}" + IDX, NUM),
            ("vpw_grow", "продукция выращивания КРС", 10, "Количество {grow%}" + IDX, NUM),
            ("vpw_wheat", "Валовая продукция растениеводства: пшеница", 15, "Количество {area_wheat%} (площадь) × {yield_wheat%}" + IDX, NUM),
            ("vpw_triticale", "тритикале", 16, "Количество {area_triticale%} (площадь) × {yield_triticale%}" + IDX, NUM),
            ("vpw_barley", "ячмень", 17, "Новая культура: 50 га по 45 ц/га" + IDX, NUM),
            ("vpw_soya", "соя", 19, "Количество {area_soya%} (площадь) × {yield_soya%}" + IDX, NUM),
            ("vpw_corn", "кукуруза на зерно", 20, "Количество {area_corn%} (площадь) × {yield_corn%}" + IDX, NUM),
            ("vpw_grass", "зелёная масса многолетних трав", 23,
             "Площадь {area_grasses%} × урожайность {yield_grasses%} (сено, сенаж, зелёный корм — по расчёту потребности в кормах)" + IDX, NUM),
            ("vpw_grass_annual", "зелёная масса однолетних (пожнивных) трав", 24,
             "Промежуточные посевы: 100 га в 2026 году → 0 га в 2027 году (СТРУКТУРА ПЛОЩАДЕЙ)." + IDX, NUM),
            ("vpw_hay", "сено", 25, "Заготовка сена {hay%}: укос многолетних трав по расчёту потребности в кормах" + IDX, NUM),
            ("vpw_corn_silage", "кукуруза на силос (зелёная масса)", 26,
             "Площадь {area_corn_silage%} × урожайность зелёной массы {yield_corn_silage%}" + IDX, NUM),
            ("vpw_rapeseed", "рапс", 30, "Урожайность {yield_rapeseed%} при той же площади" + IDX, NUM),
            ("vpw_straw", "солома", 31, "Побочная продукция зерновых: валовой сбор {gross_grain%}" + IDX, NUM),
            ("vpw_grass_seeds", "семена многолетних трав", 33,
             "Семена собственной выработки под залужение — по технологической карте (МТЗ 12)" + IDX, NUM),
            ("vpw_flax", "лён", 35, "Лён не возделывается.", NUM),
            ("vpw_wip", "незавершённое производство (сев зерновых)", 36,
             "В оценке — изменение остатка незавершённого производства; в плане остаток на конец года равен начальному." + IDX, NUM),
            ("vpw_wip2", "незавершённое производство (подъём зяби)", 38, "Объём зяби под урожай 2028 года — по технологической карте" + IDX, NUM)):
        s.row(key, label, "тыс. руб.", *two(VP, row, "I", "K"), text=text, fmt=fmt, sub=True)
    s.text("Урожайность зерновых и зернобобовых 50,7 → 54,4 ц/га (форма сх) — по полной площади зерновых (900 га, включая люпин); "
           "по листу РАСТЕНИЕВОДСТВО 4: озимые 56,69 → 56,41 ц/га.", "note")

    # ---- Е. цены
    s.block("prices", "Е. Цены реализации 2027 года к оценке 2026 года (таблицы 10 и 22), без НДС",
            ("оценка 2026 г.", "план 2027 г.", "индекс, %", "", "", ""))
    for key, label, row, model in (("price_wheat", "Пшеница", 8, "T8"), ("price_rye", "Рожь", 9, None),
                                   ("price_triticale", "Тритикале", 10, "T10"), ("price_barley", "Ячмень", 11, None),
                                   ("price_corn", "Кукуруза на зерно", 13, None), ("price_rapeseed", "Рапс", 16, "T15"),
                                   ("price_soya", "Соя", 17, "T13"), ("price_soyoil", "Масло соевое", 18, None)):
        if model:
            s.name(f"model_{key}", REV75, model)
            text = (f"Индексация {{{key}%}} к оценке 2026 года; цена — по таблице 10. В расчёте выручки (7.5) — "
                    f"{{model_{key}}} руб/т без НДС.")
        else:
            text = "Индексация к оценке 2026 года; цена — по таблице 10; в расчёте выручки не используется."
        s.row(key, label, "руб/кг", *two(P10, row, "E", "F"), text=text, fmt="0.00")
    s.row("price_cattle", "Крупный рогатый скот (таблица 22)", "руб/кг", *two(S21, 19),
          text="Индексация {price_cattle%} к оценке 2026 года; в расчёте выручки — цена за тонну {price_meat@0:0.0} → {price_meat:0.0} руб. "
               "({price_meat%}); расхождение с таблицей 22 — к уточнению.", fmt="0.00")
    s.row("price_milk22", "Молоко (таблица 22)", "руб/кг", *two(S21, 21),
          text="Индексация {price_milk22%} к оценке 2026 года; в расчёте выручки — {price_milk@0:0.0} → {price_milk:0.0} руб/т зачётного веса "
               "({price_milk%}).", fmt="0.00")
    s.text("Цены приняты по таблицам 10 и 22 без дополнительной индексации; индексация — от +0,8 % "
           "(масло соевое) до +6,7 % (тритикале), молоко и КРС — по регулируемым закупочным ценам. Прогноз инфляции на 2027 год в "
           "исходных данных не задан: условие «не выше инфляции» выполняется при прогнозе не ниже 6,7 %.", "note")

    # ---- Ж. себестоимость и прибыль
    s.block("cost", "Ж. Себестоимость и прибыль: отрасли, продукты, элементы затрат")
    s.row("crops_cost", "Себестоимость продукции растениеводства", "тыс. руб.", *k77(37),
          text="{crops_costΔ} ({crops_cost%}): себестоимость 2027 года — полные затраты технологических карт на расширенных площадях "
               "(озимые +110 га, кукуруза на зерно +100 га, соя +130 га); оценка 2026 года ({crops_cost@0}) по технологическим картам "
               "не раскрыта — сопоставимость ограничена.")
    s.row("liv_cost", "Себестоимость продукции животноводства", "тыс. руб.", *k77(38),
          text="{liv_costΔ} ({liv_cost%}): молоко {milk_costΔ} (объём {milk_sold%} при затратах на 1 т {milk_ucost%}), мясо КРС "
               "{meat_costΔ} (объём {meat_sold%} при затратах на 1 т {meat_ucost%}).")
    s.row("other_cost", "Себестоимость прочей продукции и услуг", "тыс. руб.", *k77(39),
          text="Прочая продукция, работы и услуги.")
    s.row("cost", "Себестоимость реализованной продукции — всего", "тыс. руб.", *k77(35), bold=True,
          text="Итог {cost%}: животноводство {liv_cost%}, растениеводство {crops_cost%}.")
    s.row("milk_cost", "Себестоимость молока", "тыс. руб.", *cells(COST74, "F18", "I18"),
          text="Объём продаж {milk_sold%} × затраты на 1 т {milk_ucost%}.")
    s.row("meat_cost", "Себестоимость мяса КРС", "тыс. руб.", *cells(COST74, "F19", "I19"),
          text="Объём продаж {meat_sold%} × затраты на 1 т {meat_ucost%}.")
    s.row("milk_ucost", "Себестоимость 1 т молока", "руб.", *cells(COST74, "E18", "H18"),
          text="Оплата труда {labor%} и материальные затраты {mat%} при удое {milk_yield%}: затраты на 1 т растут быстрее цены "
               "({milk_ucost%} против {milk_price_phys%}) — маржа 1 т снижается с {milk_margin@0} до {milk_margin} руб., прибыль растёт "
               "за счёт объёма.")
    s.row("milk_price_phys", "Цена 1 т молока физического веса без НДС", "руб.",
          lambda J: f"=ROUND({ref(REV75, 'F19')}/1.1/{ref(COST74, 'D18')}*1000,2)",
          lambda J: f"=ROUND({ref(REV75, 'U19')}/1.1/{ref(COST74, 'G18')}*1000,2)", text="Выручка молока без НДС / физический вес.")
    s.row("milk_margin", "Прибыль от 1 т молока", "руб.", lambda J: f"=ROUND(D{s.rows['milk_price_phys']}-D{s.rows['milk_ucost']},2)",
          lambda J: f"=ROUND(E{s.rows['milk_price_phys']}-E{s.rows['milk_ucost']},2)", text="Разность цены и себестоимости 1 т.")
    s.row("meat_ucost", "Себестоимость 1 т мяса КРС", "руб.", *cells(COST74, "E19", "H19"),
          text="{meat_ucost@0} → {meat_ucost} руб/т ({meat_ucost%}): в оценке 2026 года отрасль убыточна; при привесе {gain_total%} "
               "(рационы по ПРИВЕС 18, снижение потерь кормов — траншеи ТФ «Поня») затраты на 1 т ниже, убыток КРС сокращается с "
               "{meat_profit@0} до {meat_profit} тыс. руб. Мероприятия: откормочные площадки и здание молодняка ТФ «Забродье», "
               "ремонтно-механические мастерские (снижение затрат на ТО и ремонт, сокращение простоев), цена таблицы 22 {price_cattle%} "
               "к оценке 2026 года.")
    s.row("gain_ucost", "Справочно: затраты на 1 т привеса по форме 25 (2027)", "руб.", X, f"={ref(C25, 'X12')}", None,
          text="Сопоставимая цена 2025 года — 3 406 руб/т: отрасль остаётся убыточной, план исходит из последовательного снижения убытка.")
    s.row("milk_profit", "Прибыль от молока", "тыс. руб.", lambda J: f"=ROUND({ref(REV75, 'F19')}/1.1-{ref(COST74, 'F18')},1)",
          lambda J: f"=ROUND({ref(REV75, 'U19')}/1.1-{ref(COST74, 'I18')},1)",
          text="Объём {milk_sold%} при марже 1 т {milk_margin@0} → {milk_margin} руб.")
    s.row("meat_profit", "Убыток от мяса КРС", "тыс. руб.", lambda J: f"=ROUND({ref(REV75, 'F20')}/1.1-{ref(COST74, 'F19')},1)",
          lambda J: f"=ROUND({ref(REV75, 'U20')}/1.1-{ref(COST74, 'I19')},1)",
          text="Снижение убытка на {meat_profitΔ:#,##0.0} тыс. руб. — мероприятия в строке себестоимости 1 т.")
    s.row("crops_profit", "Прибыль от продукции растениеводства", "тыс. руб.", *k77(48),
          text="{crops_profitΔ}: рапс (валовой сбор 2 117 → 1 600 т) при полных затратах расширенных площадей.")
    s.row("liv_profit", "Прибыль (убыток) от продукции животноводства", "тыс. руб.", *k77(49),
          text="{liv_profit@0} → {liv_profit}; молоко {milk_profitΔ}, мясо КРС {meat_profitΔ}.")
    s.row("other_profit", "Прибыль от прочей продукции и услуг", "тыс. руб.", *k77(50), text="Прочая продукция, работы и услуги.")
    s.row("cost_mat", "в себестоимости: материальные и прочие затраты", "тыс. руб.", *db("mz_s"),
          text="Доля по структуре затрат ТАБЛИЦА 13; медленнее выручки ({revenue%}).")
    s.row("cost_labor", "в себестоимости: расходы на оплату труда", "тыс. руб.", *db("labor_s"),
          text="Как оплата труда в затратах на производство: {labor%}.")
    s.row("cost_soc", "в себестоимости: отчисления на социальные нужды", "тыс. руб.", *db("soc_s"), text="34 % от строки выше.")
    s.row("cost_depr", "в себестоимости: амортизация", "тыс. руб.", *db("depr_s"), text="На уровне 2026 года ({cost_depr%}).")
    s.row("cost_all", "Затраты на производство", "тыс. руб.", *k13(79),
          text="{cost_all%}: оплата труда {labor%}, отчисления {contrib%}, материальные затраты {mat%}, амортизация {depr%}, прочие "
               "{other_el%} (форма 51). Растут быстрее себестоимости реализации ({cost%}) за счёт оплаты труда.")
    s.row("mat", "Материальные затраты", "тыс. руб.", *k13(84),
          text="{mat%}: корма (покупные и собственной выработки), удобрения и средства защиты на расширенные площади, ГСМ; медленнее "
               "выручки ({revenue%}).")
    s.row("mat_net", "Материальные затраты за минусом платежей за природные ресурсы", "тыс. руб.", *k13(61), text="Строка ТАБЛИЦА 13.")
    s.row("mat_rest", "в т. ч. не раскрытые технологическими картами", "тыс. руб.", *k51("rest"),
          text="Разность материальных затрат ТАБЛИЦА 13 и суммы технологических карт (МТЗ 12, МТЗ 24); оценка 2026 года по видам отсутствует.")
    s.row("mat_feeds", "в т. ч. корма покупные", "тыс. руб.", *k51("feeds"), text="По доле покупных кормов листа «корма».")
    s.row("own_feed", "Справочно: корма собственной выработки (их материальные затраты)", "тыс. руб.", *k51("own_feed"),
          text="МТЗ 24; в итоге не повторяются.")
    if mz:  # the material costs by article in the context of months (the example of the branch): the annual amounts
        art = mz["articles"]
        s.name("mz_k", CALCMZ, f"AB{mz['rest']}")  # the coefficient that brings the articles to the total of ТАБЛИЦА 13
        base = ("Январь–октябрь 2026 г. — по данным учёта, ноябрь–декабрь — в долях I квартала; план 2027 г. — оценка × индекс "
                "статьи × коэффициент приведения к итогу ТАБЛИЦА 13 ({mz_k:0.000}); по месяцам — структура 2026 г.")
        for key, label, driver in (
                ("mz_feeds", "в т. ч. корма", "Индекс — валовая продукция животноводства {vp_liv%}; статья ведётся от учёта: "
                                                "себестоимость кормов технологическими картами не воспроизводится."),
                ("mz_fuel", "в т. ч. ГСМ", "План — валовая продукция растениеводства {vp_crops%}."),
                ("mz_gas", "в т. ч. газ", "На уровне 2026 г."),
                ("mz_protection", "в т. ч. средства защиты растений", "План — валовая продукция растениеводства {vp_crops%}."),
                ("mz_fertilizers", "в т. ч. удобрения", "План — валовая продукция растениеводства {vp_crops%}."),
                ("mz_electricity", "в т. ч. электроэнергия", "План — расходы на электроэнергию и газ денежного бюджета ({energy%}): "
                                                        "расход 2027 года — оценка филиала."),
                ("mz_materials", "в т. ч. материалы", "На уровне 2026 г."),
                ("mz_ai", "в т. ч. искусственное осеменение", "На уровне 2026 г. (поголовье коров без изменения)."),
                ("mz_services", "в т. ч. работы сторонних организаций", "План — работы и услуги сторонних организаций денежного бюджета ({services%})."),
                ("mz_spares", "в т. ч. запасные части", "План — затраты на ремонт и техническое обслуживание, форма 49 ({repair%})."),
                ("mz_workwear", "в т. ч. износ спецодежды", "Численность работников {hc%}."),
                ("mz_milk_hazard", "в т. ч. молоко за вредность", "Численность работников {hc%}."),
                ("mz_bedding", "в т. ч. подстилка", "Поголовье скота {herd%}."),
                ("mz_seeds", "в т. ч. семена", "План — валовая продукция растениеводства {vp_crops%}.")):
            s.row(key, label, "тыс. руб.", *cells(CALCMZ, f"Y{art[key]}", f"AC{art[key]}"), sub=True, fmt=INT, text=base + " " + driver)
    s.row("labor", "Затраты на оплату труда", "тыс. руб.", *k13(81), text="{labor%} = численность {hc%} × средняя заработная плата {wage%}.")
    s.row("contrib", "Отчисления на социальные нужды", "тыс. руб.", *k13(82), text="Отчисления в ФСЗН (34 %) — пропорционально оплате труда.")
    s.row("depr", "Амортизация", "тыс. руб.", *k13(80),
          text="План {depr} тыс. руб.; прирост {deprΔ} — амортизация объектов, вводимых в 2027 году.")
    s.row("other_el", "Прочие затраты", "тыс. руб.", *k13(83), text="{other_el@0} → {other_el} тыс. руб.")
    if mz:
        el = mz["elements"]
        s.row("mz_depr", "в т. ч. амортизация по данным учёта", "тыс. руб.", *cells(CALCMZ, f"Y{el['mz_depr']}", f"AC{el['mz_depr']}"), sub=True, fmt=INT,
              text="Фактическая амортизация января–октября 2026 г. ({mz_depr@0} тыс. руб.) выше оценки ТАБЛИЦА 13 ({depr@0} тыс. руб. "
                   "— план 2026 г.); ноябрь–декабрь — на уровне октября. План 2027 г. ({depr} тыс. руб.) ниже фактического "
                   "уровня: к уточнению.")
        for key, label in (("mz_insurance", "в т. ч. страховые взносы"),
                           ("mz_other_services", "в т. ч. услуги других субъектов хозяйствования"),
                           ("mz_travel", "в т. ч. суточные и подъемные"), ("mz_other", "в т. ч. другие затраты")):
            s.row(key, label, "тыс. руб.", *cells(CALCMZ, f"Y{el[key]}", f"AC{el[key]}"), sub=True, fmt=INT,
                  text="Доля в прочих затратах (счёт 26) — по структуре января–октября 2026 г.")
    s.row("var", "Условно-переменные издержки", "тыс. руб.", *k51("var"), text="Материальные и прочие затраты: {var%}.")
    s.row("fixed", "Условно-постоянные издержки", "тыс. руб.", *k51("fixed"),
          text="Оплата труда, отчисления, амортизация: {fixed%} — рост средней заработной платы {wage%} при приросте численности {hc%}.")
    s.row("mat_intensity", "Материалоёмкость (материальные затраты на 1 руб. выручки без налогов)", "коп.", *cells(F51, "D32", "E32"),
          text="Материальные затраты растут медленнее выручки.", fmt="0.0000")
    s.row("cost_per_ruble", "Затраты на 1 рубль выручки без налогов", "коп.", *cells(F51, "D33", "E33"),
          text="Затраты на производство {cost_all%} при выручке без налогов {revenue_net%}.", fmt="0.00")
    s.row("repair", "Затраты на ремонт и техническое обслуживание — всего", "тыс. руб.", *k49("total"),
          text="{repair@0} → {repair} тыс. руб. ({repair%}) по плану закупок запасных частей, ремонтных материалов и услуг (форма 49).")
    s.row("repair_liv", "в т. ч. машины и оборудование для животноводства", "тыс. руб.", *k49("livestock"), sub=True,
          text="План закупок зоотехнической службы.")
    s.row("repair_eng", "в т. ч. тракторы, сельхозмашины, прочее оборудование", "тыс. руб.", *k49("engineering"), sub=True,
          text="План закупок инженерной службы; запчастей к тракторам в плане закупок нет.")
    s.row("profit_current", "Прибыль от текущей деятельности", "тыс. руб.", *two(P54, 12),
          text="Прибыль от реализации {profitΔ}, дотации и надбавки {subsidyΔ} при росте расходов по смете на {smetaΔ:#,##0.0} тыс. руб.")
    s.row("smeta", "Расходы по смете потребления (счёт 26)", "тыс. руб.", *two(P54, 13),
          text="{smeta@0} → {smeta} тыс. руб. по бюджету 2027 года (К_ДОПУЩЕНИЯ 2027).")
    s.row("smeta_cost", "в т. ч. расходы по организации и управлению в себестоимости", "тыс. руб.", *two(P54, 10), sub=True,
          text="Расходы по организации и управлению в себестоимости (7.7); в оценке 2026 года ({smeta_cost@0} при смете {smeta@0}) часть "
               "превышает целое — к уточнению.")
    s.row("subsidy", "Доходы от государственных дотаций и надбавок", "тыс. руб.", *two(P54, 14),
          text="{subsidy%} ({subsidy@0} → {subsidy}): господдержка принята на уровне, обеспечивающем целевую чистую прибыль {net} тыс. руб. "
               "(контрольная цифра формы сх); по кварталам чистая прибыль следует прибыли от реализации плана (таблица 7.7).")
    s.row("inv_result", "Прибыль (убыток) от инвестиционной деятельности", "тыс. руб.", *two(P54, 15),
          text="Лизинговые платежи {lease} против субсидии на возмещение лизинга {lease_sub}, доходов от продажи ОС {inv_inc} и расходов "
               "{inv_exp}: {inv_result@0} → {inv_result}.")
    s.row("inv_exp", "Инвестиционные расходы (выбытие ОС, падеж)", "тыс. руб.", *two(P54, 16), text="{inv_exp@0} → {inv_exp} тыс. руб.")
    s.row("inv_inc", "Инвестиционные доходы (продажа ОС)", "тыс. руб.", *two(P54, 17), text="{inv_inc@0} → {inv_inc} тыс. руб.")
    s.row("inv_other", "Инвестиционные доходы прочие", "тыс. руб.", *k13(70), text="Отсутствуют.")
    s.row("lease_sub", "Субсидия на возмещение лизинговых платежей", "тыс. руб.", *two(P54, 18), text="На уровне 2026 года.")
    s.row("lease", "Лизинговые платежи", "тыс. руб.", *two(P54, 19), text="На уровне 2026 года (договоры лизинга).")
    s.row("interest", "Расходы на проценты по кредитам", "тыс. руб.", *two(P54, 20), text="{interest@0} → {interest} тыс. руб.")
    s.row("profit_fin_inv", "Прибыль (убыток) от финансовой и инвестиционной деятельности", "тыс. руб.", *k13(75),
          text="Определяется лизингом: платежи {lease} против субсидии {lease_sub}.")
    s.row(None, "Чистая прибыль (по ПРИБЫЛИ 54)", "тыс. руб.", *two(P54, 25),
          text="{netΔ}: от текущей деятельности {profit_currentΔ}, от инвестиционной и финансовой — {profit_fin_invΔ}.")
    s.row("net_income", "Чистый доход (чистая прибыль + амортизация)", "тыс. руб.", *two(P54, 28),
          text="Источник инвестиций за счёт собственных средств.")
    s.row("ros", "Рентабельность реализованной продукции", "%", *two(P54, 30), DIFF, text="{ros@0} → {ros} % ({rosΔ} п.п.).")
    s.row("output", "Объём производства продукции (работ, услуг) в текущих ценах за вычетом налогов", "тыс. руб.", *k13(54),
          text="Материальные затраты плюс добавленная стоимость (структура ТАБЛИЦА 13): {mat_net%} и {va%}.")
    s.row("vp_cur", "Валовая продукция в действующих ценах", "тыс. руб.", *k13(45), text="{vp_cur%}: объёмные факторы производства.")
    s.row("vp_comp", "Валовая продукция в сопоставимых ценах", "тыс. руб.", *two(VP, 40, "I", "K"), bold=True,
          text="{vp_comp%}: животноводство {vp_liv%} (молоко {vpw_milk%}, продукция выращивания {vpw_grow%}), растениеводство "
               "{vp_crops%} — темпы отраслей соответствуют форме сх.")
    s.row("vp_liv", "в т. ч. животноводство", "тыс. руб.", *two(VP, 13, "I", "K"), sub=True,
          text="Молоко {vpw_milk%}, продукция выращивания {vpw_grow%}.")
    s.row("vp_crops", "в т. ч. растениеводство", "тыс. руб.", *two(VP, 39, "I", "K"), sub=True,
          text="Соя (48 → 340 т: площадь 20 → 150 га), зерновые и зернобобовые (в оценке — строка «зерно», 4 257 т; в плане — по культурам, "
               "4 425 т после доработки), кукуруза на зерно (2 499 → 4 170 т); рапс 2 117 → 1 440 т.")
    s.row("va", "Добавленная стоимость", "тыс. руб.", *k13(63),
          text="{va%} = оплата труда + отчисления + амортизация + прибыль ({labor%}, {depr%}, {profit%}).")
    s.row("help", "Финансовая помощь присоединённой сельскохозяйственной организации", "тыс. руб.", *k13(107),
          text="Объём средств, выделенных РУПами, — по форме сх: {help@0} → {help} тыс. руб.")
    s.row("receivables", "Дебиторская задолженность на конец года", "тыс. руб.", *k68(54),
          text="Норматив оборотных средств: {receivables@0} → {receivables}.")
    s.row("payables", "Кредиторская задолженность на конец года", "тыс. руб.", *k68(55), text="Норматив: {payables@0} → {payables}.")

    # ---- З. инвестиции
    s.block("invest", "З. Инвестиции в основной капитал")
    s.row("invest", "Инвестиции в основной капитал, с НДС", "тыс. руб.", *k68(61), bold=True,
          text="12 412 тыс. руб. с НДС = собственные источники {invest_own} + прочие источники {invest_other} (план инвестиций): "
               "строительство и реконструкция производственных объектов (административное здание, ремонтно-механические мастерские, здание "
               "для содержания молодняка ТФ «Забродье») — 10 512, реконструкция здания клуба и проектирование — 1 400, прицеп-скотовоз "
               "ТПС-6-01 — 500. Оценка 2026 года: в 6.8 — {invest@0}, в форме 53 — {invest_fs@0}.")
    s.row("invest_fs", "Инвестиции по форме 53 (амортизация)", "тыс. руб.", *k53(17),
          text="Оценка 2026 года — 11 670 тыс. руб.; расхождение с графой 6.8 (7 524) — к уточнению.")
    s.row("invest_own", "в т. ч. собственные источники (амортизация)", "тыс. руб.", *k53(18), sub=True,
          text="Амортизация 3 800 тыс. руб. — источник собственных средств.")
    s.row("invest_other", "в т. ч. прочие источники (средства УП «МИНГАЗ»)", "тыс. руб.", *k53(19), sub=True,
          text="Финансовая помощь УП «МИНГАЗ» {mingaz} тыс. руб. и прицеп-скотовоз 500 тыс. руб.")
    s.row("mingaz", "Финансовая помощь УП «МИНГАЗ» в источниках инвестиций", "тыс. руб.", *cash("mingaz"),
          text="Прочие источники плана инвестиций за вычетом прицепа-скотовоза: {mingaz@0} → {mingaz} тыс. руб.")
    s.text("Эффекты инвестиционных проектов: сенажные траншеи ТФ «Поня» (1 000 тыс. руб., выход 01.2027) — снижение потерь кормов, рост удоя; "
           "здание для содержания молодняка ТФ «Забродье» (3 500 тыс. руб., выход 07.2028) — рост поголовья с 3 800 до 4 150 гол. к 2030 году "
           "и валового привеса; ремонтно-механические мастерские (7 012 тыс. руб., 01.2028) — снижение затрат на ТО и ремонт, сокращение "
           "простоев; реконструкция здания клуба (2 200 тыс. руб., 07.2027) — закрепление кадров; административное здание (15 000 тыс. руб., "
           "01.2028) — снижение управленческих затрат.")

    # ---- И. труд
    s.block("labour", "И. Труд: численность, фонд оплаты труда, соотношение темпов")
    s.row("hc_total", "Среднесписочная численность (включая наёмный персонал)", "чел.", *k37(7),
          text=f"Раздел А: {{hc%}} к оценке 2026 года; к форме от 08.12.2026 ({fmt_ru(HC_FORM_2027, INT)} чел.) — на "
               f"{fmt_ru(HC_CUT, INT)} чел. меньше.")
    s.row("workers", "из персонала основной деятельности: рабочие", "чел.", *k37(9), sub=True,
          text="Пропорционально численности ({hc%}): приём на сезонные полевые работы с апреля и под инвестпроекты — откормочные "
               "площадки и здание молодняка ТФ «Забродье» (выход на мощность 07.2028).")
    s.row("specialists", "служащие", "чел.", *k37(10), sub=True, text="Пропорционально численности ({hc%}).")
    s.row("managers", "из них: руководители", "чел.", *k37(11), sub=True, indent=2, text="Без изменения.")
    s.row("clerks", "специалисты", "чел.", *k37(12), sub=True, indent=2,
          text="Численность служащих растёт вместе с общей ({hc%}) при неизменном числе руководителей — специалисты {clerks%}.")
    s.row("aup", "Справочно: АУП", "чел.", *k37(14),
          text="{aup@0:0} → {aup:0} чел.; доля в численности {aup_share@0} → {aup_share} % — без изменения.")
    s.row("aup_share", "доля АУП в среднесписочной численности", "%", *k37(15), DIFF, text="{aup_shareΔ} п.п.")
    s.row("fund_all", "Фонд оплаты труда — всего (списочный состав и договорники)", "тыс. руб.", *k37(24), bold=True,
          text="Списочный состав {fund%} и договорники {contract%}: за счёт численности {fund@H}, за счёт средней заработной платы {fund@I}.")
    s.row("fund", "в т. ч. фонд оплаты труда списочного состава", "тыс. руб.", *k37(25),
          text="Численность {hc%} × заработная плата {wage%}: за счёт численности {fund@H}, за счёт средней заработной платы {fund@I}.",
          extras=[lambda J: f"=E{J}-D{J}",
                  lambda J: f"=ROUND(($E${s.rows['hc']}-$D${s.rows['hc']})*$D${s.rows['wage']}*12/1000,1)",
                  lambda J: f"=ROUND($E${s.rows['hc']}*($E${s.rows['wage']}-$D${s.rows['wage']})*12/1000,1)"])
    s.row("contract", "в т. ч. договорники и внешние совместители", "тыс. руб.", *k37(26), sub=True,
          text="{contract%} ({contract@0} → {contract}).")
    s.row("fund_soc", "Фонд оплаты труда с отчислениями на социальные нужды", "тыс. руб.",
          *cells(ZP, f"C{forms['zp']['full']}", f"X{forms['zp']['full']}"), text="Оплата труда + отчисления в ФСЗН.")
    s.row("tariff", "Справочно: ставка первого разряда", "руб.", *k37(30), text="Без изменения.")
    s.row("vp_comp_emp", "Валовая продукция в сопоставимых ценах на 1 работника", "тыс. руб./чел.", *k68(42),
          text="Валовая продукция {vp_comp%} (контрольная цифра формы сх) при численности {hc%} → {vp_comp_emp%}: прирост "
               "численности — сезонные полевые работы и инвестпроекты с отложенным эффектом (07.2028).")
    below, above = "Ниже", "Выше"  # the wording follows the coefficient: the live figures of the text prove it
    if HC_CUT > 0:  # the headcount is below the form of 08.12.2026: the revenue per a worker is kept above the level of 2026
        k_rev_text = (f"{below if K_REV < 1 else above} 1: {{rev_emp%}} выручки на 1 работающего против {{wage%}} заработной платы — "
                      f"контрольной цифры формы сх. Численность пересмотрена 13.12.2026 ({fmt_ru(HC_FORM_2027, INT)} → {{hc:#,##0}} чел.): "
                      "выручка на 1 работающего выше оценки 2026 года ({rev_emp#} %); дальнейший рост — от объектов, выходящих на "
                      "мощность в 2028 году.")
    else:
        k_rev_text = f"{below if K_REV < 1 else above} 1: {{rev_emp%}} выручки на 1 работающего против {{wage%}} заработной платы."
    s.row("k_rev", "Коэффициент соотношения темпов роста выручки на 1 работающего и заработной платы", "доли", X,
          f"={ref(ZP, f'E{forms['zp']['k_rev']}')}", None, fmt="0.000", text=k_rev_text)
    s.row("k_va", "Коэффициент соотношения темпов роста добавленной стоимости на 1 работающего и заработной платы", "доли", X,
          f"={ref(ZP, f'E{forms['zp']['k_va']}')}", None, fmt="0.000",
          text=f"{below if K_VA < 1 else above} 1: {{va_emp%}} добавленной стоимости на 1 работающего против {{wage%}} "
               "заработной платы.")
    s.row("share", "Удельный вес фонда оплаты труда с отчислениями в выручке", "%",
          *cells(ZP, f"C{forms['zp']['share']}", f"X{forms['zp']['share']}"), DIFF, text="{share@0} → {share} % ({shareΔ} п.п.).")

    # ---- К. денежный бюджет
    s.block("cash", "К. Денежный бюджет: поступления и платежи")
    s.row("income", "Всего доходы", "тыс. руб.", *cash("income"), bold=True,
          text="Выручка {revenue%}, дотации {subsidy%}, прочие доходы {other_inc%}.")
    s.row("other_inc", "Прочие доходы (продажа основных средств)", "тыс. руб.", *cash("other_inc"),
          text="{other_inc@0} → {other_inc} тыс. руб. по ПРИБЫЛИ 54.")
    s.row("payroll", "Оплата труда с отчислениями на социальные нужды", "тыс. руб.", *cash("payroll"),
          text="Фонд оплаты труда с отчислениями {payroll%}: численность {hc%} × заработная плата {wage%}.")
    s.row("purch", "Закупки товарно-материальных ценностей по плану закупок", "тыс. руб.", *cash("purch"),
          text="План закупок 2027 года к плану 2026 года по службам (2026 — план закупок 2026 года): {purch%}.")
    s.row("p_zoo", "в т. ч. зоотехническая служба", "тыс. руб.", *cash("p_zoo"), text=PURCH, sub=True)
    s.row("p_vet", "в т. ч. ветеринарная служба", "тыс. руб.", *cash("p_vet"), text=PURCH, sub=True)
    s.row("p_agro", "в т. ч. агрономическая служба", "тыс. руб.", *cash("p_agro"), text=PURCH, sub=True)
    s.row("p_eng", "в т. ч. инженерно-техническая служба и прочие подразделения", "тыс. руб.", *cash("p_eng"), text=PURCH, sub=True)
    s.row("p_canteen", "в т. ч. столовая", "тыс. руб.", *cash("p_canteen"), text=PURCH, sub=True)
    s.row("fuel", "Топливо (ГСМ)", "тыс. руб.", *cash("fuel"), text="Технологические карты 2027 года с НДС; база — план 2026 года.")
    s.row("energy", "Электроэнергия и природный газ", "тыс. руб.", *cash("energy"),
          text="Полный учёт по МТЗ 12 и МТЗ 24 с НДС (электроэнергия растениеводства и животноводства, газ); строка бюджета 2026 года "
               "сформирована не полностью — темп к плану 2026 года не показателен.")
    s.row("services", "Работы и услуги сторонних организаций", "тыс. руб.", *cash("services"),
          text="Работы и услуги по МТЗ 12 (растениеводство) и МТЗ 24 (животноводство) с НДС; строка бюджета 2026 года сформирована не полностью.")
    s.row("expense", "Всего расходы", "тыс. руб.", *cash("expense"), bold=True,
          text="Оплата труда {payroll%}, закупки {purch%}; энергия и услуги — по полным затратам технологических карт.")
    s.row("vat", "НДС к уплате (возврату)", "тыс. руб.", *k55("vat"),
          text="2027: вычеты ({vat_credit}) превышают начисленный НДС ({taxes}) — НДС к возмещению; оценка 2026 года не рассчитана.")
    s.row("vat_credit", "НДС к вычету", "тыс. руб.", *k55("credit"), text="1/6 стоимости материалов и основных средств с НДС.")
    s.row("taxes_profit", "Налоги и платежи из прибыли", "тыс. руб.", *k55("profit"), text="Налог на прибыль не начисляется.")
    s.row("taxes_total", "Всего налогов, сборов и платежей", "тыс. руб.", *k55("total"),
          text="НДС начисленный {taxes} + отчисления в ФСЗН {contrib} − НДС к вычету {vat_credit}; оценка 2026 года не рассчитана.")

    # ---- Л. соответствие перспективному плану
    s.block("perspective", "Л. Соответствие показателям формы сх 2026–2030 (лист «ТЭП (2)»; " + FORM_EDITION + ")",
            ("форма сх — 2027 (план)", "бизнес-план — 2027", "отклонение", "", "", ""))
    for key, label, unit, e, fmt in (
            ("revenue", "Выручка от реализации с НДС", "тыс. руб.", f"={ref(P54, 'E6')}", NUM),
            ("rev_net", "Выручка от реализации без НДС", "тыс. руб.", f"={ref(P54, 'E8')}", NUM),
            ("cost", "Себестоимость реализованной продукции", "тыс. руб.", f"={ref(P54, 'E9')}", NUM),
            ("profit", "Прибыль от реализации", "тыс. руб.", f"={ref(P54, 'E11')}", NUM),
            ("profit_crops", "в т. ч. растениеводство", "тыс. руб.", f"={ref(PLAN77, 'C48')}", NUM),
            ("profit_liv", "в т. ч. животноводство", "тыс. руб.", f"={ref(PLAN77, 'C49')}", NUM),
            ("net", "Чистая прибыль", "тыс. руб.", f"={ref(P54, 'E25')}", NUM),
            ("ros", "Рентабельность реализованной продукции", "%", f"={ref(P54, 'E30')}", "0.0"),
            ("hc", "Среднесписочная численность", "чел.", f"={ref(T37, 'E7')}", "0.0"),
            ("rev_emp", "Выручка на 1 работающего", "тыс. руб./чел.", f"={ref(S68, 'E53')}", "0.0"),
            ("va", "Добавленная стоимость", "тыс. руб.", f"={ref(T13, 'E63')}", NUM),
            ("va_emp", "Добавленная стоимость на 1 работающего", "тыс. руб./чел.", f"={ref(S68, 'E60')}", "0.0"),
            ("vp", "Валовая продукция в сопоставимых ценах", "тыс. руб.", f"={ref(VP, 'K40')}", NUM),
            ("vp_crops", "в т. ч. растениеводство", "тыс. руб.", f"={ref(VP, 'K39')}", NUM),
            ("vp_liv", "в т. ч. животноводство", "тыс. руб.", f"={ref(VP, 'K13')}", NUM),
            ("milk_total", "Валовый надой молока", "т", f"={ref(S68, 'E8')}", NUM),
            ("milk_yield", "Удой на 1 фуражную корову", "кг", f"={ref(S68, 'E9')}", NUM),
            ("gain", "Валовый привес КРС", "т", f"={ref(S68, 'E12')}", NUM),
            ("adg", "Среднесуточный привес КРС", "г", f"={ref(S68, 'E13')}", "0"),
            ("milk_sold", "Реализация молока", "т", f"={ref(S68, 'E14')}", NUM),
            ("meat_sold", "Реализация КРС на убой", "т", f"={ref(S68, 'E15')}", NUM),
            ("yield", "Урожайность зерновых (бункерный вес)", "ц/га", f"={ref(S68, 'E26')}", "0.00"),
            ("rapeseed_yield", "Урожайность рапса", "ц/га", f"={ref(R4, 'I22')}", "0.00"),
            ("gross_grain", "Валовый сбор зерновых", "т", f"={ref(R4, 'J6')}", INT),
            ("gross_corn", "Валовый сбор кукурузы на зерно", "т", f"={ref(R4, 'J19')}", INT),
            ("gross_rapeseed", "Валовый сбор рапса", "т", f"={ref(R4, 'J22')}", INT)):
        s.row("tep_" + key, label, unit, TEP[key], e, DELTA, fmt=fmt,
              sub=key in ("profit_crops", "profit_liv", "vp_crops", "vp_liv"))
    s.text("Пояснение. Показатели бизнес-плана 2027 года приведены к форме сх: выручка от реализации — {revenue:#,##0.0} тыс. руб. "
           "(отклонение {tep_revenueΔ:#,##0.0}), себестоимость — {cost:#,##0.0} ({tep_costΔ:#,##0.0}), прибыль от реализации — "
           "{profit:#,##0.0} ({tep_profitΔ:#,##0.0}), чистая "
           "прибыль — {net:#,##0} ({tep_netΔ:#,##0.0}), валовая продукция в сопоставимых ценах — {vp_comp:#,##0.0} ({tep_vpΔ:#,##0.0}), "
           "надой молока {milk_total:#,##0} т ({tep_milk_totalΔ:#,##0.0}), удой {milk_yield:#,##0} кг ({tep_milk_yieldΔ:#,##0.0}), "
           "реализация молока {milk_sold:#,##0} т ({tep_milk_soldΔ:#,##0.0}), среднесписочная численность {hc:#,##0} чел. "
           "({tep_hcΔ:#,##0.0}), выручка на 1 работающего {rev_emp:#,##0.0} тыс. руб. ({tep_rev_empΔ:#,##0.0}). "
           "Расхождение, подлежащее исправлению в форме: прибыль животноводства — по плану реализации "
           "(молоко за вычетом убытка мяса КРС) {liv_profit} против {tep_profit_liv@0} тыс. руб. по форме ({tep_profit_livΔ}).")
    if HC_CUT > 0:
        s.text(f"Изменение к форме от 08.12.2026 (13.12.2026): среднесписочная численность 2027 года — {fmt_ru(HC_FORM_2027, INT)} → "
               f"{fmt_ru(HC_TOTAL_2027, INT)} чел. Выручка на 1 работающего — {fmt_ru(REV_2027 / HC_FORM_2027, NUM)} → "
               f"{fmt_ru(REV_2027 / HC_TOTAL_2027, NUM)} тыс. руб. ({fmt_ru(rev_emp_rate(HC_FORM_2027), '0.0')} → "
               f"{fmt_ru(rev_emp_rate(), '0.0')} % к оценке 2026 года), добавленная стоимость на 1 работающего — "
               f"{fmt_ru(TEP['va'] / HC_FORM_2027, '0.00')} → {fmt_ru(TEP['va_emp'], '0.00')} тыс. руб.; годовые выручка "
               f"({fmt_ru(TEP['revenue'], INT)} тыс. руб.), добавленная стоимость ({fmt_ru(TEP['va'], INT)} тыс. руб.) и заработная "
               "плата — без изменения. Форму просим принять с этим изменением.")

    s.layout()

    # ---- М. реестр темпов: every growth cell of the visible forms -> the justified row
    sources = growth_sources(cash_rows, forms, mz)
    keys, where = [], {}
    for src in sources:
        for row, key in sorted(src["map"].items()):
            if key not in s.rows:
                raise KeyError(f"the growth {src['form']}!{src['col']}{row} maps to an unknown row {key}")
            where.setdefault(key, []).append((src["short"], src["col"], row))
            if key not in keys:
                keys.append(key)
    s.block("registry", "М. Реестр темпов роста показателей 2027 года к 2026 году (каждый темп ≥ 103 % снабжён обоснованием)",
            REGISTRY_COLS)
    items = {it["key"]: it for b in s.blocks for it in b.get("items", []) if it["kind"] == "row" and it["key"]}
    for key in keys:
        r = s.rows[key]
        place = "; ".join(f"{short}: {col}{_ranges([n for sh, c, n in where[key] if (sh, col) == (short, col)])}"
                          for short, col in sorted({(sh, c) for sh, c, _ in where[key]}))
        flag = (lambda J: f'=IF(AND(ISNUMBER(F{J}),F{J}>=103),"+","—")') if items[key]["growth"] == RATE else "—"
        s.row(None, f"=B{r}", f"=C{r}", f"=D{r}", f"=E{r}", f"=F{r}", f"=J{r}", [flag, place, X])
        s.blocks[-1]["raw"][-1]["source"] = r
    s.layout()
    s.render()
    ws = s.ws
    end = sign_block(ws, s.end + 1, roles=("director", "zootechnician", "agronomist", "economist"), line_col="I", label_col="B")
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A3
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.print_area = f"{q(JUST)}!$A$1:$J${end - 1}"
    registry = []
    for key in keys:
        groups = {}
        for short, col, n in where[key]:
            groups.setdefault(short, [col, []])[1].append(n)
        registry.append({"key": key, "row": s.rows[key], "text": items[key]["text"], "rate": items[key]["growth"] == RATE,
                         "cells": {short: f"{col}{_ranges(nums)}" for short, (col, nums) in groups.items()}})
    blocks = [{"key": b["key"], "title": b["title"], "header": b["header"], "cols": list(b["cols"]),
               "items": [{"kind": it["kind"], "row": it["row"], "key": it.get("key"), "text": it.get("text")} for it in b["items"]]}
              for b in s.blocks]
    return {"sheet": JUST, "rows": s.rows, "blocks": blocks, "registry": registry, "sources": sources, "named": s.named}
