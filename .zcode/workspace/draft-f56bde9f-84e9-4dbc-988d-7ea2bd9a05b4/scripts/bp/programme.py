"""The production programme (the yellow sheets) is brought to the plan of 2027 and the estimate of 2026 of the branch form.

By the decision of the user of 2026-12-09 the yellow sheets are recalculated here (before that they were not edited at all).
Only the cells returned by `recalc` change: a test compares every yellow sheet with the source file cell by cell, so the
rest of the approved content stays as it was. The summary forms 6.8 / ТАБЛИЦА 13 read these sheets, so they follow the form.
"""
from openpyxl.styles import Font

from .common import ref
from .sources import AGRO_2026, fact_value, form_value

M19, P18, S20, ZAKL, R4, P16 = ("МОЛОКО 19", "ПРИВЕС 18", "СВОД ПРОИЗВОДСТВО 20", "ЗАГОТОВКА  КОРМОВ КОРМОЕДИНИЦ",
                                "РАСТЕНИЕВОДСТВО 4", "ПОГОЛОВЬЕ 16")
MONTH_ROWS = (8, 9, 10, 12, 13, 14, 17, 18, 19, 22, 23, 24)  # МОЛОКО 19: the months (the other rows are subtotals)


def recalc(wb) -> dict:
    """Recalculates the yellow sheets; returns the edits {sheet: {cell: new content}} for the registry and the test."""
    edits = {}

    # ---- МОЛОКО 19: the gross milk yield of the plan by month = the estimate of 2026 by month brought to the plan of the
    # form (it was the estimate x 1,03). The sales (94 %), the milk for the calves and the yield are the formulas of the
    # sheet: the yield is the gross milk yield less the milk fed to the calves, per a cow — (9 371 − 103,3) / 1 180 = 7 854 kg.
    milk = form_value("milk_total", 2027)
    edits[M19] = {f"K{r}": f"=J{r}*{milk:g}/$J$26" for r in MONTH_ROWS}
    for cell, formula in edits[M19].items():
        wb[M19][cell] = formula

    # ---- ПРИВЕС 18: the average daily gain of the year is the figure of the form (790 g); by the movement of the herd the
    # same gain of 776,9 t gives 782,5 g, so the figure of the form is typed into the year row and its running total
    adg = form_value("adg", 2027)
    edits[P18] = {"X300": adg, "Y298": adg}
    for cell, value in edits[P18].items():
        wb[P18][cell] = value

    # ---- СВОД ПРОИЗВОДСТВО 20: the estimate of 2026 (the yield, the daily gain and the milk are the figures of the form;
    # the agricultural land of 2026 is 4 434 ha as in the form) and the products of the estimate
    ws = wb[S20]
    edits[S20] = {
        "C7": form_value("adg", 2026), "C8": form_value("adg", 2026),
        "D21": fact_value("grow"), "D22": form_value("milk_total", 2026),
        "C13": f"=ROUND({ref(P16, 'C7')}/{AGRO_2026}*100,0)", "C14": f"={ref(P16, 'K7')}/{AGRO_2026 / 100:g}",
    }
    for cell, value in edits[S20].items():
        ws[cell] = value

    # ---- ЗАГОТОВКА КОРМОВ КОРМОЕДИНИЦ: the grass feeds are the figure of the form; the volumes of the sheet give 9 177,
    # so the line is typed and the note under the table says so
    ws = wb[ZAKL]
    feeds = form_value("feed_total", 2027)
    hay, haylage, silage = (wb[R4][c].value for c in ("J64", "J66", "J67"))  # the harvest of the plan: typed tonnes
    typed = round(hay * ws["C4"].value + haylage * ws["C6"].value + silage * ws["C7"].value)  # tonnes x the nutritive value
    feeds_ru = f"{feeds:,.0f}".replace(",", " ")  # a space as the thousands separator
    typed_ru = f"{typed:,.0f}".replace(",", " ")
    edits[ZAKL] = {"D10": feeds,
                   "A14": "Строка «Заготовлено травяных кормов» — по форме сх (лист «ТЭП (2)»): "
                          f"{feeds_ru} т к. е.; сумма строк выше (сено, зерносенаж, сенаж, силос) — {typed_ru} т к. е."}
    for cell, value in edits[ZAKL].items():
        ws[cell] = value
    ws["A14"].font = Font(name="Times New Roman", size=9, italic=True)

    # ---- РАСТЕНИЕВОДСТВО 4: the area under corn for silage in the estimate of 2026 is 725 ha (the form; it was 775);
    # the harvest of the green mass keeps the yield of the estimate (292,9 ц/ha)
    ws = wb[R4]
    area = form_value("corn_silage", 2026)
    yield_2026 = ws["E38"].value * 10 / ws["C38"].value  # typed values of the source: 22 700 t from 775 ha
    edits[R4] = {"C38": area, "E38": round(area * yield_2026 / 10), "C67": area}
    for cell, value in edits[R4].items():
        ws[cell] = value
    return edits
