"""Tests of scripts/branch_edits.py: the hand edits of the branch are told apart from what Excel changes at saving and are
carried over the rebuilt model.

run: python -I -m unittest discover -s scripts/tests -t .
"""
import sys
import unittest
from copy import copy
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Border, Font, Side

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "scripts"))

import branch_edits as be  # noqa: E402

TMP = ROOT / "work" / "test"
FORM, PLAIN = "Форма с пробелом", "Лист2"
DELIVERED, RETURNED, REBUILT = (TMP / f"branch_{name}.xlsx" for name in ("delivered", "returned", "rebuilt"))


def delivered_book():
    """A workbook as the builder delivers it: a text, a number, a formula, a styled total, a merged title, a print area."""
    wb = Workbook()
    ws, p = wb.active, wb.create_sheet(PLAIN)
    ws.title, p.title = FORM, PLAIN
    ws["A1"], ws["B2"], ws["C3"] = "Главный зоотехник", 172.0, "='Лист2'!A1+3791.0"
    ws["A5"], ws["B5"] = "Итог", "=SUM(B2:B4)"
    ws["A5"].font, ws["B5"].border = Font(bold=True), Border(bottom=Side(style="thin"))
    ws["C2"].border = Border(top=Side(style="thin"))
    ws.merge_cells("A7:C7")
    ws["A7"] = "Заголовок"
    ws.row_dimensions[5].height, ws.row_dimensions[6].height, ws.row_dimensions[6].hidden = 46.0, 12.0, True
    ws.print_area = "A1:C9"
    p["A1"] = 5
    return wb


def returned_book():
    """The same workbook after the branch and Excel: the signature replaced, the figure removed, a title merged by hand, the
    print area widened; Excel re-spelled the formula, re-counted the height and fitted the row without a height of its own."""
    wb = load_workbook(DELIVERED)
    ws = wb[FORM]
    ws["A1"], ws["B2"], ws["C3"] = "Директор филиала", None, "=Лист2!A1+3791"
    ws.merge_cells("B8:C8")
    ws.print_area = "A1:D9"
    ws.row_dimensions[5].height, ws.row_dimensions[4].height = 45.95, 28.5
    ws.freeze_panes = "A3"
    wb.save(RETURNED)
    return wb


def saved(wb, path):
    wb.save(path)
    return load_workbook(path)


class BranchEdits(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        TMP.mkdir(parents=True, exist_ok=True)
        delivered_book().save(DELIVERED)

    def test_the_spelling_of_excel_is_not_an_edit(self):
        self.assertEqual(be.spell("='Лист2'!A1+3791.0"), "=Лист2!A1+3791")
        self.assertEqual(be.spell("=='Выручка 7.5'!V29"), "='Выручка 7.5'!V29")  # the quotes a space makes necessary stay
        self.assertEqual(be.spell("=ROUND(1.05,1)"), "=ROUND(1.05,1)")  # a decimal fraction is kept
        self.assertTrue(be.same_value("='Лист2'!A1+3791.0", "=Лист2!A1+3791"))
        self.assertTrue(be.same_value(172.0, 172))
        self.assertFalse(be.same_value("Главный зоотехник", "Директор филиала"))
        self.assertFalse(be.same_value(172.0, None))
        self.assertTrue(be.same_row((46.0, False), (45.95, False)))  # re-counted by Excel
        self.assertTrue(be.same_row((None, False), (28.5, False)))  # fitted to its text by Excel
        self.assertTrue(be.same_row((12.0, True), (12.0, True)))
        self.assertFalse(be.same_row((12.0, True), (12.0, False)))  # the branch showed the row
        self.assertFalse(be.same_row((12.0, False), (30.0, False)))  # the branch made the row taller

    def test_compare_sees_the_hand_edits_only(self):
        changes = be.compare(load_workbook(DELIVERED), returned_book())
        self.assertEqual(list(changes), [FORM])  # the untouched sheet is left out
        ch = changes[FORM]
        self.assertEqual(sorted(x for x, _, _ in ch["cells"]), ["A1", "B2"])  # C3 is the formula Excel re-spelled: not an edit
        self.assertEqual([new for x, _, new in ch["cells"] if x == "A1"], ["Директор филиала"])
        self.assertEqual((ch["rows"], ch["merge"], ch["unmerge"], ch["print_area"], ch["moved"]),
                         ([], ["B8:C8"], [], "'Форма с пробелом'!$A$1:$D$9", False))

    def test_apply_carries_the_edits_over_the_rebuilt_model(self):
        delivered, returned = load_workbook(DELIVERED), returned_book()
        rebuilt = load_workbook(DELIVERED)
        rebuilt[FORM]["B5"] = "=SUM(B2:B4)+100"  # the new plan: the figure of the model changed
        rebuilt[FORM]["A5"].font = Font(bold=True, italic=True)
        changes = be.compare(delivered, returned)
        self.assertEqual(be.apply(rebuilt, returned, changes), 1)
        ws = rebuilt[FORM]
        self.assertEqual((ws["A1"].value, ws["B2"].value, ws["C3"].value), ("Директор филиала", None, "='Лист2'!A1+3791.0"))
        self.assertEqual([str(m) for m in ws.merged_cells.ranges], ["A7:C7", "B8:C8"])
        self.assertEqual(ws.print_area, "'Форма с пробелом'!$A$1:$D$9")
        self.assertEqual((ws["B5"].value, ws["A5"].font.italic), ("=SUM(B2:B4)+100", True))  # the model is not touched
        self.assertIsNone(ws.freeze_panes)  # the view setting the branch moved is not carried
        self.assertEqual((ws.row_dimensions[5].height, ws.row_dimensions[6].height, ws.row_dimensions[6].hidden), (46.0, 12.0, True))
        again = be.compare(load_workbook(DELIVERED), saved(rebuilt, REBUILT))[FORM]
        again["cells"] = [c for c in again["cells"] if c[0] != "B5"]  # the new figure of the model is not a hand edit
        self.assertEqual({FORM: again}, changes)  # nothing is left to carry

    def test_a_moved_block_takes_its_rows_and_styles(self):
        """The branch deleted the first row: the cells, the styles, the heights and the merges of the rows from the first
        edited one down follow the returned file."""
        delivered, returned = load_workbook(DELIVERED), load_workbook(DELIVERED)
        a, b = delivered[FORM], returned[FORM]
        blank = copy(a["Z99"]._style)
        for r in (1, 2, 3, 4):
            for c in "ABC":
                b[f"{c}{r}"].value, b[f"{c}{r}"]._style = a[f"{c}{r + 1}"].value, copy(a[f"{c}{r + 1}"]._style)
            b.row_dimensions[r].height = a.row_dimensions[r + 1].height
        b["B4"] = "=SUM(B1:B3)"  # Excel re-addresses the formula of the moved row
        for c in "ABC":
            b[f"{c}5"].value, b[f"{c}5"]._style = None, blank
        b.row_dimensions[5].height = None
        b.unmerge_cells("A7:C7")
        b.merge_cells("A6:C6")
        changes = be.compare(delivered, returned)
        ch = changes[FORM]
        self.assertTrue(ch["moved"])
        self.assertEqual((ch["unmerge"], ch["merge"], ch["rows"]), (["A7:C7"], ["A6:C6"], [1, 2, 3, 4, 5]))
        self.assertIn("C1", ch["styled"])  # an empty cell of the moved rows: the border went up with its row
        self.assertNotIn("C1", [x for x, _, _ in ch["cells"]])
        self.assertIn("C2", [x for x, _, _ in ch["cells"]])  # the formula of the former row 3 came to row 2
        rebuilt = load_workbook(DELIVERED)
        rebuilt[FORM]["C4"] = 5  # the model put a new figure in a cell of the moved rows the branch did not edit: it stays
        be.apply(rebuilt, returned, changes)
        ws = rebuilt[FORM]
        self.assertEqual((ws["A1"].value, ws["B1"].value, ws["A4"].value, ws["B4"].value, ws["A5"].value, ws["C4"].value),
                         (None, 172, "Итог", "=SUM(B1:B3)", None, 5))
        self.assertEqual(ws["C2"].value, "='Лист2'!A1+3791.0")
        self.assertTrue(ws["A4"].font.bold)
        self.assertIsNone(ws["B5"].border.bottom.style)  # the border left with its row
        self.assertEqual((ws["C1"].border.top.style, ws["C2"].border.top.style), ("thin", None))  # the border moved up
        self.assertEqual((ws.row_dimensions[4].height, ws.row_dimensions[5].height), (46.0, None))
        self.assertEqual([str(m) for m in ws.merged_cells.ranges], ["A6:C6"])
        again = be.compare(load_workbook(DELIVERED), saved(rebuilt, REBUILT))[FORM]
        again["cells"] = [c for c in again["cells"] if c[0] != "C4"]  # the new figure of the model is not a hand edit
        self.assertEqual({FORM: again}, changes)


if __name__ == "__main__":
    unittest.main()
