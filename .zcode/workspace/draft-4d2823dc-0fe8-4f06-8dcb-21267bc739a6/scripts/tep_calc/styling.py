"""Styles of the sheet that is added to the customer's workbook: copied from the cells of his own sheets.

`copy_style` is that of the spreadsheet skill (templates/base.py) when the skill is installed; the same five lines are
repeated here so that the builders work without the skill as well.
"""
from __future__ import annotations

import sys
from copy import copy
from pathlib import Path

SKILL_TEMPLATES = Path.home() / ".zcode/cli/plugins/cache/zcode-plugins-official/spreadsheets/0.2.10/skills/xlsx/templates"


def _skill_base():
    if str(SKILL_TEMPLATES) not in sys.path:
        sys.path.insert(0, str(SKILL_TEMPLATES))
    try:
        import base  # noqa: PLC0415
    except ImportError:
        return None
    return base


def copy_style(source_cell, target_cell) -> None:
    """Font, fill, border, alignment and number format of `source_cell` to `target_cell`."""
    skill = _skill_base()
    if skill is not None:
        return skill.copy_style(source_cell, target_cell)
    target_cell.font = copy(source_cell.font)
    target_cell.fill = copy(source_cell.fill)
    target_cell.border = copy(source_cell.border)
    target_cell.alignment = copy(source_cell.alignment)
    target_cell.number_format = source_cell.number_format


def cell_style(cell) -> tuple:
    """What has to stay the same in a cell that is not edited: a comparable description of its value and its style."""
    font, fill, border, alignment = cell.font, cell.fill, cell.border, cell.alignment
    color = lambda c: None if c is None else (c.rgb if c.type == "rgb" else f"{c.type}:{c.value}")  # noqa: E731
    return (
        cell.value,
        cell.number_format, (font.name, font.sz, bool(font.b), bool(font.i), bool(font.u), color(font.color)),
        (fill.fill_type, color(fill.fgColor) if fill.fill_type else None),
        tuple((getattr(border, side).style, color(getattr(border, side).color)) for side in ("left", "right", "top", "bottom")),
        (alignment.horizontal, alignment.vertical, bool(alignment.wrap_text)),
    )
