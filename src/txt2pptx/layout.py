"""Geometry and text measurement for the renderer (no python-pptx objects, easy to test)."""

from __future__ import annotations

import math
import unicodedata
from dataclasses import dataclass
from typing import Any

from pptx.util import Emu, Inches

from txt2pptx.schemas import ElementPosition, TextElement

MARGIN_X = Inches(0.6)
MARGIN_BOTTOM = Inches(0.55)
TITLE_TOP = Inches(0.4)
TITLE_HEIGHT = Inches(0.95)
ACCENT_BAR_TOP = Inches(1.42)
SUBTITLE_TOP = Inches(1.52)
CONTENT_TOP = Inches(1.75)
CONTENT_TOP_WITH_SUBTITLE = Inches(2.05)
GUTTER = Inches(0.35)

_LINE_HEIGHT = 1.2
_CELL_PADDING_X_PT = 11.6  # left + right cell margin (0.08 in each)
_CELL_PADDING_Y_PT = 7.6  # top + bottom cell margin (0.05 in each, plus rounding)
_MAX_ROW_PT = 36.0  # rows grow up to this height when there is room
# Fonts that are clearly wider than the estimate in `text_width`, with their real width (bold) relative to it.
_WIDE_FONTS = {
    "verdana": 1.18,
    "dejavu sans": 1.18,
    "consolas": 1.18,
    "courier new": 1.28,
    "lucida console": 1.28,
}


@dataclass
class Box:
    left: int
    top: int
    width: int
    height: int

    @classmethod
    def from_position(cls, pos: ElementPosition) -> Box:
        return cls(
            Inches(pos.left_inches),
            Inches(pos.top_inches),
            Inches(pos.width_inches),
            Inches(pos.height_inches),
        )

    @property
    def right(self) -> int:
        return self.left + self.width

    @property
    def bottom(self) -> int:
        return self.top + self.height

    def shrink_top(self, amount: int) -> Box:
        amount = min(amount, self.height // 2)
        return Box(self.left, self.top + amount, self.width, self.height - amount)


def grid_boxes(area: Box, elements: list[Any]) -> list[Box]:
    """Split *area*: 1 element = full, 2 = columns, 3 = one tall + two stacked, more = 2-column grid."""
    n = len(elements)
    if n == 0:
        return []
    if n == 1:
        return [area]
    if n in (2, 3):
        rest_has_text = isinstance(elements[1], TextElement) if n == 2 else False
        first_text = isinstance(elements[0], TextElement) and not rest_has_text
        second_text = rest_has_text and not isinstance(elements[0], TextElement)
        left_w = int((area.width - GUTTER) * (0.42 if first_text else 0.58 if second_text else 0.5))
        left = Box(area.left, area.top, left_w, area.height)
        right = Box(area.left + left_w + GUTTER, area.top, area.width - GUTTER - left_w, area.height)
        return [left, right] if n == 2 else [left, *_stack(right, 2)]
    boxes: list[Box] = []
    for row, start in zip(_stack(area, math.ceil(n / 2)), range(0, n, 2), strict=True):
        if start + 1 == n:
            boxes.append(row)  # a single last element gets the full width
            continue
        w = int((row.width - GUTTER) / 2)
        boxes.append(Box(row.left, row.top, w, row.height))
        boxes.append(Box(row.left + w + GUTTER, row.top, w, row.height))
    return boxes


def _stack(area: Box, rows: int) -> list[Box]:
    h = int((area.height - GUTTER * (rows - 1)) / rows)
    return [Box(area.left, area.top + i * (h + GUTTER), area.width, h) for i in range(rows)]


# ---------------------------------------------------------------------------------- text measurement ----


def text_width(text: str) -> float:
    """Approximate width of *text* in em for a typical sans-serif font."""
    return sum(map(_char_width, text))


def font_scale(font: str | None) -> float:
    """How much wider than estimated by :func:`text_width` text in *font* is."""
    return _WIDE_FONTS.get((font or "").casefold(), 1.0)


def _char_width(char: str) -> float:
    if char.isascii():
        if char in "ijl.,;:|!'`()[] ":
            return 0.3
        if char in "mwMW@%":
            return 0.85
        return 0.64 if char.isupper() else 0.52
    if unicodedata.combining(char):
        return 0.0
    if unicodedata.east_asian_width(char) in "WF":
        return 1.0
    return 0.66 if char.isupper() else 0.54


def count_lines(text: str, line_width: float) -> int:
    """Lines needed to wrap *text* at word boundaries into *line_width* (in em)."""
    line_width = max(line_width, 1.0)
    lines = 0
    for paragraph in text.split("\n"):
        lines += 1
        used = 0.0
        for word in paragraph.split():
            width = text_width(word)
            gap = 0.3 if used else 0.0
            if used + gap + width <= line_width:
                used += gap + width
            elif width <= line_width:
                lines += 1
                used = width
            else:  # long words and CJK text without spaces break anywhere
                total = used + gap + width
                extra = math.ceil(total / line_width) - 1
                lines += extra
                used = total - extra * line_width
    return lines


def fit_font_size(
    lines: list[tuple[str, int]],
    width: int,
    height: int,
    base_pt: float,
    *,
    min_pt: float = 10,
    line_spacing: float = 1.25,
    font: str | None = None,
) -> float:
    """Estimate the largest font size (<= *base_pt*) at which *lines* fit into a width x height box."""
    width_pt, height_pt = Emu(width).pt, Emu(height).pt
    scale = font_scale(font)
    size = base_pt
    while size > min_pt:
        needed = 0.0
        for text, level in lines:
            usable = max(width_pt - 18 - level * 22, 40)
            needed += count_lines(text, usable / (size * scale)) * size * line_spacing + 4
        if needed <= height_pt * 0.92:
            break
        size -= 1
    return max(size, min_pt)


# ------------------------------------------------------------------------------------------ tables ----


@dataclass
class TableLayout:
    column_widths: list[int]
    row_heights: list[int]  # header row first
    font_size: float
    rows_that_fit: int  # data rows; the rest belongs on a continuation slide


def layout_table(
    headers: list[str],
    rows: list[list[str]],
    width: int,
    height: int,
    base_pt: float,
    *,
    comfortable_pt: float = 12,
    min_pt: float = 10,
    font: str | None = None,
) -> TableLayout:
    """Choose column widths and a font size, and determine how many rows fit into the box.

    The font shrinks down to *min_pt* if that makes the whole table fit. Otherwise the table is split and uses
    the more readable *comfortable_pt*.
    """
    width_pt, height_pt = Emu(width).pt, Emu(height).pt
    scale = font_scale(font)
    base_pt = max(base_pt, min_pt)
    size = base_pt
    while True:
        columns = _column_widths([headers, *rows], width_pt, size * scale)
        heights = [_row_height(row, columns, size, scale) for row in [headers, *rows]]
        if sum(heights) <= height_pt:
            fitting = len(rows)
            break
        if size <= min_pt:
            size = min(base_pt, comfortable_pt)
            columns = _column_widths([headers, *rows], width_pt, size * scale)
            heights = [_row_height(row, columns, size, scale) for row in [headers, *rows]]
            fitting = _rows_within(heights, height_pt)
            heights = heights[: fitting + 1]
            break
        size = max(min_pt, size - 1)
    spare = max(0.0, height_pt - sum(heights))
    growth = spare / len(heights)
    heights = [max(h, min(h + growth, _MAX_ROW_PT)) for h in heights]
    return TableLayout(
        column_widths=[round(c * 12700) for c in columns],
        row_heights=[round(h * 12700) for h in heights],
        font_size=size,
        rows_that_fit=fitting,
    )


def _rows_within(heights: list[float], available: float) -> int:
    """Data rows that fit below the header; always at least one so that pagination makes progress."""
    used = heights[0]
    for index, h in enumerate(heights[1:]):
        used += h
        if used > available:
            return max(1, index)
    return len(heights) - 1


def _row_height(cells: list[str], columns: list[float], size: float, scale: float) -> float:
    lines = max(
        count_lines(cell, (column - _CELL_PADDING_X_PT) / (size * scale))
        for cell, column in zip(cells, columns, strict=True)
    )
    return lines * size * _LINE_HEIGHT + _CELL_PADDING_Y_PT


def _column_widths(rows: list[list[str]], total: float, em: float) -> list[float]:
    """Widths in points: narrow columns get what they need, wide ones share the rest by content length."""
    columns = list(zip(*rows, strict=True))
    fair = total / len(columns)

    def natural(cell: str) -> float:
        return max(map(text_width, cell.split("\n"))) * em * 1.12 + _CELL_PADDING_X_PT

    preferred = [max(natural(cell) for cell in column) for column in columns]
    if sum(preferred) <= total:
        extra = (total - sum(preferred)) / len(columns)
        return [p + extra for p in preferred]

    # Columns below the average share are set to their preferred width, which raises the share of the others.
    widths = dict.fromkeys(range(len(columns)), 0.0)
    wide = set(widths)
    remaining = total
    while wide and (narrow := {i for i in wide if preferred[i] <= fair}):
        for i in narrow:
            widths[i] = preferred[i]
            remaining -= preferred[i]
        wide -= narrow
        fair = remaining / max(len(wide), 1)
    longest_word = {
        i: min(max((natural(word) for cell in columns[i] for word in cell.split()), default=0.0), fair)
        for i in wide
    }
    free = remaining - sum(longest_word.values())
    wants = {i: preferred[i] - longest_word[i] for i in wide}
    for i in wide:
        widths[i] = longest_word[i] + free * wants[i] / (sum(wants.values()) or 1.0)
    return list(widths.values())
