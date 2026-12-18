"""
Measure text the way Windows draws it, to compare with what excelipy measures.

Excel wraps a cell on the widths Windows' text engine (GDI) draws with: the real
font, at a whole-pixel size, each character's width adjusted by the font's
hinting. This wraps every cell of tests/excel_verified_cells.json - cells whose
line count was checked by eye in Excel - on GDI's widths, and reports where that
agrees with Excel, under two guesses at how much room a column gives its text.

Windows only, from the repository root:

    uv run python -m tools.measure_gdi

The results are printed and saved to temp/gdi_measure.json.
"""

import ctypes
import json
import sys
from collections.abc import Callable, Iterator, Mapping, Sequence
from contextlib import AbstractContextManager, ExitStack, contextmanager
from pathlib import Path
from typing import Any, TypedDict

from excelipy.writers.table import (
    EXCEL_PADDING_PX,
    FILTER_BUTTON_PX,
    _break_chunks,
    _column_px,
)

Width = Callable[[str], int]
FontOpener = Callable[[str, int, bool], AbstractContextManager[tuple[str, Width]]]


class Cell(TypedDict):
    """A wrapped cell, and the lines Excel drew its row in."""

    sheet: str
    row: int
    text: str
    font_family: str
    font_size: int
    bold: bool
    column_units: int
    filtered: bool
    lines: int
    excel_row_lines: int


def em_px(font_size: int, dpi: int) -> int:
    """
    The whole-pixel em Windows draws a point size at, as MulDiv rounds it.

    Examples:
        >>> em_px(11, 96)
        15
        >>> em_px(9, 96)
        12
    """
    return int(font_size * dpi / 72 + 0.5)


def rooms() -> Mapping[str, Callable[[Cell], float]]:
    """The guesses at a column's room for text, by name."""

    def filter_px(cell: Cell) -> int:
        return FILTER_BUTTON_PX if cell["filtered"] else 0

    return {
        "excelipy": lambda cell: (
            _column_px(cell["column_units"]) - EXCEL_PADDING_PX - filter_px(cell)
        ),
        "digits": lambda cell: _column_px(cell["column_units"]) - filter_px(cell),
    }


def _split_long(chunk: str, room: float, width: Width) -> list[str]:
    """
    ``chunk`` cut into lines of as many characters as fit, one at least.

    Examples:
        >>> _split_long("abcdef", 2, len)
        ['ab', 'cd', 'ef']
    """
    pieces = []
    rest = chunk
    while rest:
        taken = next((n for n in range(len(rest), 0, -1) if width(rest[:n]) <= room), 1)
        pieces.append(rest[:taken])
        rest = rest[taken:]
    return pieces


def wrap(text: str, room: float, width: Width) -> list[str]:
    """
    ``text`` broken into the lines a greedy wrap on ``width`` gives.

    Breaks on newlines, on spaces and after dashes, and mid-word only when a
    piece is wider than a whole line.

    Examples:
        >>> wrap("aa bb cc", 5, len)
        ['aa bb', 'cc']
        >>> wrap("one-two", 4, len)
        ['one-', 'two']
        >>> wrap("a\\nb", 10, len)
        ['a', 'b']
    """
    lines: list[str] = []
    for paragraph in text.split("\n"):
        line = ""
        for word in paragraph.split(" "):
            for idx, chunk in enumerate(_break_chunks(word)):
                joined = f"{line} {chunk}" if line and idx == 0 else line + chunk
                if width(joined) <= room:
                    line = joined
                    continue
                if line:
                    lines.append(line)
                *full, line = _split_long(chunk, room, width) or [""]
                lines.extend(full)
        lines.append(line)
    return lines


def gdi() -> Any:
    """The GDI library, its calls typed for 64-bit handles."""
    windll: Any = getattr(ctypes, "WinDLL")
    gdi32, user32 = windll("gdi32"), windll("user32")
    handle = ctypes.c_void_p
    gdi32.CreateCompatibleDC.restype = handle
    gdi32.CreateCompatibleDC.argtypes = [handle]
    gdi32.CreateFontW.restype = handle
    gdi32.CreateFontW.argtypes = (
        [ctypes.c_int] * 5 + [ctypes.c_uint] * 8 + [ctypes.c_wchar_p]
    )
    gdi32.SelectObject.restype = handle
    gdi32.SelectObject.argtypes = [handle, handle]
    gdi32.DeleteObject.argtypes = [handle]
    gdi32.DeleteDC.argtypes = [handle]
    gdi32.GetTextExtentPoint32W.argtypes = [
        handle,
        ctypes.c_wchar_p,
        ctypes.c_int,
        ctypes.POINTER(ctypes.c_long * 2),
    ]
    gdi32.GetTextFaceW.argtypes = [handle, ctypes.c_int, ctypes.c_wchar_p]
    user32.SetProcessDPIAware()
    return gdi32


@contextmanager
def gdi_font(
    gdi32: Any, family: str, em: int, bold: bool
) -> Iterator[tuple[str, Width]]:
    """The face GDI picked for ``family``, and a width function drawn in it."""
    hdc = gdi32.CreateCompatibleDC(None)
    font = gdi32.CreateFontW(
        -em, 0, 0, 0, 700 if bold else 400, 0, 0, 0, 1, 0, 0, 5, 0, family
    )
    previous = gdi32.SelectObject(hdc, font)
    cache: dict[str, int] = {}

    def width(text: str) -> int:
        if text not in cache:
            size = (ctypes.c_long * 2)()
            gdi32.GetTextExtentPoint32W(hdc, text, len(text), ctypes.byref(size))
            cache[text] = size[0]
        return cache[text]

    try:
        face = ctypes.create_unicode_buffer(64)
        gdi32.GetTextFaceW(hdc, 64, face)
        yield face.value, width
    finally:
        gdi32.SelectObject(hdc, previous)
        gdi32.DeleteObject(font)
        gdi32.DeleteDC(hdc)


def row_lines(
    cells: Sequence[Cell], lines_of: Callable[[Cell], int]
) -> dict[tuple[str, int], tuple[int, int]]:
    """Per row, the lines predicted (its tallest cell) and the lines Excel drew."""
    keys = {(cell["sheet"], cell["row"]) for cell in cells}
    return {
        key: (
            max(lines_of(c) for c in cells if (c["sheet"], c["row"]) == key),
            next(c["excel_row_lines"] for c in cells if (c["sheet"], c["row"]) == key),
        )
        for key in sorted(keys)
    }


def run(cells_file: Path, out: Path, open_font: FontOpener) -> str:
    """Wrap every verified cell on GDI's widths under each room, save and report."""
    cells: list[Cell] = json.loads(cells_file.read_text(encoding="utf-8"))
    fonts = sorted(
        {(c["font_family"], em_px(c["font_size"], 96), c["bold"]) for c in cells}
    )
    widths: dict[tuple[str, int, bool], Width] = {}
    faces: dict[str, str] = {}
    report: list[str] = []
    payload: dict[str, Any] = {"faces": faces, "rooms": {}}
    with ExitStack() as stack:
        for family, em, bold in fonts:
            face, width = stack.enter_context(open_font(family, em, bold))
            widths[(family, em, bold)] = width
            faces[f"{family} {em}px{' bold' if bold else ''}"] = face

        def width_of(cell: Cell) -> Width:
            return widths[
                (cell["font_family"], em_px(cell["font_size"], 96), cell["bold"])
            ]

        for name, room in rooms().items():

            def lines_of(cell: Cell) -> int:
                return len(wrap(cell["text"], room(cell), width_of(cell)))

            rows = row_lines(cells, lines_of)
            wrong = {key: got for key, got in rows.items() if got[0] != got[1]}
            report.append(
                f"room '{name}': {len(rows) - len(wrong)} of {len(rows)} rows "
                f"match Excel"
            )
            report.extend(
                f"    {sheet} row {row + 1}: gdi says {predicted}, Excel drew {drawn}"
                for (sheet, row), (predicted, drawn) in wrong.items()
            )
            payload["rooms"][name] = {
                "wrong_rows": [
                    {"sheet": s, "row": r + 1, "gdi": p, "excel": d}
                    for (s, r), (p, d) in wrong.items()
                ],
                "cells": [
                    {
                        "sheet": c["sheet"],
                        "row": c["row"] + 1,
                        "text": c["text"],
                        "room": room(c),
                        "gdi_px": width_of(c)(c["text"]),
                        "gdi_lines": wrap(c["text"], room(c), width_of(c)),
                    }
                    for c in cells
                ],
            }
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(payload, indent=1), encoding="utf-8")
    substituted = [
        f"{asked} -> {face}"
        for asked, face in faces.items()
        if face.lower() not in asked.lower()
    ]
    return "\n".join(report + [f"fonts GDI substituted: {substituted or 'none'}"])


def main() -> None:
    """Run on Windows, where GDI is; anywhere else, say so."""
    if sys.platform != "win32":
        print("This measures with Windows' own text engine: run it on Windows.")
        sys.exit(1)
    out = Path("temp/gdi_measure.json")
    gdi32 = gdi()

    def open_font(
        family: str, em: int, bold: bool
    ) -> AbstractContextManager[tuple[str, Width]]:
        return gdi_font(gdi32, family, em, bold)

    print(run(Path("tests/excel_verified_cells.json"), out, open_font))
    print(f"\nSaved to {out}")


if __name__ == "__main__":
    main()
