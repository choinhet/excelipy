"""
Build the widths Excel draws text with, for machines without Windows.

Excel wraps a cell on the widths Windows' text engine (GDI) draws: whole pixels
per character at a whole-pixel em, set by each font's hinting, with no kerning
between characters. Those are numbers, so they can be carried: a sheet written
on Linux, a Mac or a bare container then wraps exactly as Excel will draw it.

They can only be read on Windows, with the fonts installed. From the repository
root:

    uv run python -m tools.generate_gdi_widths

This writes excelipy/resources/gdi_widths.json.gz, then checks the widths
against tests/excel_verified_cells.json - cells whose lines were checked by eye
in Excel - and reports any row they get wrong.
"""

import gzip
import json
import sys
from collections.abc import Callable, Mapping, Sequence
from contextlib import AbstractContextManager
from pathlib import Path
from typing import Any

from tools.generate_font_metrics import CHARS, SOURCES
from tools.measure_gdi import Cell, Width, em_px, gdi, gdi_font, rooms, row_lines, wrap

FontOpener = Callable[[str, int, bool], AbstractContextManager[tuple[str, Width]]]


def point_sizes() -> list[int]:
    """The point sizes a report is written in, which get widths of their own."""
    return [*range(6, 37), 40, 44, 48, 54, 60, 72]


def face_name(family: str) -> str:
    """
    The name Windows knows a carried family by.

    Examples:
        >>> face_name("times new roman")
        'Times New Roman'
    """
    return " ".join(word.capitalize() for word in family.split(" "))


def face_widths(
    open_font: FontOpener, family: str, em: int, bold: bool, chars: Sequence[str]
) -> tuple[str, list[int]]:
    """The face Windows drew ``family`` in, and each character's width in it."""
    with open_font(face_name(family), em, bold) as (face, width):
        return face, [width(char) for char in chars]


def build(
    open_font: FontOpener,
    families: Sequence[str],
    sizes: Sequence[int],
    chars: Sequence[str],
) -> dict[str, Any]:
    """Every family's widths, by weight and em in pixels, at 96 dpi."""
    faces: dict[str, dict[str, dict[str, list[int]]]] = {}
    for family in families:
        for weight, bold in (("regular", False), ("bold", True)):
            for size in sizes:
                em = em_px(size, 96)
                face, widths = face_widths(open_font, family, em, bold, chars)
                if face.lower() != family:
                    print(f"    {family}: Windows drew {face} instead, skipped")
                    break
                faces.setdefault(family, {}).setdefault(weight, {})[str(em)] = widths
    return {
        "dpi": 96,
        "chars": "".join(chars),
        "note": (
            "Whole-pixel advance widths Windows GDI draws each character at, "
            "by family, weight and em in pixels, at 96 dpi. Built by "
            "tools/generate_gdi_widths.py."
        ),
        "faces": faces,
    }


def carried_width(
    blob: Mapping[str, Any], family: str, font_size: int, bold: bool
) -> Width | None:
    """A width function from the carried widths, if they cover this font."""
    weight = "bold" if bold else "regular"
    table = (
        blob["faces"]
        .get(family.lower(), {})
        .get(weight, {})
        .get(str(em_px(font_size, blob["dpi"])))
    )
    if table is None:
        return None
    index = {char: idx for idx, char in enumerate(blob["chars"])}
    widest = max(table)
    return lambda text: sum(
        table[index[char]] if char in index else widest for char in text
    )


def verify(blob: Mapping[str, Any], cells: Sequence[Cell]) -> list[str]:
    """Rows the carried widths wrap differently from Excel, under the digits room."""
    room = rooms()["digits"]
    uncovered = [
        cell
        for cell in cells
        if carried_width(blob, cell["font_family"], cell["font_size"], cell["bold"])
        is None
    ]

    def lines_of(cell: Cell) -> int:
        width = carried_width(
            blob, cell["font_family"], cell["font_size"], cell["bold"]
        )
        return len(wrap(cell["text"], room(cell), width or len))

    covered = [cell for cell in cells if cell not in uncovered]
    wrong = {
        key: got
        for key, got in row_lines(covered, lines_of).items()
        if got[0] != got[1]
    }
    return [
        f"{sheet} row {row + 1}: carried widths say {said}, Excel drew {drawn}"
        for (sheet, row), (said, drawn) in wrong.items()
    ] + [
        f"not covered: {family} {size}"
        for family, size in sorted(
            {(c["font_family"], c["font_size"]) for c in uncovered}
        )
    ]


def write(blob: Mapping[str, Any], out: Path) -> int:
    """Pack ``blob`` into ``out``, returning the bytes written."""
    packed = json.dumps(blob, separators=(",", ":"), ensure_ascii=False, sort_keys=True)
    out.write_bytes(gzip.compress(packed.encode("utf-8"), mtime=0))
    return out.stat().st_size


def main() -> None:
    """Read the widths off Windows, save them and check them against Excel."""
    if sys.platform != "win32":
        print("This reads widths off Windows' own text engine: run it on Windows.")
        sys.exit(1)
    gdi32 = gdi()

    def open_font(
        family: str, em: int, bold: bool
    ) -> AbstractContextManager[tuple[str, Width]]:
        return gdi_font(gdi32, family, em, bold)

    blob = build(open_font, list(SOURCES), point_sizes(), CHARS)
    out = Path("excelipy/resources/gdi_widths.json.gz")
    size = write(blob, out)
    print(f"{out}: {size / 1024:.0f}KiB")
    cells: list[Cell] = json.loads(
        Path("tests/excel_verified_cells.json").read_text(encoding="utf-8")
    )
    wrong = verify(blob, cells)
    rows = len({(c["sheet"], c["row"]) for c in cells})
    print(
        f"Checked against {rows} rows checked in Excel: {len(wrong) or 'no'} problems"
    )
    print("\n".join(wrong))


if __name__ == "__main__":
    main()
