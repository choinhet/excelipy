import datetime
import gzip
import json
import logging
import math
import os
import shutil
import subprocess
from collections import defaultdict
from collections.abc import Iterator
from functools import lru_cache
from importlib.resources import files
from typing import Any, NamedTuple, cast

import numpy as np
import pandas as pd
from PIL import ImageFont
from xlsxwriter.workbook import Workbook, Worksheet

from excelipy.models import Link, Style, StyleFunc, Table
from excelipy.style import merge_styles, process_style
from excelipy.styles.table import DEFAULT_BODY_STYLE, DEFAULT_HEADER_STYLE

log = logging.getLogger("excelipy")

DEFAULT_FONT_SIZE = 11
DEFAULT_LINE_SPACING = 1.4
DEFAULT_ROW_HEIGHT = 15.0
DEFAULT_FONT_FAMILY = "Calibri"

PADDING_DEFAULT = 2

# Excel draws at 96 dpi, where a point is 96/72 of a pixel. Pillow sizes a font
# in pixels, so a font asked for at its point size comes out a quarter too
# small and every string measures short. The size is left fractional: rounding
# 11pt up to a 15px em reads every string 2% wide.
PX_PER_POINT = 96 / 72

# Every font is measured at this size, in pixels, and scaled to the size it is
# asked for. A hinted font rounds its advances to whole pixels at text sizes,
# by a different amount on every platform and in every font; measured this
# large, the rounding is a rounding error and what comes back is the advance
# the glyph was drawn with - which is what Excel lays text out on. It is a
# fixed size rather than a multiple of the text's, so that every size is
# measured through the same numbers, and it is the size the carried widths
# were read at, so a font measured here and a font carried agree exactly.
MEASURE_PX = 2048

# Excel sizes columns in units of the font's widest digit and keeps 5 pixels of
# every cell for padding and the gridline, plus room for a filter button in a
# header that carries one.
EXCEL_PADDING_PX = 5
FILTER_BUTTON_PX = 16

# What that digit is worth, in whole pixels, for the fonts a workbook defaults
# to. The unit belongs to the file rather than to the machine writing it: Excel
# draws a Calibri 11 digit 7 pixels wide, and 7 is the constant xlsxwriter
# itself converts every column width through, wherever it runs.
EXCEL_DIGIT_PX = {("calibri", 11): 7, ("arial", 10): 7}

# Set to reproduce a machine with no fonts of its own - every family falls
# through to the carried metrics, and then to the stand-in, as it does in a
# bare container.
NO_SYSTEM_FONTS_ENV = "EXCELIPY_NO_SYSTEM_FONTS"

# Widths excelipy carries for the fonts it is most often asked for, so a
# machine with none of them installed still measures them as Excel draws them.
# Advances and kerning are stored in units of the em - see
# tools/generate_font_metrics.py, which builds the file.
METRICS_FILE = "font_metrics.json.gz"

# The carried widths are kept in this fraction of a pixel at the size they were
# measured at, which is what FreeType rounds an advance to - so storing them
# loses nothing, and a carried font measures to the bit as an installed one.
METRICS_SUBPIXEL = 64

# The widths Windows draws each character at, in whole pixels, by family,
# weight and em - what Excel lays a cell out on. See
# tools/generate_gdi_widths.py, which reads them off Windows.
GDI_WIDTHS_FILE = "gdi_widths.json.gz"

# Characters a line may end on, dash kept on the line it ends
BREAK_AFTER_CHARS = "-\u2013\u2014"

ROW_WISE_ARG = "_excelipy_row_wise"
COL_CACHE_NAME = "_excelipy_col_sizes"
ROW_CACHE_NAME = "_excelipy_row_heights"


def row_wise(func):
    """
    Marks a StyleFunc (Callable[[...], ep.Style]) to receive all columns instead of only the current row value

    Callable[[Any (data type)], ep.Style] -> Callable[[pd.Series], ep.Style]
    """
    setattr(func, ROW_WISE_ARG, True)
    return func


def _static_col_style(component: Table, col_name: str, col_idx: int) -> Style:
    idx_style = component.idx_column_style.get(col_idx)
    col_style = component.column_style.get(col_name)
    maybe = idx_style or col_style
    return Style() if callable(maybe) or maybe is None else maybe


# Files a font is installed as where that is not simply its name: Windows
# abbreviates its own, and a machine without the font itself is likely to carry
# the metric-compatible substitute, which measures the same by design.
FONT_FILE_ALIASES = {
    "arial": ("arial.ttf", "LiberationSans-Regular.ttf"),
    "book antiqua": ("bkant.ttf",),
    "calibri": ("calibri.ttf", "Carlito-Regular.ttf"),
    "cambria": ("cambria.ttf", "Caladea-Regular.ttf"),
    "century gothic": ("gothic.ttf",),
    "comic sans ms": ("comic.ttf",),
    "consolas": ("consola.ttf",),
    "courier new": ("cour.ttf", "LiberationMono-Regular.ttf"),
    "garamond": ("gara.ttf",),
    "lucida console": ("lucon.ttf",),
    "palatino linotype": ("pala.ttf",),
    "segoe ui": ("segoeui.ttf",),
    "times new roman": ("times.ttf", "LiberationSerif-Regular.ttf"),
    "trebuchet ms": ("trebuc.ttf",),
}

# The same, for the bold cut. Windows names it by suffixing the family's own
# file, which is not a rule anything else follows.
BOLD_FONT_FILE_ALIASES = {
    "arial": ("arialbd.ttf", "LiberationSans-Bold.ttf"),
    "book antiqua": ("bkantb.ttf",),
    "calibri": ("calibrib.ttf", "Carlito-Bold.ttf"),
    "cambria": ("cambriab.ttf", "Caladea-Bold.ttf"),
    "century gothic": ("gothicb.ttf",),
    "comic sans ms": ("comicbd.ttf",),
    "consolas": ("consolab.ttf",),
    "courier new": ("courbd.ttf", "LiberationMono-Bold.ttf"),
    "garamond": ("garabd.ttf",),
    "lucida console": ("lucon.ttf",),
    "palatino linotype": ("palab.ttf",),
    "segoe ui": ("segoeuib.ttf",),
    "times new roman": ("timesbd.ttf", "LiberationSerif-Bold.ttf"),
    "trebuchet ms": ("trebucbd.ttf",),
}

# Families that measure the same as one of the Microsoft fonts by design. A
# Linux box carries these in place of the font itself, and fontconfig answers
# for the font with one of them - but it answers with something whatever it
# has, so what it says has to be checked against this.
METRIC_SUBSTITUTES = {
    "arial": ("liberation sans", "arimo"),
    "calibri": ("carlito",),
    "cambria": ("caladea",),
    "courier new": ("liberation mono", "cousine"),
    "georgia": ("gelasio",),
    "times new roman": ("liberation serif", "tinos"),
}

# Families already reported as missing, so a sheet of them logs one line each
_substituted: set[str] = set()


def _font_candidates(font_family: str, bold: bool = False) -> tuple[str, ...]:
    """
    File names a font family is likely installed under, best guess first.

    Examples:
        >>> _font_candidates("Verdana")
        ('verdana.ttf', 'Verdana.ttf')
        >>> "times.ttf" in _font_candidates("Times New Roman")
        True
        >>> "timesbd.ttf" in _font_candidates("Times New Roman", bold=True)
        True
        >>> "Verdana-Bold.ttf" in _font_candidates("Verdana", bold=True)
        True
    """
    lower = font_family.lower()
    packed = font_family.replace(" ", "")
    names = (lower, lower.replace(" ", ""), font_family, packed)
    if bold:
        aliases = BOLD_FONT_FILE_ALIASES.get(lower, ())
        seen = {f"{name}{suffix}.ttf": None for name in names for suffix in ("bd", "b")}
        seen.update({f"{name}-Bold.ttf": None for name in (font_family, packed)})
    else:
        aliases = FONT_FILE_ALIASES.get(lower, ())
        seen = {f"{name}.ttf": None for name in names}
    for alias in aliases:
        seen[alias] = None
    return tuple(seen)


def _system_fonts_disabled() -> bool:
    """
    Whether :data:`NO_SYSTEM_FONTS_ENV` asks for the fonts here to be ignored.

    Examples:
        >>> previous = os.environ.pop(NO_SYSTEM_FONTS_ENV, None)
        >>> _system_fonts_disabled()
        False
        >>> os.environ[NO_SYSTEM_FONTS_ENV] = "1"
        >>> _system_fonts_disabled()
        True
        >>> os.environ[NO_SYSTEM_FONTS_ENV] = previous or ""
    """
    return os.environ.get(NO_SYSTEM_FONTS_ENV, "").strip().lower() not in (
        "",
        "0",
        "false",
        "no",
    )


@lru_cache
def _fc_match(font_family: str, bold: bool) -> str | None:
    """
    The file fontconfig has for ``font_family``, when it really is that font.

    fontconfig knows a font whatever its file is called, and its own rules map
    a Microsoft font onto the metric-compatible substitute installed in its
    place. It answers with something regardless, though - a missing Calibri
    comes back as DejaVu Sans, which measures nothing like it - so the family
    it matched has to be one we asked for.
    """
    if not shutil.which("fc-match"):
        return None
    pattern = f"{font_family}:bold" if bold else font_family
    try:
        found = subprocess.run(
            ["fc-match", "--format=%{file}|%{family}", pattern],
            capture_output=True,
            text=True,
            timeout=10,
            check=False,
        ).stdout
    except (OSError, subprocess.SubprocessError) as e:  # pragma: no cover
        log.debug(f"Could not ask fontconfig for {pattern}.\nException: {e}")
        return None
    path, _, matched = found.partition("|")
    wanted = {font_family.lower(), *METRIC_SUBSTITUTES.get(font_family.lower(), ())}
    families = {name.strip().lower() for name in matched.split(",")}
    return path if path and families & wanted else None


def _font_files(font_family: str, bold: bool) -> Iterator[str]:
    """
    Files to try for one cut of ``font_family``, cheapest first.

    The names it is usually installed under cost nothing to try, so fontconfig
    - a process, and only there on Linux - is asked only once they all miss.
    """
    if _system_fonts_disabled():
        return
    yield from _font_candidates(font_family, bold)
    matched = _fc_match(font_family, bold)
    if matched:
        yield matched


@lru_cache
def _resolve_font(font_family: str, bold: bool = False) -> str | None:
    """The file this cut of the family is installed as, or ``None``."""
    for candidate in _font_files(font_family, bold):
        try:
            # Pillow resolves a bare name against the font directories, and
            # the font it hands back says which file it settled on
            found = ImageFont.truetype(candidate, DEFAULT_FONT_SIZE).path
        except Exception as e:
            log.debug(f"Could not load font file {candidate}.\nException: {e}")
            continue
        if isinstance(found, str):
            return found
    return None


def _report_substituted(font_family: str, bold: bool, carried: bool) -> None:
    """
    Say once what a font that is not installed is being measured as.

    Carried metrics are the font's own widths, so that is a note. A stand-in
    is not: it is a seventh wider than Calibri, so columns come out wider than
    they need and wrapped text is given lines Excel does not draw. A workbook
    written on a server is then laid out for a font nobody opening it has, and
    this line in the log is the only sign of it.
    """
    face = f"{font_family} bold" if bold else font_family
    if face in _substituted:
        return
    _substituted.add(face)
    if carried:
        log.info(
            f"Font {face!r} is not installed here; measuring it from the "
            f"widths excelipy carries for it, which are the widths Excel draws."
        )
        return
    substitutes = METRIC_SUBSTITUTES.get(font_family.lower())
    instead = f" or {' / '.join(s.title() for s in substitutes)}" if substitutes else ""
    log.warning(
        f"Font {face!r} is not installed here and excelipy carries no widths "
        f"for it, so its text is measured against a stand-in and column widths "
        f"and row heights will not match what Excel draws. Install "
        f"{font_family}{instead} where this runs - on Debian or Ubuntu, "
        f"`apt-get install fonts-crosextra-carlito fonts-crosextra-caladea "
        f"fonts-liberation`."
    )


def _measuring_file(font_family: str, bold: bool) -> str | None:
    """
    The file a cut is actually measured from, which may be the regular one.

    A family installed without its bold cut is still that family: measuring
    the regular one is a couple of per cent out, where a stand-in for another
    font is a seventh. It is only ever reached for a family nothing is
    carried for, since carried widths have a bold cut of their own.
    """
    return _resolve_font(font_family, bold) or (
        _resolve_font(font_family) if bold else None
    )


@lru_cache
def _load_font(
    font_family: str,
    bold: bool = False,
) -> ImageFont.ImageFont | ImageFont.FreeTypeFont:
    path = _measuring_file(font_family, bold)
    if path is not None:
        try:
            return ImageFont.truetype(path, MEASURE_PX)
        except Exception as e:  # pragma: no cover - it opened a moment ago
            log.debug(f"Could not load font file {path}.\nException: {e}")
    _report_substituted(font_family, bold, carried=False)
    try:
        # The stand-in is sized like any other font, so that scaling what it
        # measures to the size asked for means the same thing for both.
        return ImageFont.load_default(size=MEASURE_PX)
    except TypeError:  # pragma: no cover - Pillow < 10.1
        return ImageFont.load_default()


class _Carried(NamedTuple):
    """
    Widths of a font we do not have, in fractions of a pixel at the size they
    were measured at - see :data:`METRICS_SUBPIXEL`.
    """

    advances: dict[str, int]
    kerning: dict[str, int]
    unknown: int
    per_px: float

    def advance(self, char: str) -> int:
        """What ``char`` takes, or the widest this face has, in stored units."""
        return self.advances.get(char, self.unknown)

    def kern(self, pair: str) -> int:
        """What laying ``pair`` out together takes off its two advances."""
        return self.kerning.get(pair, 0)

    def px(self, units: int, font_size: int) -> float:
        """Pixels ``units`` come to at ``font_size``."""
        return units * font_size * PX_PER_POINT / self.per_px


@lru_cache(maxsize=1)
def _carried_faces() -> dict[str, Any]:
    """Every face excelipy carries widths for, read from disk once."""
    try:
        packed = (files("excelipy.resources") / METRICS_FILE).read_bytes()
        return json.loads(gzip.decompress(packed))
    except Exception as e:  # pragma: no cover - only a broken install
        log.warning(f"Could not read the carried font metrics.\nException: {e}")
        return {"measured_at": MEASURE_PX, "subpixel": METRICS_SUBPIXEL, "faces": {}}


@lru_cache(maxsize=1)
def _gdi_faces() -> dict[str, Any]:
    """The widths Windows draws each carried face at, read from disk once."""
    try:
        packed = (files("excelipy.resources") / GDI_WIDTHS_FILE).read_bytes()
        return json.loads(gzip.decompress(packed))
    except (OSError, ValueError) as e:
        log.warning(f"Could not read the carried GDI widths.\nException: {e}")
        return {"dpi": 96, "chars": "", "faces": {}}


@lru_cache
def _gdi_widths(font_family: str, font_size: int, bold: bool) -> dict[str, int] | None:
    """
    The whole-pixel width Excel draws each character of this font at, if
    carried.

    Excel lays a cell out on the widths Windows draws: whole pixels at a
    whole-pixel em, set by the font's hinting, with no kerning. Those differ
    from the font's own widths by a few percent either way, which is a line
    more or less on text near its column's edge - so where they are carried,
    every machine measures by them, whatever fonts it has.

    Examples:
        >>> _gdi_widths("Calibri", 11, False)["0"]
        7
        >>> _gdi_widths("Verdana", 11, False) is None
        True
    """
    carried = _gdi_faces()
    em = math.floor(font_size * carried["dpi"] / 72 + 0.5)
    weight = "bold" if bold else "regular"
    faces = carried["faces"]
    table = faces.get(font_family.lower(), {}).get(weight, {}).get(str(em))
    if table is None:
        return None
    return dict(zip(carried["chars"], table))


@lru_cache
def _carried(font_family: str, bold: bool) -> _Carried | None:
    """
    The widths to measure ``font_family`` by when it is not installed here.

    A font that is installed is measured instead, since that is the font
    itself. This is for the machine that does not have it: rather than fall
    through to a stand-in that is a seventh wider than Calibri, the widths
    Excel draws are carried, and a container lays a sheet out exactly as a
    workstation does.
    """
    if _resolve_font(font_family, bold) is not None:
        return None
    carried = _carried_faces()
    faces = carried["faces"]
    face = faces.get(font_family.lower(), {}).get("bold" if bold else "regular")
    if not face:
        return None
    advances = face["advances"]
    _report_substituted(font_family, bold, carried=True)
    # Anything the face has no width for is charged the widest one it has: too
    # wide only leaves a column roomy, while too narrow clips what Excel draws
    return _Carried(
        advances,
        face["kerning"],
        max(advances.values()),
        carried["measured_at"] * carried["subpixel"],
    )


def _max_digit_px() -> int:
    """
    Width of the digit zero in the workbook's default font, in whole pixels.

    This is the unit Excel measures columns in, so it comes from the default
    font whatever font a cell itself uses, and it is a whole number of pixels:
    Excel's column arithmetic is done in pixels of a rendered digit. For the
    Calibri 11 this writes by default, that is the documented 7.

    It is looked up rather than measured, because it is a property of the file
    and not of the machine writing it. Excel draws a Calibri 11 digit 7 pixels
    wide wherever the workbook is opened, and xlsxwriter converts every width
    it writes through that same 7. Measured instead, it comes out at 7 on a box
    that has Calibri - which measures 7.4 to 7.9 and truncates - and at 8 on
    one that does not, where Pillow's stand-in measures 8.5. That is a seventh
    more room per column than Excel gives, so text Excel wraps is counted as
    fitting and the row is left a line short of what gets drawn in it: the same
    report is laid out correctly on a workstation and clipped on a server.

    A default font nobody has a number for is still measured, and truncated for
    the same reason: Excel draws a digit a whole number of pixels wide.

    Examples:
        >>> _max_digit_px()
        7
    """
    known = EXCEL_DIGIT_PX.get((DEFAULT_FONT_FAMILY.lower(), DEFAULT_FONT_SIZE))
    if known is not None:
        return known
    return max(
        math.trunc(get_char_size("0", DEFAULT_FONT_SIZE, DEFAULT_FONT_FAMILY)), 1
    )


def font_path(font_family: str, bold: bool = False) -> str | None:
    """
    The file a family is measured from, or ``None`` when it is not installed.

    ``None`` does not mean the sizing is wrong: a font excelipy carries the
    widths of is measured exactly without being installed, and
    :func:`font_measurement` says which of the two is happening.

    Examples:
        >>> font_path("No Such Font Is Installed") is None
        True
    """
    return _measuring_file(font_family, bold)


def clear_font_caches() -> None:
    """
    Forget every font this process has resolved and every width measured from
    it.

    Measurements are cached hard, since a table measures the same handful of
    characters over and over. Anything that changes what a font resolves to -
    installing one, or :data:`NO_SYSTEM_FONTS_ENV` - therefore has to say so.

    Examples:
        >>> clear_font_caches()
    """
    for cache in (
        _resolve_font,
        _fc_match,
        _carried,
        _gdi_faces,
        _gdi_widths,
        _load_font,
        get_char_size,
        _kern_px,
        _line_px,
    ):
        cache.cache_clear()
    _substituted.clear()


def font_measurement(font_family: str, bold: bool = False) -> str:
    """
    How a family is being measured.

    ``installed`` from a file of that family, ``carried`` from the widths
    excelipy carries for it, or ``stand-in`` from another font altogether.
    Only the last is a problem, and worth asserting on wherever reports are
    generated unattended - it is the one that lays a sheet out to the widths
    of a font nobody opening it has.

    Examples:
        >>> font_measurement("Calibri") in ("installed", "carried")
        True
        >>> font_measurement("No Such Font Is Installed")
        'stand-in'
    """
    if _resolve_font(font_family, bold) is not None:
        return "installed"
    if _carried(font_family, bold) is not None:
        return "carried"
    # A family installed without its bold cut is measured in the regular one
    return "installed" if _measuring_file(font_family, bold) else "stand-in"


def _column_px(size: float) -> float:
    """
    The pixels Excel gives a column of ``size`` units, by its own conversion.

    Examples:
        >>> _column_px(0)
        0.0
    """
    digit = _max_digit_px()
    return float(math.trunc(((256 * size + math.trunc(128 / digit)) / 256) * digit))


def _px_to_excel(px: float) -> int:
    """
    Column units needed to show ``px`` pixels of text, Excel's own formula
    plus :data:`PADDING_DEFAULT` units of breathing room.
    """
    return math.ceil((px + EXCEL_PADDING_PX) / _max_digit_px()) + PADDING_DEFAULT


def _raw_px(text: str, font_family: str, bold: bool) -> float:
    """Width of ``text`` as laid out at :data:`MEASURE_PX`."""
    return _load_font(font_family, bold).getlength(text)


def _measured_px(raw: float, font_size: int) -> float:
    """What a width measured at :data:`MEASURE_PX` comes to at ``font_size``."""
    return raw * font_size * PX_PER_POINT / MEASURE_PX


@lru_cache
def get_char_size(
    char: str,
    font_size: int,
    font_family: str,
    bold: bool = False,
) -> int | float:
    drawn = _gdi_widths(font_family, font_size, bold)
    if drawn is not None:
        return drawn.get(char, max(drawn.values()))
    carried = _carried(font_family, bold)
    if carried is not None:
        return carried.px(carried.advance(char), font_size)
    return _measured_px(_raw_px(char, font_family, bold), font_size)


@lru_cache(maxsize=1 << 16)
def _kern_px(
    pair: str,
    font_size: int,
    font_family: str,
    bold: bool = False,
) -> float:
    """
    What laying out two characters together takes off their two advances.

    A line is exactly its characters' advances plus the kerning between each
    neighbouring pair, so caching the pairs - of which text uses few - measures
    a line exactly without laying one out, which costs several times as much.
    Windows draws a cell without kerning, so a font Excel's widths are carried
    for has none.
    """
    if _gdi_widths(font_family, font_size, bold) is not None:
        return 0.0
    carried = _carried(font_family, bold)
    if carried is not None:
        return carried.px(carried.kern(pair), font_size)
    joined = _raw_px(pair, font_family, bold)
    apart = _raw_px(pair[0], font_family, bold) + _raw_px(pair[1], font_family, bold)
    return _measured_px(joined - apart, font_size)


@lru_cache(maxsize=1 << 16)
def _line_px(
    line: str,
    font_size: int,
    font_family: str,
    bold: bool = False,
) -> float:
    """
    Width of one line with no breaks in it.

    Cached because the same text is measured over and over: the words wrapping
    walks through, and the repeated values a column of a table tends to hold.
    """
    total = 0.0
    previous = ""
    for char in line:
        total += get_char_size(char, font_size, font_family, bold)
        if previous:
            total += _kern_px(previous + char, font_size, font_family, bold)
        previous = char
    return total


def _append_px(
    tail: str,
    addition: str,
    font_size: int,
    font_family: str,
    bold: bool = False,
) -> float:
    """
    What ``addition`` adds to a line ending in ``tail``.

    Adding a piece at a time and keeping the running width is what makes
    wrapping cost one pass over the text rather than one over every line.
    """
    if not addition:
        return 0.0
    kerned = (
        _kern_px(tail[-1] + addition[0], font_size, font_family, bold) if tail else 0.0
    )
    return kerned + _line_px(addition, font_size, font_family, bold)


def get_text_px(
    text: str,
    font_size: int | None = None,
    font_family: str | None = None,
    bold: bool = False,
) -> float:
    """
    Width of the widest line of ``text``, in pixels.

    A line is its characters' advances plus the kerning between neighbouring
    pairs, both cached: dropping the kerning reads several pixels over a line
    of text - enough to wrap one that fits - and laying the line out instead
    costs several times as much for the same answer.

    Examples:
        >>> get_text_px("wide line\\nshort") == get_text_px("wide line")
        True
        >>> get_text_px("")
        0.0
    """
    family = font_family or DEFAULT_FONT_FAMILY
    size = font_size or DEFAULT_FONT_SIZE
    return max(_line_px(line, size, family, bold) for line in str(text).split("\n"))


def get_text_size(
    text: str,
    font_size: int | None = None,
    font_family: str | None = None,
    bold: bool = False,
) -> int:
    return _px_to_excel(get_text_px(text, font_size, font_family, bold))


def _excel_to_px(size: float, filtered: bool = False, padded: bool = True) -> float:
    """
    How many pixels of text a column (or merged span) of ``size`` fits.

    A column is a fixed width in pixels - ``size`` digits of the default font,
    less the filter button if the cell carries one. A cell in a larger font
    fits less of it, which is why text is measured in its own font and the
    column in the default one.

    The pixels come from Excel's own conversion, which works in whole digits.
    Reading a column back through a fractional digit makes it some 6% wider
    than Excel draws it, and text Excel wraps then fits.

    Text measured by the widths Excel draws gets all ``size`` digits, which is
    how Excel wraps it. Text measured any other way is ``padded``: it gives up
    the 5 pixels Excel keeps around a cell's text as well, since its widths
    come out short of what Excel draws as often as not.

    Examples:
        >>> _excel_to_px(_px_to_excel(83.0)) >= 83.0
        True
        >>> _excel_to_px(20, filtered=True) < _excel_to_px(20)
        True
        >>> _excel_to_px(80, padded=False)
        560.0
    """
    padding = EXCEL_PADDING_PX if padded else 0
    taken = padding + (FILTER_BUTTON_PX if filtered else 0)
    return max(_column_px(size) - taken, 0.0)


def _text_room(
    size: float,
    filtered: bool,
    font_size: int | None,
    font_family: str | None,
    bold: bool,
) -> float:
    """The pixels a column of ``size`` gives text in this font to wrap in."""
    drawn = _gdi_widths(
        font_family or DEFAULT_FONT_FAMILY, font_size or DEFAULT_FONT_SIZE, bold
    )
    return _excel_to_px(size, filtered, padded=drawn is None)


def _break_chunks(word: str) -> list[str]:
    """
    The pieces a word can be broken into, each keeping the dash it ends on.

    Excel treats a dash as a place a line may end, so a hyphenated token is
    laid out a chunk at a time rather than cut wherever the room runs out.

    Examples:
        >>> _break_chunks("one-unbroken-token")
        ['one-', 'unbroken-', 'token']
        >>> _break_chunks("plain")
        ['plain']
    """
    chunks: list[str] = []
    current = ""
    for char in word:
        current += char
        if char in BREAK_AFTER_CHARS:
            chunks.append(current)
            current = ""
    if current:
        chunks.append(current)
    return chunks or [""]


def _longest_prefix(
    word: str,
    available_px: float,
    font_size: int,
    font_family: str,
    bold: bool = False,
) -> int:
    """
    How much of ``word`` fits on an empty line, at least one character.

    Examples:
        >>> _longest_prefix("xxxxxxxx", 0, 11, "Calibri")
        1
        >>> _longest_prefix("fits", 10_000, 11, "Calibri")
        4
    """
    used = 0.0
    tail = ""
    for taken, char in enumerate(word):
        used += _append_px(tail, char, font_size, font_family, bold)
        if taken and used > available_px:
            return taken
        tail = char
    return max(len(word), 1)


def _count_paragraph_lines(
    paragraph: str,
    available_px: float,
    font_size: int,
    font_family: str,
    bold: bool = False,
) -> int:
    """Lines one run of text without newlines takes, wrapped Excel's way."""
    lines = 1
    used = 0.0
    tail = ""
    for word in paragraph.split(" "):
        for idx, chunk in enumerate(_break_chunks(word)):
            # A word starts after a space; a chunk of one carries straight on
            piece = f" {chunk}" if used and idx == 0 else chunk
            width = _append_px(tail, piece, font_size, font_family, bold)
            if used + width <= available_px:
                used += width
                tail = piece[-1:] or tail
                continue
            if used:
                lines += 1
                used, tail = 0.0, ""
                width = _line_px(chunk, font_size, font_family, bold)
            if width <= available_px:
                used, tail = width, chunk[-1:]
                continue
            # Wider than a whole line on its own: Excel breaks it mid-chunk
            rest = chunk
            while True:
                width = _line_px(rest, font_size, font_family, bold)
                if width <= available_px:
                    break
                rest = rest[
                    _longest_prefix(rest, available_px, font_size, font_family, bold) :
                ]
                lines += 1
            used, tail = width, rest[-1:]
    return lines


def count_lines(
    text: str,
    available_px: float,
    font_size: int | None = None,
    font_family: str | None = None,
    bold: bool = False,
) -> int:
    """
    Lines Excel needs to draw ``text`` wrapped inside ``available_px`` pixels.

    Mirrors how Excel wraps: explicit newlines always break, words break on
    spaces, and a word only breaks mid-word when it is wider than the whole
    line on its own. Each candidate line is measured whole, since a line is
    narrower than its characters measured one by one.

    A line holds what fits ``available_px`` to the pixel: measured by the
    widths Excel draws, that is exactly where Excel breaks it.

    Examples:
        >>> count_lines("a b", 1000)
        1
        >>> count_lines("one two three", 0)
        1
        >>> count_lines("hello\\nworld", 1000)
        2
    """
    text = str(text)
    if available_px <= 0:
        return 1
    family = font_family or DEFAULT_FONT_FAMILY
    size = font_size or DEFAULT_FONT_SIZE
    return sum(
        _count_paragraph_lines(paragraph, available_px, size, family, bold)
        for paragraph in text.split("\n")
    )


def get_row_height(lines: int, font_size: int | None) -> float:
    return max(
        DEFAULT_ROW_HEIGHT,
        (font_size or DEFAULT_FONT_SIZE) * DEFAULT_LINE_SPACING * lines,
    )


def _kept_height(height: float) -> float:
    """
    ``height``, moved off the sheet's default height so it is written at all.

    xlsxwriter leaves a row whose height equals the default exactly out of the
    file, as if it had never been set. Excel then sizes the row itself when the
    file opens, and on wrapped text that nearly fills its column it adds an
    empty second line - so a single line of text at its default height is asked
    for one pixel (0.75pt) taller, which is written.

    Examples:
        >>> _kept_height(DEFAULT_ROW_HEIGHT)
        15.75
        >>> _kept_height(25.2)
        25.2
    """
    if height == DEFAULT_ROW_HEIGHT:
        return DEFAULT_ROW_HEIGHT + 0.75
    return height


def _maybe_format(text: float | int | str, num_format: str | None) -> str:
    """
    Examples:
        >>> _maybe_format(1.2321, None)
        '1.2321'
        >>> _maybe_format(0.1 + 0.2, None)
        '0.3'
        >>> _maybe_format(1.2321, ",.2f")
        '1.23'
        >>> _maybe_format(1.2321, ",d")
        '1'
        >>> _maybe_format(20000, ",d")
        '20,000'
        >>> _maybe_format("text", ".2f")
        'text'
    """
    if num_format is None:
        if isinstance(text, float):
            # Excel's "General" shows ~11 significant digits, not float repr
            return f"{text:.11g}"
        return str(text)
    clz = int
    if "." in str(text) or "f" in num_format:
        clz = float
    if "d" in num_format:
        clz = int
    try:
        return format(clz(text), num_format)
    except Exception:
        return str(text)


def _display_text(value: Any, style: Style) -> str:
    """
    The text Excel actually renders for ``value``, used for every measurement.

    Measuring the raw value instead of the rendered one is what makes a
    formatted column look like it overflows: a ratio written as
    ``0.0714285714285714`` is three times wider than the ``7.14%`` the sheet
    shows, so the column is sized (and the row wrapped) for text nobody sees.

    Examples:
        >>> _display_text(0.0714285714285714, Style(numeric_format=".2%"))
        '7.14%'
        >>> _display_text(None, Style())
        ''
        >>> _display_text(float("nan"), Style())
        ''
        >>> _display_text(pd.NaT, Style(numeric_format="%Y"))
        ''
        >>> _display_text(True, Style())
        'TRUE'
        >>> _display_text(datetime.date(2026, 1, 23), Style(numeric_format="%d - %B"))
        '23 - January'
        >>> _display_text("plain", Style())
        'plain'
    """
    if value is None or value is pd.NaT or value is pd.NA:
        return ""
    if isinstance(value, float) and math.isnan(value):
        return ""
    if isinstance(value, (datetime.datetime, datetime.date, pd.Timestamp)):
        return _display_date(value, style.numeric_format)
    if isinstance(value, bool):
        return str(value).upper()
    return _maybe_format(value, style.numeric_format)


def _display_date(
    value: datetime.datetime | datetime.date,
    num_format: str | None,
) -> str:
    """
    Rendered width of a date cell.

    Python formats are applied directly. An Excel pattern is used as its own
    proxy, since ``dd/mm/yyyy`` is as wide as the date it renders.

    Examples:
        >>> _display_date(datetime.date(2026, 1, 23), None)
        '2026-01-23'
        >>> _display_date(datetime.date(2026, 1, 23), "dd/mm/yyyy")
        'dd/mm/yyyy'
    """
    if num_format:
        if "%" in num_format:
            try:
                return value.strftime(num_format)
            except (ValueError, TypeError):  # pragma: no cover - platform specific
                return str(value)
        return num_format
    return (
        value.isoformat(sep=" ")
        if isinstance(value, datetime.datetime)
        else value.isoformat()
    )


class _Measure(NamedTuple):
    """A measured cell: what it shows, how wide that is, and how it is drawn."""

    text: str
    size: int
    font_size: int | None
    font_family: str | None
    wraps: bool
    bold: bool = False


def _fit_row(
    worksheet: Worksheet,
    row: int,
    measure: _Measure,
    available_size: int,
    filtered: bool = False,
) -> None:
    """
    Set the height a wrapped cell needs, growing the row but never shrinking it.

    Every wrapped row is given an explicit height, one line included. Left
    without one, Excel picks the height itself, and on text that nearly fills
    its column it reserves a second line it then draws nothing on - the empty
    band under a single line of text.

    Heights are kept per worksheet, so a later table (or a narrower column
    further along the row) cannot take away a height another cell needed.
    """
    if not measure.wraps:
        # Drawn on one line whatever it holds, so the row is not ours to size
        return
    lines = 1
    if "\n" in measure.text or measure.size > available_size:
        lines = count_lines(
            measure.text,
            _text_room(
                available_size,
                filtered,
                measure.font_size,
                measure.font_family,
                measure.bold,
            ),
            measure.font_size,
            measure.font_family,
            measure.bold,
        )
    height = _kept_height(get_row_height(lines, measure.font_size))
    heights = getattr(worksheet, ROW_CACHE_NAME, None)
    if heights is None:
        heights = {}
        setattr(worksheet, ROW_CACHE_NAME, heights)
    if height > heights.get(row, 0.0):
        heights[row] = height
        worksheet.set_row(row, height)


def write_table(
    workbook: Workbook,
    worksheet: Worksheet,
    component: Table,
    default_style: Style,
    origin: tuple[int, int] = (0, 0),
) -> tuple[int, int]:
    """
    Examples:
        >>> n = 30_000
        >>> data = pd.DataFrame({"A": [1, 2, 3] * n, "B": [4, "ha" * 50, 6] * n, "C": [4, 5, 6] * n})
        >>> long_text = "This is an avocado toast" * 3
        >>> data.rename(columns={"A": long_text, "B": long_text}, inplace=True)
        >>> origin = (0, 0)
        >>> default_style = Style(align="center", valign="vcenter")
        >>> row_style = {1: Style(font_size=14)}
        >>> component = Table(data=data, row_style=row_style, min_col_size=10, max_col_size=20, wrap_header=True)
        >>> import xlsxwriter
        >>> workbook = xlsxwriter.Workbook("output.xlsx")
        >>> worksheet = workbook.add_worksheet()
        >>> _ = write_table(workbook, worksheet, component, default_style)
        >>> workbook.close()
    """
    x_size = component.data.shape[1]
    y_size = component.data.shape[0] + 1

    df_columns = list(component.data.columns)
    df_rows = component.data.values.tolist()

    header_size_cache: dict[int, _Measure] = {}
    body_size_cache: dict[int, dict[int, _Measure]] = defaultdict(dict)
    biggest_body: dict[int, int] = defaultdict(lambda: 0)

    base_column_range = [(idx, idx) for idx in range(len(df_columns))]
    column_ranges = list(base_column_range)
    # =============================== Write headers ================================
    prev = None
    prev_format = None
    min_idx = 0
    for col_idx, cur_col in enumerate(df_columns):
        header_style = merge_styles(
            DEFAULT_HEADER_STYLE if component.default_style else None,
            default_style,
            component.style,
            component.header_style.get(cur_col),
            Style(text_wrap=True) if component.wrap_header else None,
        )
        header_format = process_style(workbook, [header_style])
        worksheet.write(origin[1], origin[0] + col_idx, cur_col, header_format)
        if component.merge_equal_headers:
            last_idx = len(df_columns) - 1
            group_ends = prev is not None and (cur_col != prev or col_idx == last_idx)
            end_idx = (
                col_idx if (col_idx == last_idx and cur_col == prev) else col_idx - 1
            )
            if group_ends:
                if end_idx > min_idx:
                    worksheet.merge_range(
                        first_row=origin[1],
                        first_col=origin[0] + min_idx,
                        last_row=origin[1],
                        last_col=origin[0] + end_idx,
                        data=prev,
                        cell_format=prev_format,
                    )
                    for _idx in range(min_idx, end_idx + 1):
                        column_ranges.remove((_idx, _idx))
                    column_ranges.append((min_idx, end_idx))
                    column_ranges.sort(key=lambda x: x[0])
                min_idx = col_idx
            prev = cur_col
            prev_format = header_format
        if component.auto_size:
            header_size_cache[col_idx] = _Measure(
                text=str(cur_col),
                size=get_text_size(
                    cur_col,
                    header_style.font_size,
                    header_style.font_family,
                    bool(header_style.bold),
                ),
                font_size=header_style.font_size,
                font_family=header_style.font_family,
                wraps=bool(header_style.text_wrap),
                bold=bool(header_style.bold),
            )

    # =============================== Header filters ===============================
    actually_merged = set(base_column_range) != set(column_ranges)
    if component.header_filters and not actually_merged:
        worksheet.autofilter(
            origin[1],
            origin[0],
            origin[1],
            origin[0] + len(list(component.data.columns)) - 1,
        )

    # ================================= Write body =================================
    for col_idx, col in enumerate(df_columns):
        base_style = merge_styles(
            DEFAULT_BODY_STYLE if component.default_style else None,
            default_style,
            component.style,
            component.body_style,
            _static_col_style(component, col, col_idx),
            Style(text_wrap=True) if component.wrap_header else None,
        )
        _maybe = Style | StyleFunc | None
        maybe_func_col_style: _maybe = component.column_style.get(col)
        maybe_func_idx_col_style: _maybe = component.idx_column_style.get(col_idx)
        maybe_func_style = maybe_func_idx_col_style or maybe_func_col_style
        style_func: StyleFunc | None = None
        if callable(maybe_func_style):
            style_func: StyleFunc = cast(StyleFunc, maybe_func_style)
        for row_idx, row in enumerate(df_rows):
            cell = row[col_idx]
            row_style = component.row_style.get(row_idx)
            merged_style = (
                base_style.merge(row_style) if row_style is not None else base_style
            )
            url = None
            if isinstance(cell, Link):
                url = cell.url
                cell = cell.text
            if merged_style.fill_na is not None and pd.isna(cell):
                cell = merged_style.fill_na
                merged_style = merged_style.model_copy(update=dict(numeric_format=None))
            if merged_style.fill_zero is not None and cell == 0:
                cell = merged_style.fill_zero
                merged_style = merged_style.model_copy(update=dict(numeric_format=None))
            if merged_style.fill_inf is not None and cell in (np.inf, -np.inf):
                cell = merged_style.fill_inf
                merged_style = merged_style.model_copy(update=dict(numeric_format=None))
            if style_func:
                dyn_style = (
                    style_func(row)
                    if getattr(style_func, ROW_WISE_ARG, False)
                    else style_func(cell)
                )
                merged_style = merged_style.merge(dyn_style)
            if (row_style := component.row_style.get(row_idx)) is not None:
                merged_style = merged_style.merge(row_style)
            current_format = process_style(workbook, [merged_style])

            if component.auto_size:
                shown = _display_text(cell, merged_style)
                cur_txt_size = get_text_size(
                    shown,
                    merged_style.font_size,
                    merged_style.font_family,
                    bool(merged_style.bold),
                )
                biggest_body[col_idx] = max(cur_txt_size, biggest_body[col_idx])
                if merged_style.text_wrap:
                    # Only wrapped cells can grow a row
                    body_size_cache[col_idx][row_idx] = _Measure(
                        text=shown,
                        size=cur_txt_size,
                        font_size=merged_style.font_size,
                        font_family=merged_style.font_family,
                        wraps=True,
                        bold=bool(merged_style.bold),
                    )

            if url is None:
                worksheet.write(
                    origin[1] + row_idx + 1,
                    origin[0] + col_idx,
                    cell,
                    current_format,
                )
            else:
                worksheet.write_url(
                    origin[1] + row_idx + 1,
                    origin[0] + col_idx,
                    url,
                    current_format,
                    cell,
                )

    # =============================== Auto Set Width ===============================
    if component.auto_size:
        col_sizes = getattr(worksheet, COL_CACHE_NAME, None) or defaultdict(lambda: 0)
        # Compare cache to body
        for col_idx, text_size in biggest_body.items():
            col_sizes[origin[0] + col_idx] = max(
                text_size,
                col_sizes[origin[0] + col_idx],
            )
        # Compare cache to header (considering merged spans)
        for beg, end in column_ranges:
            text_size = header_size_cache[beg].size
            cur_body_sizes = [
                col_sizes[origin[0] + col_idx] for col_idx in range(beg, end + 1)
            ]
            num_cols = end - beg + 1
            total_size = sum(cur_body_sizes)
            diff = text_size - total_size
            if diff > 0:
                to_increase = diff // num_cols
                for col_idx in range(beg, end + 1):
                    col_sizes[origin[0] + col_idx] += to_increase
        # Hard set sizes
        for col, width in component.column_width.items():
            idxs = [i for i, c in enumerate(df_columns) if col == c]
            for idx in idxs:
                col_sizes[origin[0] + idx] = width
        # apply constraints
        for sheet_idx, text_size in col_sizes.items():
            if component.min_col_size and text_size < component.min_col_size:
                text_size = component.min_col_size
            if component.max_col_size and text_size > component.max_col_size:
                text_size = component.max_col_size
            col_sizes[sheet_idx] = text_size
            worksheet.set_column(sheet_idx, sheet_idx, col_sizes[sheet_idx])
        setattr(worksheet, COL_CACHE_NAME, col_sizes)
        # row wrap headers
        for beg, end in column_ranges:
            measure = header_size_cache[beg]
            span_size = sum(
                col_sizes[origin[0] + col_idx] for col_idx in range(beg, end + 1)
            )
            _fit_row(
                worksheet,
                origin[1],
                measure,
                span_size,
                filtered=component.header_filters and not actually_merged,
            )
        # row wrap body
        for col, rows in body_size_cache.items():
            col_size = col_sizes[origin[0] + col]
            for row_idx, measure in rows.items():
                _fit_row(worksheet, origin[1] + row_idx + 1, measure, col_size)

    return x_size, y_size
