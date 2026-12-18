import contextlib
import io
import json
import logging
import math
import os
import random
import re
import string
import zipfile
from pathlib import Path

import pandas as pd
import pytest
import xlsxwriter

import excelipy as ep
import excelipy.writers.table as table
from excelipy.writers.table import (
    DEFAULT_FONT_SIZE,
    DEFAULT_LINE_SPACING,
    NO_SYSTEM_FONTS_ENV,
    PADDING_DEFAULT,
    _break_chunks,
    _excel_to_px,
    _font_candidates,
    _gdi_widths,
    _line_px,
    _max_digit_px,
    _text_room,
    count_lines,
    get_char_size,
    get_row_height,
    get_text_px,
    get_text_size,
    write_table,
)


def _measured_as_itself(family: str) -> bool:
    """
    Whether this font is measured in its own metrics rather than a stand-in's.

    Installed or carried both count: the carried widths are the font's own, so
    a test that needs a font to mean anything means as much either way.
    """
    return ep.font_measurement(family) != "stand-in"


@contextlib.contextmanager
def no_system_fonts():
    """
    Measure as a machine with no fonts of its own does - a bare container.

    The same switch reproduces a Linux report on a workstation, which is the
    only way to see what a server writes without being on one.
    """
    os.environ[NO_SYSTEM_FONTS_ENV] = "1"
    ep.clear_font_caches()
    try:
        yield
    finally:
        os.environ.pop(NO_SYSTEM_FONTS_ENV, None)
        ep.clear_font_caches()


def lines(heights: dict[int, float], row: int, font_size: int | None = None) -> int:
    """The line count a written row height stands for."""
    height = heights.get(row)
    if height is None:
        return 1
    return round(height / ((font_size or DEFAULT_FONT_SIZE) * DEFAULT_LINE_SPACING))


def write(table: ep.Table, style: ep.Style | None = None) -> tuple[dict, dict]:
    """Write a table to a throwaway workbook, returning its column widths and row heights."""
    workbook = xlsxwriter.Workbook(io.BytesIO())
    worksheet = workbook.add_worksheet()
    heights: dict[int, float] = {}
    original = worksheet.set_row

    def set_row(row, height, *args, **kwargs):
        heights[row] = height
        return original(row, height, *args, **kwargs)

    worksheet.set_row = set_row
    write_table(workbook, worksheet, table, style or ep.Style())
    widths = dict(getattr(worksheet, "_excelipy_col_sizes"))
    workbook.close()
    return widths, heights


@pytest.fixture
def percent_df() -> pd.DataFrame:
    return pd.DataFrame(
        {
            "ratio": [0.0714285714285714, 0.021818181818, 0.0559, 0.000344],
        }
    )


def test_row_height_follows_the_formatted_value(percent_df: pd.DataFrame):
    """A ratio shown as ``7.14%`` must not be sized as ``0.0714285714285714``."""
    widths, heights = write(
        ep.Table(
            data=percent_df,
            wrap_header=True,
            max_col_size=18,
            column_style={"ratio": ep.Style(numeric_format=".2%")},
        )
    )
    # Sized for "7.14%", not for the 0.0714285714285714 behind it
    assert widths[0] == get_text_size("7.14%")
    assert all(lines(heights, row) == 1 for row in range(1, 5))


def test_long_text_still_wraps():
    text = "a sentence long enough that no sensible column can hold it in one line"
    _, heights = write(
        ep.Table(
            data=pd.DataFrame({"col": [text]}),
            wrap_header=True,
            max_col_size=20,
        )
    )
    lines = count_lines(text, _excel_to_px(20))
    assert lines > 1
    assert heights[1] == pytest.approx(get_row_height(lines, None))


def test_auto_sized_column_never_wraps_its_own_text():
    """The invariant behind auto sizing: a column fits the text it was measured from."""
    random.seed(7)
    alphabet = string.ascii_letters + string.digits + " .-()%"
    for _ in range(200):
        text = "".join(random.choice(alphabet) for _ in range(random.randint(1, 80)))
        assert count_lines(text, _excel_to_px(get_text_size(text))) == 1


def test_column_narrower_than_the_padded_measure_stays_on_one_line():
    """
    Auto width adds breathing room on top of what the text needs, so a column
    trimmed back by that padding still holds the text on one line.
    """
    text = "some short text"
    width = get_text_size(text) - PADDING_DEFAULT
    assert count_lines(text, _excel_to_px(width)) == 1
    _, heights = write(
        ep.Table(
            data=pd.DataFrame({"col": [text]}),
            wrap_header=True,
            column_width={"col": width},
        )
    )
    assert lines(heights, 1) == 1


def test_embedded_newlines_grow_the_row_even_when_the_text_fits():
    """A cell that fits across is still two lines tall if it carries a break."""
    _, heights = write(
        ep.Table(
            data=pd.DataFrame({"col": ["first\nsecond"]}),
            wrap_header=True,
            max_col_size=40,
        )
    )
    assert heights[1] == pytest.approx(get_row_height(2, None))


def test_multiline_text_is_sized_by_its_widest_line():
    widths, _ = write(
        ep.Table(
            data=pd.DataFrame({"col": ["a much wider first line\nshort"]}),
            wrap_header=True,
        )
    )
    assert widths[0] == get_text_size("a much wider first line")


def test_bigger_fonts_need_more_lines_in_the_same_column():
    """A column is a fixed width, so a larger font fits less of it per line."""
    text = "a sentence long enough that no sensible column can hold it on one line"
    per_size = {}
    for size in (8, 11, 18):
        _, heights = write(
            ep.Table(
                data=pd.DataFrame({"col": [text]}),
                wrap_header=True,
                max_col_size=30,
                body_style=ep.Style(font_size=size),
            )
        )
        per_size[size] = lines(heights, 1, size)
    assert per_size[8] <= per_size[11] < per_size[18]


def test_the_column_unit_is_the_width_excel_draws_a_digit():
    """
    Excel's unit for Calibri 11 is 7 pixels, and columns are sized and read
    back through it. It has to be 7 on every machine, whatever fonts that
    machine has: the unit belongs to the workbook, and a box measuring its own
    stand-in at 8.5 gives every column a seventh more room than Excel does -
    which is the line of wrapped text a server-generated report comes out
    clipping. This used to skip itself on exactly the machines that got it
    wrong.
    """
    assert _max_digit_px() == 7
    # Excel's own conversion, for a column of 20 units
    assert _excel_to_px(20) == 135
    with no_system_fonts():
        assert ep.font_path("Calibri") is None, "the stand-in has to be in play"
        assert _max_digit_px() == 7, "the unit moved with the fonts installed here"
        assert _excel_to_px(20) == 135
    assert 7 <= get_text_px("0") < 8


def test_wrapping_a_cell_costs_one_pass_over_its_text():
    """
    Wrapping keeps a running width instead of measuring each candidate line, so
    twice the text costs twice the measuring, not four times. Counted in calls
    rather than seconds, which a loaded machine would make meaningless.
    """
    room = _excel_to_px(20)
    words = "alpha beta gamma delta epsilon campaign video segment loop message"

    def measurements(repeats: int) -> int:
        _line_px.cache_clear()
        count_lines(" ".join([words] * repeats), room)
        info = _line_px.cache_info()
        return info.hits + info.misses

    one, eight = measurements(1), measurements(8)
    assert eight < one * 8 * 2, f"{one} -> {eight} for eight times the text"


def test_hyphenated_token_breaks_after_its_dashes():
    """Excel ends a line on a dash rather than cutting a word wherever it likes."""
    token = "one-unbroken-token-far-too-long-for-any-of-these-columns-to-hold-it"
    room = _excel_to_px(20)

    packed: list[str] = [""]
    for chunk in _break_chunks(token):
        if get_text_px(packed[-1] + chunk) <= room:
            packed[-1] += chunk
        else:
            packed.append(chunk)

    assert len(packed) > 1, "pick a narrower column: this has to wrap to mean anything"
    assert all(line.endswith("-") for line in packed[:-1])
    assert count_lines(token, room) == len(packed)


def test_fonts_are_looked_for_under_the_names_they_are_installed_as():
    """
    Windows abbreviates its font files and a Linux box carries substitutes, so
    a family whose file is named after it is the exception, not the rule. Miss
    the real name and Pillow quietly measures a stand-in instead.
    """
    assert "times.ttf" in _font_candidates("Times New Roman")
    assert "cour.ttf" in _font_candidates("Courier New")
    assert "trebuc.ttf" in _font_candidates("Trebuchet MS")
    assert "arial.ttf" in _font_candidates("Arial")
    assert "LiberationSerif-Regular.ttf" in _font_candidates("Times New Roman")
    assert "Carlito-Regular.ttf" in _font_candidates("Calibri")


def test_a_font_that_is_not_installed_falls_back_to_a_stand_in():
    """
    Nothing is measured against Excel in that case, but the stand-in still has
    to scale with the font size - measuring every size alike would put a large
    font's text in a row sized for a small one.
    """
    missing = "No Such Font Is Installed"
    assert not _measured_as_itself(missing)
    small = get_text_px("some text", 8, missing)
    large = get_text_px("some text", 24, missing)
    assert 0 < small < large


def test_three_fonts_in_one_column_wrap_three_different_ways():
    """Each is measured in its own metrics, so each takes its own line count."""
    families = ("Times New Roman", "Calibri", "Courier New")
    assert all(_measured_as_itself(family) for family in families)

    text = "the font decides where this wraps"
    room = _excel_to_px(15)
    counts = [count_lines(text, room, None, family) for family in families]

    # Narrowest to widest: a serif, the default, then a monospace
    assert counts == sorted(counts)
    assert counts[0] < counts[-1]


def test_text_is_measured_in_the_cell_font_not_the_default_one():
    """
    A column is a fixed width in pixels, set by the workbook's default font.
    Text in a wider font therefore wraps in a column the default font fits.
    """
    assert _measured_as_itself("Arial") and _measured_as_itself("Calibri")
    text = "wrapping depends on the font"

    width = next(
        size
        for size in range(1, 100)
        if count_lines(
            text, _text_room(size, False, None, "Calibri", False), None, "Calibri"
        )
        == 1
    )

    def rows_in(family: str) -> int:
        _, heights = write(
            ep.Table(
                data=pd.DataFrame({"col": [text]}),
                wrap_header=True,
                column_width={"col": width},
                style=ep.Style(font_family=family),
            )
        )
        return lines(heights, 1)

    assert rows_in("Calibri") == 1
    assert rows_in("Arial") > 1


def test_cells_that_cannot_wrap_do_not_grow_rows():
    long_text = "a very long piece of text that overflows its column by a lot"
    _, heights = write(
        ep.Table(
            data=pd.DataFrame({"col": [long_text]}),
            max_col_size=10,
            body_style=ep.Style(text_wrap=False),
        )
    )
    assert heights == {}  # nothing wraps, so no row is given a height at all


def test_row_heights_only_grow():
    """A second table sharing a row cannot shrink a height the first one needed."""
    workbook = xlsxwriter.Workbook(io.BytesIO())
    worksheet = workbook.add_worksheet()
    heights: dict[int, float] = {}
    original = worksheet.set_row
    worksheet.set_row = lambda row, height, *a, **k: (
        heights.__setitem__(row, height),
        original(row, height, *a, **k),
    )[1]

    tall = ep.Table(
        data=pd.DataFrame({"col": ["word " * 30]}),
        wrap_header=True,
        max_col_size=12,
    )
    short = ep.Table(
        data=pd.DataFrame({"other": ["tiny"]}),
        wrap_header=True,
        max_col_size=12,
    )
    write_table(workbook, worksheet, tall, ep.Style())
    grown = heights[1]
    write_table(workbook, worksheet, short, ep.Style(), origin=(1, 0))
    workbook.close()

    assert heights[1] == grown


def test_count_lines_wraps_on_words_and_newlines():
    width = _excel_to_px(get_text_size("hello world"))
    assert count_lines("hello world", width) == 1
    assert count_lines("hello world hello world", width) == 2
    assert count_lines("hello\nworld", width) == 2
    # A single word wider than the line is broken mid-word, as Excel does.
    # Whole characters have to land on one line or the next, so greedy packing
    # can cost one line over what the raw width would allow, but never more.
    narrow = _excel_to_px(get_text_size("x" * 20))
    ideal = math.ceil(get_text_px("x" * 200) / narrow)
    assert ideal <= count_lines("x" * 200, narrow) <= ideal + 1


def test_dates_and_missing_values_are_measured_as_shown():
    df = pd.DataFrame(
        {
            "when": pd.to_datetime(["2026-01-23", "2026-05-29"]),
            "what": ["ok", "also ok"],
        }
    )
    widths, heights = write(
        ep.Table(
            data=df,
            wrap_header=True,
            column_style={"when": ep.Style(numeric_format="%d - %B")},
        )
    )
    assert widths[0] <= get_text_size("23 - January")
    assert all(lines(heights, row) == 1 for row in (1, 2))


def written_rows(table: ep.Table) -> dict[int, float]:
    """
    Heights of the rows saved with a custom height, which is what Excel reads.

    What was passed to ``set_row`` is not enough: xlsxwriter leaves out a
    height it takes for the default, and Excel then sizes that row itself.
    """
    buffer = io.BytesIO()
    workbook = xlsxwriter.Workbook(buffer)
    worksheet = workbook.add_worksheet()
    write_table(workbook, worksheet, table, ep.Style())
    workbook.close()
    with zipfile.ZipFile(buffer) as archive:
        sheet = archive.read("xl/worksheets/sheet1.xml").decode()
    rows = (
        dict(re.findall(r'(\w+)="([^"]*)"', match.group(1)))
        for match in re.finditer(r"<row ([^>]*)>", sheet)
    )
    return {
        int(attrs["r"]) - 1: float(attrs["ht"])
        for attrs in rows
        if attrs.get("customHeight") == "1"
    }


@pytest.mark.parametrize("font_size", [8, 9, 10, 11])
def test_every_wrapped_row_is_saved_with_its_height(font_size: int):
    """
    A one-line row of a small font comes to the default 15pt, which xlsxwriter
    used to drop - leaving Excel to size it, with an empty second line under
    text that nearly fills its column.
    """
    text = "a sentence long enough that no sensible column can hold it in one line"
    rows = written_rows(
        ep.Table(
            data=pd.DataFrame({"col": ["one line", text]}),
            wrap_header=True,
            max_col_size=20,
            style=ep.Style(font_size=font_size),
        )
    )
    assert set(rows) == {0, 1, 2}, "a row was left for Excel to size"
    assert rows[2] > rows[1]


def test_text_that_fits_whole_near_the_edge_wraps():
    """
    Excel draws this sentence on two lines, though it measures 541 of the 555
    pixels its column holds: it wraps text that fits whole too, once the text
    comes near the edge.
    """
    assert _measured_as_itself("Arial")
    text = (
        "Lorem ipsum dolor sit amet consectetur adipiscing elit sed do eiusmod "
        "tempor incididunt ut labore test"
    )
    rows = written_rows(
        ep.Table(
            data=pd.DataFrame({"text": [text]}),
            wrap_header=True,
            column_width={"text": 80},
            style=ep.Style(font_family="Arial", font_size=9),
        )
    )
    assert 1 in rows and lines(rows, 1, 9) == 2


def test_a_line_holds_what_fits_it_to_the_pixel():
    """Measured as Excel draws it, a line breaks a pixel past its room, not before."""
    text = "hello world"
    width = get_text_px(text)
    assert count_lines(text, width) == 1
    assert count_lines(text, width - 1) == 2


def test_every_row_checked_in_excel_gets_the_lines_excel_drew():
    """
    Every cell in excel_verified_cells.json was opened in Excel and its lines
    counted by eye. Measured here, on any machine with or without the fonts,
    each row must come to the lines Excel drew.
    """
    cells = json.loads(
        (Path(__file__).parent / "excel_verified_cells.json").read_text(
            encoding="utf-8"
        )
    )

    def cell_lines(cell: dict) -> int:
        room = _text_room(
            cell["column_units"],
            cell["filtered"],
            cell["font_size"],
            cell["font_family"],
            cell["bold"],
        )
        return count_lines(
            cell["text"], room, cell["font_size"], cell["font_family"], cell["bold"]
        )

    rows = {(cell["sheet"], cell["row"]) for cell in cells}
    predicted = {
        row: max(cell_lines(c) for c in cells if (c["sheet"], c["row"]) == row)
        for row in rows
    }
    drawn = {(cell["sheet"], cell["row"]): cell["excel_row_lines"] for cell in cells}
    assert predicted == drawn


def test_a_url_excel_wraps_on_three_lines_is_given_three():
    """
    Excel draws a URL like this in three lines, where it used to be sized for
    two: its first two pieces come within a few pixels of the 555 the column
    holds.
    """
    assert _measured_as_itself("Arial")
    url = (
        "https://test.example.com/lorem-ipsum?dolor=sit&amet=consectetur"
        "&adipiscing=elit&tempor=incididunt-labore-et&dolore=&magna="
        "aliqua:ut:enim:ad:minim:veniam:quis-nostrud"
    )
    rows = written_rows(
        ep.Table(
            data=pd.DataFrame({"URL": [url]}),
            wrap_header=True,
            column_width={"URL": 80},
            style=ep.Style(font_family="Arial", font_size=9),
        )
    )
    assert 1 in rows and lines(rows, 1, 9) == 3


def test_a_size_excels_widths_are_not_carried_for_is_measured_by_the_font():
    """
    Excel's own widths are carried for the sizes reports are written in. Off
    those, a font is measured by its own widths and kerning - from its file
    where it is installed, carried where it is not - and the two agree.
    """
    assert _gdi_widths("Arial", 36, False) is not None
    assert _gdi_widths("Arial", 37, False) is None
    apart = get_char_size("A", 37, "Arial") + get_char_size("V", 37, "Arial")
    installed = get_text_px("AV", 37, "Arial")
    with no_system_fonts():
        carried = get_text_px("AV", 37, "Arial")
    assert installed < apart, "measured without the font's kerning"
    assert carried == pytest.approx(installed, abs=0.05)


def test_without_excels_widths_text_is_measured_by_the_font(
    monkeypatch: pytest.MonkeyPatch,
):
    """A broken install loses Excel's widths, not its sizing: the font's own take over."""
    monkeypatch.setattr(table, "GDI_WIDTHS_FILE", "missing.json.gz")
    ep.clear_font_caches()
    try:
        assert _gdi_widths("Calibri", 11, False) is None
        assert get_text_px("hello") != round(get_text_px("hello"))
    finally:
        monkeypatch.undo()
        ep.clear_font_caches()
    assert get_text_px("hello") == round(get_text_px("hello"))


def test_without_fontconfig_fonts_are_found_by_file_name_alone(
    monkeypatch: pytest.MonkeyPatch,
):
    """A machine with no fc-match is not asked to run it."""
    monkeypatch.setattr(table.shutil, "which", lambda name: None)
    table._fc_match.cache_clear()
    try:
        assert table._fc_match("Arial", False) is None
    finally:
        monkeypatch.undo()
        table._fc_match.cache_clear()


def test_fontconfig_is_tried_once_every_file_name_has_missed(
    monkeypatch: pytest.MonkeyPatch,
):
    """fontconfig's answer comes after the names a font is usually installed as."""
    monkeypatch.setattr(table, "_fc_match", lambda family, bold: "/fonts/found.ttf")
    files = list(table._font_files("Some Family", False))
    assert files[-1] == "/fonts/found.ttf"
    assert files[:-1] == list(_font_candidates("Some Family"))


def test_a_missing_font_is_warned_about_once(caplog: pytest.LogCaptureFixture):
    """A stand-in is reported the first time, not for every cell measured in it."""
    ep.clear_font_caches()
    with caplog.at_level(logging.WARNING, logger="excelipy"):
        table._report_substituted("No Such Font", False, carried=False)
        table._report_substituted("No Such Font", False, carried=False)
    ep.clear_font_caches()
    assert [r.levelno for r in caplog.records] == [logging.WARNING]


def test_a_default_font_with_no_known_digit_is_measured(
    monkeypatch: pytest.MonkeyPatch,
):
    """Measured in Excel's own widths, Calibri 11's digit is the documented 7."""
    monkeypatch.setattr(table, "EXCEL_DIGIT_PX", {})
    assert _max_digit_px() == 7


if __name__ == "__main__":
    pytest.main([__file__])
