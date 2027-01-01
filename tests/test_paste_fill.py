"""Paste Special options for copy_range and Fill Down, Right and Series."""

import datetime as dt
import zipfile
from pathlib import Path
from typing import Any

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils.datetime import MAC_EPOCH
from openpyxl.worksheet.worksheet import Worksheet

from tests.conftest import ToolCall

pytestmark = pytest.mark.anyio

BOOK = {"path": "paste.xlsx", "sheet": "Data"}
RED = PatternFill("solid", fgColor="FFFF0000")
GREEN = PatternFill("solid", fgColor="FF00FF00")


@pytest.fixture
def book(files: Path) -> Path:
    workbook = Workbook()
    sheet = workbook.worksheets[0]
    sheet.title = "Data"
    sheet["A1"] = dt.date(2026, 1, 31)
    sheet["A1"].number_format = "yyyy-mm-dd"
    sheet["A1"].fill = RED
    sheet["A2"] = "=C1*2"
    sheet["A2"].number_format = "0.00"
    sheet["A3"] = 5
    sheet["A3"].font = Font(bold=True)
    sheet["C1"] = 21
    path = files / "paste.xlsx"
    workbook.save(path)
    return path


def data(path: Path) -> Worksheet:
    return load_workbook(path)["Data"]


async def copy(call: ToolCall, **arguments: Any) -> dict[str, str]:
    return await call("copy_range", **BOOK, **arguments)


async def test_paste_values_gives_results_without_formatting(call: ToolCall, book: Path) -> None:
    await copy(call, range="A1:A3", at="E1", paste="values")
    sheet = data(book)
    assert [sheet.cell(row, 5).value for row in (1, 2, 3)] == [46053, 42, 5]
    assert all(sheet.cell(row, 5).number_format == "General" for row in (1, 2, 3))
    assert sheet["E1"].fill.fill_type is None


async def test_paste_values_keeps_errors_apart_from_text(call: ToolCall, book: Path) -> None:
    await call("write_range", **BOOK, at="G1", rows=[["=1/0"], ['="#DIV/0!"'], ["#N/A"]])
    workbook = load_workbook(book)
    workbook["Data"]["G3"].data_type = "e"
    workbook.save(book)
    await copy(call, range="G1:G3", at="H1", paste="values")
    sheet = data(book)
    pasted = [(sheet.cell(row, 8).value, sheet.cell(row, 8).data_type) for row in (1, 2, 3)]
    assert pasted == [("#DIV/0!", "e"), ("#DIV/0!", "s"), ("#N/A", "e")]


async def test_paste_formulas_keeps_formulas_and_leaves_formatting(
    call: ToolCall, book: Path
) -> None:
    await copy(call, range="A2", at="B2", paste="formulas")
    sheet = data(book)
    assert sheet["B2"].value == "=D1*2"
    assert sheet["B2"].number_format == "General"


async def test_paste_formats_copies_only_styles(call: ToolCall, book: Path) -> None:
    await call("write_range", **BOOK, at="E1", rows=[["keep"]])
    await copy(call, range="A1:A3", at="E1", paste="formats")
    sheet = data(book)
    assert sheet["E1"].value == "keep"
    assert sheet["E1"].fill.start_color.rgb == "FFFF0000"
    assert sheet["E1"].number_format == "yyyy-mm-dd"
    assert sheet["E3"].font.bold is True
    assert sheet["E2"].value is None


async def test_paste_all_still_copies_values_and_formats(call: ToolCall, book: Path) -> None:
    await copy(call, range="A1:A3", at="E1")
    sheet = data(book)
    assert sheet["E1"].value == dt.datetime(2026, 1, 31)
    assert sheet["E1"].fill.start_color.rgb == "FFFF0000"
    assert sheet["E2"].value == "=G1*2"


async def test_skip_blanks_leaves_destination_cells_alone(call: ToolCall, book: Path) -> None:
    workbook = load_workbook(book)
    sheet = workbook["Data"]
    sheet["A2"] = None
    sheet["A2"].fill = RED
    for row in (1, 2, 3):
        sheet.cell(row, 5, "old").fill = GREEN
    workbook.save(book)
    await copy(call, range="A1:A3", at="E1", skip_blanks=True)
    sheet = data(book)
    assert [sheet.cell(row, 5).value for row in (1, 2, 3)] == [dt.datetime(2026, 1, 31), "old", 5]
    assert sheet["E2"].fill.start_color.rgb == "FF00FF00"
    assert sheet["E1"].fill.start_color.rgb == "FFFF0000"

    await copy(call, range="A1:A3", at="E1")
    assert data(book)["E2"].value is None


async def test_transpose_swaps_rows_and_columns_and_formula_offsets(
    call: ToolCall, book: Path
) -> None:
    workbook = load_workbook(book)
    sheet = workbook["Data"]
    sheet["H1"], sheet["I1"], sheet["J1"] = 1, 2, 3
    sheet["H2"], sheet["I2"], sheet["J2"] = "=H1*2", "=I1*2", "=I2+J1"
    workbook.save(book)
    message = await copy(call, range="H1:J2", at="L5", transpose=True)
    assert message == {"sheet": "Data", "range": "L5:M7"}
    sheet = data(book)
    # Excel's result: a reference's offset (rows, columns) becomes (columns, rows).
    assert [[sheet.cell(row, col).value for col in (12, 13)] for row in (5, 6, 7)] == [
        [1, "=L5*2"],
        [2, "=L6*2"],
        [3, "=M6+L7"],
    ]


async def test_transposed_references_follow_excel(call: ToolCall, book: Path) -> None:
    await call("create_sheet", path="paste.xlsx", new_name="Other")
    formula = "=$C$1+C1+$C1+C$1+Other!B1+Other!$B2+SUM(C1:D2)+SUM($C1:D$2)"
    await call("write_range", **BOOK, at="M10", rows=[[formula]])
    await copy(call, range="M10", at="O20", transpose=True)
    # Recorded from Excel: relative references swap their offsets, any "$" reference stays.
    assert data(book)["O20"].value == (
        "=$C$1+F10+$C1+C$1+Other!F9+Other!$B2+SUM(F10:G11)+SUM($C1:D$2)"
    )


async def test_transposing_formulas_with_whole_lines_or_off_the_sheet_is_refused(
    call: ToolCall, call_error: ToolCall, book: Path
) -> None:
    await call("write_range", **BOOK, at="H1", rows=[["=SUM(C:C)"], ["=A1"]])
    message = await call_error("copy_range", **BOOK, range="H1", at="H4", transpose=True)
    assert "whole row or column" in message
    message = await call_error("copy_range", **BOOK, range="H2", at="A9", transpose=True)
    assert "off the sheet" in message


async def test_transposing_keeps_names_that_look_like_cells(call: ToolCall, book: Path) -> None:
    formula = "=A12345678+XFE1"  # both past the edge of the sheet
    await call("write_range", **BOOK, at="A1048576", rows=[[formula]])
    await call("copy_range", **BOOK, range="A1048576", at="B1", transpose=True)
    assert data(book)["B1"].value == formula


async def test_paste_values_of_uncalculable_formulas_is_refused(
    call: ToolCall, call_error: ToolCall, book: Path
) -> None:
    await call("write_range", **BOOK, at="H1", rows=[["=NOSUCHFUNCTION(1)"]])
    message = await call_error("copy_range", **BOOK, range="H1", at="H4", paste="values")
    assert "H1" in message and "recalculates" in message


async def test_paste_options_keep_the_array_formula_guard(call_error: ToolCall, book: Path) -> None:
    from openpyxl.worksheet.formula import ArrayFormula

    workbook = load_workbook(book)
    workbook["Data"]["H1"] = ArrayFormula("H1", "=C1*2")
    workbook.save(book)
    message = await call_error("copy_range", **BOOK, range="H1", at="H4")
    assert "array formula" in message


# -- fill ------------------------------------------------------------------------------------


async def fill(call: ToolCall, range: str, **transform: Any) -> dict[str, str]:
    return await call(
        "transform_range", **BOOK, range=range, transform={"operation": "fill", **transform}
    )


async def test_fill_down_repeats_the_first_row_with_formats(call: ToolCall, book: Path) -> None:
    workbook = load_workbook(book)
    sheet = workbook["Data"]
    sheet["J1"], sheet["K1"] = 5, "=J1*2"
    sheet["J1"].fill = sheet["K1"].fill = RED
    sheet["J3"] = "overwritten"
    workbook.save(book)
    assert await fill(call, "J1:K4", direction="down") == {"sheet": "Data", "range": "J1:K4"}
    sheet = data(book)
    assert [(sheet.cell(row, 10).value, sheet.cell(row, 11).value) for row in (2, 3, 4)] == [
        (5, "=J2*2"),
        (5, "=J3*2"),
        (5, "=J4*2"),
    ]
    assert sheet["K4"].fill.start_color.rgb == "FFFF0000"


async def test_fill_right_repeats_the_first_column(call: ToolCall, book: Path) -> None:
    await call("write_range", **BOOK, at="H1", rows=[[1], ["=H1+C1"]])
    await fill(call, "H1:K2", direction="right")
    sheet = data(book)
    assert [sheet.cell(1, col).value for col in range(8, 12)] == [1, 1, 1, 1]
    assert [sheet.cell(2, col).value for col in range(8, 12)] == [
        "=H1+C1",
        "=I1+D1",
        "=J1+E1",
        "=K1+F1",
    ]


@pytest.mark.parametrize(
    ("seed", "options", "expected"),
    [
        (1, {"series": "linear"}, [1, 2, 3, 4, 5]),
        (1, {"series": "linear", "step": 0.1}, [1, 1.1, 1.2, 1.3, 1.4]),
        (10, {"series": "linear", "step": -3, "stop": 0}, [10, 7, 4, 1]),
        (1, {"series": "linear", "step": 2, "stop": 7}, [1, 3, 5, 7]),
        (2, {"series": "growth", "step": 3, "stop": 100}, [2, 6, 18, 54]),
        (100, {"series": "growth", "step": 0.5}, [100, 50, 25, 12.5, 6.25]),
    ],
)
async def test_number_series(
    call: ToolCall, book: Path, seed: float, options: dict[str, Any], expected: list[float]
) -> None:
    await call("write_range", **BOOK, at="H1", rows=[[seed]])
    await fill(call, "H1:H5", direction="down", **options)
    sheet = data(book)
    assert [sheet.cell(row, 8).value for row in range(1, 6)] == expected + [None] * (
        5 - len(expected)
    )


@pytest.mark.parametrize(
    ("seed", "options", "expected"),
    [
        ("2026-01-31", {"unit": "month"}, ["2026-01-31", "2026-02-28", "2026-03-31", "2026-04-30"]),
        (
            "2026-01-31",
            {"unit": "month", "step": -1},
            ["2026-01-31", "2025-12-31", "2025-11-30", "2025-10-31"],
        ),
        (
            "2026-01-31",
            {"unit": "day", "step": 7},
            ["2026-01-31", "2026-02-07", "2026-02-14", "2026-02-21"],
        ),
        ("2024-02-29", {"unit": "year"}, ["2024-02-29", "2025-02-28", "2026-02-28", "2027-02-28"]),
        (
            "2026-02-26",
            {"unit": "weekday"},
            ["2026-02-26", "2026-02-27", "2026-03-02", "2026-03-03"],
        ),
        (
            "2026-01-31",
            {"unit": "month", "stop": "2026-03-31"},
            ["2026-01-31", "2026-02-28", "2026-03-31", None],
        ),
    ],
)
async def test_date_series(
    call: ToolCall, book: Path, seed: str, options: dict[str, Any], expected: list[str | None]
) -> None:
    await call("write_range", **BOOK, at="H1", rows=[[seed]])
    await fill(call, "H1:H4", direction="down", series="date", **options)
    sheet = data(book)
    found = [sheet.cell(row, 8).value for row in range(1, 5)]
    assert [v.date().isoformat() if isinstance(v, dt.datetime) else v for v in found] == expected
    assert sheet["H1"].number_format == "yyyy-mm-dd"


async def test_series_copy_the_seed_formatting_and_run_per_seed_cell(
    call: ToolCall, book: Path
) -> None:
    workbook = load_workbook(book)
    sheet = workbook["Data"]
    sheet["H1"], sheet["I1"] = 1, 100
    sheet["H1"].fill = RED
    sheet["H1"].number_format = "0.00"
    sheet["H2"].number_format = "0%"
    workbook.save(book)
    await fill(call, "H1:I3", direction="down", series="linear", step=5)
    sheet = data(book)
    assert [sheet.cell(row, 8).value for row in (1, 2, 3)] == [1, 6, 11]
    assert [sheet.cell(row, 9).value for row in (1, 2, 3)] == [100, 105, 110]
    assert sheet["H2"].number_format == "0.00"
    assert sheet["H3"].fill.start_color.rgb == "FFFF0000"


async def test_series_right_and_single_cell_with_stop(call: ToolCall, book: Path) -> None:
    await call("write_range", **BOOK, at="H1", rows=[[10]])
    assert await fill(call, "H1", direction="right", series="linear", step=2, stop=17) == {
        "sheet": "Data",
        "range": "H1:K1",
    }
    assert [data(book).cell(1, col).value for col in range(8, 13)] == [10, 12, 14, 16, None]


@pytest.mark.parametrize(
    ("start", "direction", "expected"),
    [("A1048575", "down", "A1048575:A1048576"), ("XFC1", "right", "XFC1:XFD1")],
)
async def test_a_series_ends_at_the_edge_of_the_sheet(
    call: ToolCall, book: Path, start: str, direction: str, expected: str
) -> None:
    await call("write_range", **BOOK, at=start, rows=[[1]])
    filled = await fill(call, start, direction=direction, series="linear", stop=2_000_000)
    assert filled["range"] == expected
    values = await call("read_range", **BOOK, range=expected)
    assert [value for row in values["values"] for value in row] == [1, 2]


@pytest.mark.parametrize(
    ("seed", "series", "step", "stop"),
    [
        (1, "linear", 1, 0),
        (1, "linear", 1, 1),
        (1, "linear", -1, 5),
        (5, "linear", 0, 10),
        (0, "growth", 2, 0),
        (0, "growth", 2, 100),
        (5, "growth", 1, 10),
        (4, "growth", 0.5, 0),
        (4, "growth", -2, -100),
    ],
)
async def test_a_series_that_never_reaches_the_stop_fills_nothing(
    call: ToolCall,
    call_error: ToolCall,
    book: Path,
    seed: float,
    series: str,
    step: float,
    stop: float,
) -> None:
    await call("write_range", **BOOK, at="H1", rows=[[seed, "keep"]])
    before = book.read_bytes()
    spec = {"operation": "fill", "direction": "right", "series": series, "step": step, "stop": stop}
    assert "Nothing to fill" in await call_error(
        "transform_range", **BOOK, range="H1", transform=spec
    )
    assert book.read_bytes() == before


async def test_single_cell_growth_and_date_series_stop_before_overflow(
    call: ToolCall, book: Path
) -> None:
    await call("write_range", **BOOK, at="H1", rows=[[2]])
    assert await fill(call, "H1", direction="down", series="growth", step=3, stop=100) == {
        "sheet": "Data",
        "range": "H1:H4",
    }
    assert [data(book).cell(row, 8).value for row in range(1, 6)] == [2, 6, 18, 54, None]

    await call("write_range", **BOOK, at="I1", rows=[["2026-01-31"]])
    assert await fill(
        call, "I1", direction="down", series="date", unit="year", step=1, stop="2028-01-31"
    ) == {"sheet": "Data", "range": "I1:I3"}
    found = [data(book).cell(row, 9).value for row in range(1, 5)]
    assert [v.date().isoformat() if isinstance(v, dt.datetime) else v for v in found] == [
        "2026-01-31",
        "2027-01-31",
        "2028-01-31",
        None,
    ]


@pytest.mark.parametrize(
    ("seed", "series", "step", "stop", "expected"),
    [
        (10, "linear", -1e-15, 11, [10, 10, 10, 10]),
        (1e200, "growth", 1e200, 1e300, [1e200, None, None, None]),
    ],
)
async def test_series_stops_at_the_limit(
    call: ToolCall,
    book: Path,
    seed: float,
    series: str,
    step: float,
    stop: float,
    expected: list[float | None],
) -> None:
    await call("write_range", **BOOK, at="H1", rows=[[seed]])
    await fill(call, "H1:H4", direction="down", series=series, step=step, stop=stop)
    assert [data(book).cell(row, 8).value for row in range(1, 5)] == expected


@pytest.mark.parametrize(
    ("seed", "series", "step"),
    [
        (1e308, "linear", 1e308),
        (-1e308, "linear", -1e308),
        (1e200, "growth", 1e200),
    ],
)
async def test_float_overflow_series_returns_clear_error(
    call: ToolCall,
    call_error: ToolCall,
    book: Path,
    seed: float,
    series: str,
    step: float,
) -> None:
    await call("write_range", **BOOK, at="H1", rows=[[seed]])
    before = book.read_bytes()
    message = await call_error(
        "transform_range",
        **BOOK,
        range="H1:H2",
        transform={"operation": "fill", "direction": "down", "series": series, "step": step},
    )
    assert "grows too large" in message
    assert book.read_bytes() == before


@pytest.mark.parametrize(
    ("range", "options", "message"),
    [
        ("H2:H5", {"direction": "down", "series": "linear"}, "number cell"),
        ("H1", {"direction": "down", "series": "linear"}, "needs a range of cells or a stop"),
        ("H1:H1", {"direction": "down"}, "at least two rows"),
        ("H1:H3", {"series": "linear"}, "needs a direction"),
        ("H1:H3", {"direction": "down", "series": "date"}, "date cell"),
        ("H1:H3", {"direction": "down", "series": "growth", "step": 0}, "other than 0"),
        ("H1:H3", {"direction": "down", "series": "linear", "stop": "x"}, "stop is a number"),
        ("H1:J1", {"direction": "right", "series": "date", "stop": "soon"}, "stop is a date"),
        ("H1:H3", {"direction": "down", "text_qualifier": "'"}, "does not use text_qualifier"),
        ("H1:H3", {"direction": "down", "series": "date", "step": "NaN"}, "finite number"),
        ("H1:H3", {"direction": "down", "series": "date", "step": "Infinity"}, "finite number"),
    ],
)
async def test_invalid_fills_are_rejected(
    call: ToolCall,
    call_error: ToolCall,
    book: Path,
    range: str,
    options: dict[str, Any],
    message: str,
) -> None:
    await call("write_range", **BOOK, at="H1", rows=[[1]])
    before = book.read_bytes()
    result = await call_error(
        "transform_range", **BOOK, range=range, transform={"operation": "fill", **options}
    )
    assert message in result
    assert book.read_bytes() == before


async def test_moved_formulas_keep_the_sheet_of_a_name(call: ToolCall, files: Path) -> None:
    # T!Rate is T's own name; without the sheet it would be the workbook's Rate, as Excel
    # keeps it when it copies or sorts.
    workbook = Workbook()
    sheet = workbook.worksheets[0]
    sheet.title = "Data"
    workbook.create_sheet("T")
    workbook.create_sheet("My T")
    workbook.save(files / "names.xlsx")
    book = {"path": "names.xlsx", "sheet": "Data"}
    await call("write_range", **book, at="A1", rows=[[3, "=T!Rate+A1"], [1, "='My T'!Rate*A2"]])
    await call("copy_range", **book, range="B1:B2", at="D3")
    await call("sort_range", **book, range="A1:B2", sort_by=[{"column": "A"}], has_header=False)
    values = (await call("read_range", **book, range="B1:D4", mode="formulas"))["values"]
    assert values[0][0] == "='My T'!Rate*A1"
    assert values[1][0] == "=T!Rate+A2"
    assert values[2][2] == "=T!Rate+C3"
    assert values[3][2] == "='My T'!Rate*C4"


async def test_paste_all_copies_merges_and_notes(call: ToolCall, book: Path) -> None:
    workbook = load_workbook(book)
    sheet = workbook["Data"]
    sheet["A5"] = "title"
    sheet.merge_cells("A5:B5")
    sheet["A6"] = 1
    sheet["D6"] = "old"
    workbook.save(book)
    await call("set_note", **BOOK, cell="A6", text="check this", author="Ann")
    await call("set_note", **BOOK, cell="D6", text="stale", author="Ann")
    await copy(call, range="A5:B6", at="D5")
    sheet = data(book)
    assert "D5:E5" in {str(merged) for merged in sheet.merged_cells.ranges}
    assert sheet["D5"].value == "title"
    assert sheet["D6"].value == 1
    assert sheet["D6"].comment is not None and sheet["D6"].comment.text == "check this"
    # Pasting a cell without a note over one with a note removes the note,
    # as Excel's Paste All does; the stale note must not survive on new data.
    await copy(call, range="A3", at="D6")
    sheet = data(book)
    assert sheet["D6"].value == 5
    assert sheet["D6"].comment is None


async def test_paste_all_transposes_merges(call: ToolCall, book: Path) -> None:
    workbook = load_workbook(book)
    sheet = workbook["Data"]
    sheet["A5"] = "title"
    sheet.merge_cells("A5:B5")
    sheet["D8"] = "old"
    sheet.merge_cells("D8:E8")
    workbook.save(book)
    await copy(call, range="A5:B5", at="D10", transpose=True)
    sheet = data(book)
    ranges = {str(merged) for merged in sheet.merged_cells.ranges}
    assert "D10:D11" in ranges
    # A merge elsewhere at the destination is left alone, not replaced.
    assert "D8:E8" in ranges
    assert sheet["D10"].value == "title"


async def test_paste_values_calculates_a_formula_whose_stored_error_was_removed(
    call: ToolCall, files: Path
) -> None:
    workbook = Workbook()
    workbook.worksheets[0]["A1"] = "=1+1"
    workbook.save(files / "plain.xlsx")
    with (
        zipfile.ZipFile(files / "plain.xlsx") as plain,
        zipfile.ZipFile(files / "typed.xlsx", "w") as typed,
    ):
        for name in plain.namelist():
            data = plain.read(name)
            if name == "xl/worksheets/sheet1.xml":
                assert b'<c r="A1">' in data
                data = data.replace(b'<c r="A1">', b'<c r="A1" t="e">')
            typed.writestr(name, data)

    await call("copy_range", path="typed.xlsx", sheet="Sheet", range="A1", at="B1", paste="values")
    pasted = load_workbook(files / "typed.xlsx")["Sheet"]["B1"]
    assert (pasted.value, pasted.data_type) == (2, "n")


@pytest.mark.parametrize(
    ("formula", "at", "copied"),
    [
        ("=XFC5+1", "E5", "=#REF!+1"),
        ("=A1048575", "C7", "=#REF!"),
        ("=SUM(Data!XFC1:XFD1)", "D5", "=SUM(Data!#REF!)"),
        ("=SUM(Data!XFC1:Data!XFD1)", "D5", "=SUM(Data!XFD1:Data!#REF!)"),
        ("=SUM(1048575:1048576)", "C6", "=SUM(#REF!)"),
        ("=A4", "B5", "=#REF!"),
        ("=C3", "C1", "=#REF!"),
    ],
)
async def test_references_copied_off_the_sheet_become_errors(
    call: ToolCall, book: Path, formula: str, at: str, copied: str
) -> None:
    await call("write_range", **BOOK, at="C5", rows=[[formula]])
    await copy(call, range="C5", at=at)
    assert data(book)[at].value == copied


@pytest.mark.parametrize(
    ("unit", "step"),
    [("day", -1), ("weekday", -1), ("month", -1), ("year", -1), ("year", -10000)],
)
async def test_date_series_refuses_dates_before_1900(
    call: ToolCall, call_error: ToolCall, book: Path, unit: str, step: int
) -> None:
    await call("write_range", **BOOK, at="H1", rows=[["1900-01-02"]])
    before = book.read_bytes()
    message = await call_error(
        "transform_range",
        **BOOK,
        range="H1:H3",
        transform={
            "operation": "fill",
            "direction": "down",
            "series": "date",
            "unit": unit,
            "step": step,
        },
    )
    assert "earliest date" in message
    assert book.read_bytes() == before


async def test_date_series_with_stop_stops_at_earliest_date(
    call: ToolCall, call_error: ToolCall, book: Path
) -> None:
    await call("write_range", **BOOK, at="H1", rows=[["1900-01-05", "1900-01-02"]])
    filled = await fill(call, "H1", direction="down", series="date", step=-2, stop="1900-01-01")
    assert filled == {"sheet": "Data", "range": "H1:H3"}
    values = await call("read_range", **BOOK, range="H1:H3")
    assert values["values"] == [["1900-01-05"], ["1900-01-03"], ["1900-01-01"]]

    message = await call_error(
        "transform_range",
        **BOOK,
        range="I1",
        transform={
            "operation": "fill",
            "direction": "down",
            "series": "date",
            "step": -10,
            "stop": "1900-01-01",
        },
    )
    assert "Nothing to fill" in message


async def test_date_series_in_1904_workbook_uses_workbook_epoch(
    call: ToolCall, call_error: ToolCall, files: Path
) -> None:
    path = files / "mac1904.xlsx"
    workbook = Workbook()
    workbook.epoch = MAC_EPOCH
    sheet = workbook.worksheets[0]
    sheet.title = "Data"
    sheet["A1"] = dt.date(1904, 1, 1)
    sheet["A1"].number_format = "yyyy-mm-dd"
    sheet["B1"] = dt.date(1904, 1, 2)
    sheet["B1"].number_format = "yyyy-mm-dd"
    sheet["C1"] = dt.time(0, 0)
    sheet["C1"].number_format = "hh:mm:ss"
    workbook.save(path)
    mac_book = {"path": "mac1904.xlsx", "sheet": "Data"}

    # Serial 0 in a 1904 workbook with a date format is 1904-01-01, a valid seed cell.
    filled = await call(
        "transform_range",
        **mac_book,
        range="A1",
        transform={
            "operation": "fill",
            "direction": "down",
            "series": "date",
            "step": 1,
            "stop": "1904-01-03",
        },
    )
    assert filled == {"sheet": "Data", "range": "A1:A3"}
    assert (await call("read_range", **mac_book, range="A1:A3"))["values"] == [
        ["1904-01-01"],
        ["1904-01-02"],
        ["1904-01-03"],
    ]

    # Filling backwards past 1904-01-01 is refused without modifying the file.
    before = path.read_bytes()
    message = await call_error(
        "transform_range",
        **mac_book,
        range="B1:B3",
        transform={"operation": "fill", "direction": "down", "series": "date", "step": -1},
    )
    assert "earliest date" in message
    assert path.read_bytes() == before

    # A stop date before 1904-01-01 is refused in a 1904 workbook.
    stop_error = await call_error(
        "transform_range",
        **mac_book,
        range="B1",
        transform={
            "operation": "fill",
            "direction": "down",
            "series": "date",
            "step": -1,
            "stop": "1903-12-31",
        },
    )
    assert "1904-01-01" in stop_error
    assert path.read_bytes() == before

    # A plain time cell at midnight is still not treated as a date seed.
    time_error = await call_error(
        "transform_range",
        **mac_book,
        range="C1:C3",
        transform={"operation": "fill", "direction": "down", "series": "date", "step": 1},
    )
    assert "date cell" in time_error
