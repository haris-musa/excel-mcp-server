"""Reading .xlsb workbooks: a file Excel saved, and built ones for what Excel does not write."""

import base64
import shutil
import struct
import zipfile
from pathlib import Path

import pytest
from mcp import Client
from openpyxl.styles.numbers import is_date_format

from excel_mcp.config import Limits, Settings
from excel_mcp.server import create_server
from excel_mcp.xlsb import records, worksheet
from tests.conftest import ToolCall, error_text
from tests.xlsb_builders import (
    DATE,
    ELAPSED,
    PERCENT,
    cell,
    formula,
    number,
    plain,
    record,
    row,
    shared,
    sheet,
    short,
    strings,
    styles,
    text,
    workbook,
    write_xlsb,
)

pytestmark = pytest.mark.anyio

FIXTURES = Path(__file__).parent / "fixtures"
UPLOAD = base64.b64encode((FIXTURES / "excel_objects.xlsx").read_bytes()).decode()


@pytest.fixture
def excel(files: Path) -> str:
    """The workbook that Excel saved."""
    shutil.copy(FIXTURES / "excel_binary.xlsb", files / "excel.xlsb")
    return "excel.xlsb"


async def test_describes_a_workbook_excel_saved(call: ToolCall, excel: str) -> None:
    info = await call("describe_workbook", path=excel)
    assert info == {
        "sheets": [
            {
                "name": "Data",
                "used_range": "A1:E43",
                "active": True,
                "objects": {"tables": 1, "charts": 1},
            },
            {"name": "Types", "used_range": "A1:H23"},
            {"name": "Arrays", "used_range": "A1:E3"},
            {"name": "Hidden", "used_range": "A1", "visibility": "hidden"},
            {"name": "Very hidden", "used_range": "B2", "visibility": "very_hidden"},
        ],
        "structure_protected": True,
        "note": "Binary workbook, read-only here: formula cells show their saved results. "
        "Defined names not listed: 1.",
    }


async def test_reads_the_values_excel_saved(call: ToolCall, excel: str) -> None:
    data = await call("read_range", path=excel, sheet="Data", range="A1:E4")
    assert data["values"] == [
        ["Region", "Units", "Price", "Total", "Sold"],
        ["Größe 日本 😀", 6, 2.25, 13.5, "2025-12-11"],
        ["North", 9, 3.25, 29.25, "2025-12-12"],
        ["South", 12, 4.25, 51, "2025-12-13"],
    ]
    types = await call("read_range", path=excel, sheet="Types", range="A1:A17")
    assert [line[0] for line in types["values"]] == [
        0.1,
        -1234567.891,
        1e300,
        12345678901,
        True,
        "#DIV/0!",
        "#N/A",
        False,
        "ab",
        "",
        0.75,
        129600.0,
        "18:00:00",
        "2025-12-31T12:00:00",
        "#N/A",
        "partly bold",
        1.234,
    ]
    arrays = await call("read_range", path=excel, sheet="Arrays")
    assert arrays["values"] == [[2, None, 1, None, "#VALUE!"], [4, None, 2, None, 1], [6, None, 3]]
    hidden = await call("read_range", path=excel, sheet="Very hidden")
    assert hidden == {"range": "B2", "values": [[7]]}


async def test_exports_numbers_as_excel_shows_them(call: ToolCall, files: Path, excel: str) -> None:
    await call(
        "export_csv", path=excel, sheet="Types", csv_path="o.csv", range="A9:A17", formatted=True
    )
    shown = (files / "o.csv").read_text(encoding="utf-8").splitlines()
    assert shown == [
        "ab",
        '""',
        "75%",
        "36:00",
        "18:00",
        "12/31/25 12:00",
        "#N/A",
        "partly bold",
        "1.23 kg",
    ]


async def test_finds_values_in_every_sheet(call: ToolCall, excel: str) -> None:
    assert await call("find_cells", path=excel, query="TEXT") == {
        "matches": {"Hidden": {"A1": "hidden text"}}
    }
    found = await call("find_cells", path=excel, query="Total", sheet="Data", exact=True)
    assert found == {"matches": {"Data": {"D1": "Total"}}}


async def test_pages_and_whole_columns(call: ToolCall, call_error: ToolCall, excel: str) -> None:
    page = await call("read_range", path=excel, sheet="Data", max_cells=10)
    assert (page["range"], page["next_range"]) == ("A1:E2", "A3:E43")
    column = await call("read_range", path=excel, sheet="Data", range="D:D")
    assert column["range"] == "D1:D43"
    assert column["values"][41:] == [[], [72105]]
    assert "at most 2 cells" in await call_error(
        "read_range", path=excel, sheet="Data", max_cells=2
    )
    assert "Available sheets: 'Data'" in await call_error("read_range", path=excel, sheet="No")


async def test_lists_binary_workbooks(call: ToolCall, excel: str) -> None:
    assert list(await call("list_workbooks")) == [excel]


@pytest.mark.parametrize(
    ("tool", "arguments"),
    [
        ("write_range", {"sheet": "Data", "at": "A1", "rows": [[1]]}),
        ("create_sheet", {"new_name": "New"}),
        ("describe_sheet", {"sheet": "Data"}),
        ("trace_formula", {"sheet": "Data", "range": "D2", "direction": "precedents"}),
        ("create_workbook", {"overwrite": True}),
        ("import_workbook", {"content_base64": UPLOAD, "overwrite": True}),
        ("export_workbook", {}),
    ],
)
async def test_other_tools_say_the_format_is_read_only(
    call_error: ToolCall, files: Path, excel: str, tool: str, arguments: dict[str, object]
) -> None:
    before = (files / excel).read_bytes()
    assert "is a binary workbook" in await call_error(tool, path=excel, **arguments)
    assert (files / excel).read_bytes() == before


@pytest.mark.parametrize(
    ("tool", "arguments"), [("read_range", {"sheet": "Data"}), ("find_cells", {"query": "SUM"})]
)
async def test_formula_text_is_refused(
    call_error: ToolCall, excel: str, tool: str, arguments: dict[str, str]
) -> None:
    message = await call_error(tool, path=excel, mode="formulas", **arguments)
    assert "cannot be shown" in message and "mode='values'" in message


async def test_paths_stay_confined(call_error: ToolCall, tmp_path: Path) -> None:
    shutil.copy(FIXTURES / "excel_binary.xlsb", tmp_path / "outside.xlsb")
    for path in ("../outside.xlsb", str(tmp_path / "outside.xlsb")):
        assert "outside the allowed" in await call_error("describe_workbook", path=path)
    assert "does not exist" in await call_error("read_range", path="none.xlsb", sheet="Data")


async def test_reads_vba(call: ToolCall, files: Path, excel: str) -> None:
    with zipfile.ZipFile(files / excel, "a") as archive:
        archive.write(FIXTURES / "vbaProject.bin", "xl/vbaProject.bin")
    assert (await call("describe_workbook", path=excel))["has_vba"]
    assert (await call("read_vba", path=excel))["modules"]


async def test_numbers_dates_and_texts_in_every_form(call: ToolCall, files: Path) -> None:
    def packed(column: int, bits: int) -> bytes:
        return cell(2, column, struct.pack("<I", bits & 0xFFFFFFFF))

    rich = b"\3" + text("rich") + struct.pack("<IHH", 1, 0, 0) + text("phonetic") + b"\0" * 4
    data = sheet(
        row(2, packed(2, -7 << 2 | 2), packed(3, 5 << 2 | 3), packed(4, 0x3FF80000), cell(1, 9)),
        row(4, shared(1, 0), cell(6, 2, text("inline")), cell(62, 3, plain("run"))),
        row(5, formula(8, 1, text("")), formula(9, 2, struct.pack("<d", 9)), cell(11, 3, b"\x2b")),
        row(6, number(1, 1.5, ELAPSED), number(2, 0.25, PERCENT), number(3, 1e12, DATE)),
        row(7, cell(6, 1, struct.pack("<IH", 1, 0xD83D))),
    )
    write_xlsb(files / "forms.xlsb", {"S": data}, strings=strings(rich))
    result = await call("read_range", path="forms.xlsb", sheet="S")
    assert result == {
        "range": "A2:D7",
        "values": [
            [None, -7, 0.05, 1.5],
            [],
            ["rich", "inline", "run"],
            ["", 9, "#GETTING_DATA"],
            [129600.0, 0.25, 1_000_000_000_000],
            ["\ufffd"],
        ],
    }


async def test_cells_without_a_column_stand_where_excel_puts_them(
    call: ToolCall, files: Path
) -> None:
    five = struct.pack("<I", 5 << 2 | 2)
    data = sheet(
        row(
            1,
            number(2, 1),
            short(12),
            short(13, five),
            short(14, b"\x07\0\0\0"),
            short(15, b"\1"),
            short(16, struct.pack("<d", 0.5), ELAPSED),
            short(17, text("own")),
            short(18, struct.pack("<I", 0)),
            number(12, 9),
        ),
        row(2, short(13, five), short(17, text("next"))),
    )
    write_xlsb(files / "short.xlsb", {"S": data}, strings=strings(plain("shared")))
    assert (await call("read_range", path="short.xlsb", sheet="S", range="A1:L2"))["values"] == [
        [None, 1, None, 5, "#DIV/0!", True, 43200.0, "own", "shared", None, None, 9],
        [None, 5, "next"],
    ]


async def test_number_formats_are_classified_once(
    call: ToolCall, files: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    classified: list[str] = []

    def is_date(code: str) -> bool:
        classified.append(code)
        return is_date_format(code)

    monkeypatch.setattr(worksheet, "is_date_format", is_date)
    rows = [row(index, number(1, 1.5, ELAPSED), number(2, 1, DATE)) for index in range(1, 101)]
    write_xlsb(files / "formats.xlsb", {"S": sheet(*rows)})
    await call("find_cells", path="formats.xlsb", query="x")
    assert len(classified) == len(set(classified)) + 1  # General, before the styles are read


async def test_long_number_formats_are_refused(
    call: ToolCall, call_error: ToolCall, files: Path
) -> None:
    write_xlsb(files / "most.xlsb", {"S": sheet()}, styles=styles("0" * 255))
    write_xlsb(files / "long.xlsb", {"S": sheet()}, styles=styles("[" * 256))
    await call("describe_workbook", path="most.xlsb")
    message = await call_error("describe_workbook", path="long.xlsb")
    assert "number format 164 is too long" in message


@pytest.mark.parametrize("date_1904", [False, True])
async def test_searching_and_measuring_do_not_fill_wide_rows(
    call: ToolCall, files: Path, monkeypatch: pytest.MonkeyPatch, date_1904: bool
) -> None:
    def filled(*_: object) -> None:
        raise AssertionError("the empty cells of a row were filled in")

    rows = [row(index, number(16_384, index)) for index in range(1, 6)]
    write_xlsb(
        files / "wide.xlsb", {"S": sheet(*rows)}, workbook=workbook(["S"], date_1904=date_1904)
    )
    monkeypatch.setattr(worksheet.BinaryWorksheet, "_cells_by_row", filled)
    info = await call("describe_workbook", path="wide.xlsb")
    assert info["sheets"][0]["used_range"] == "XFD1:XFD5"
    found = await call("find_cells", path="wide.xlsb", query="4")
    assert found == {"matches": {"S": {"XFD4": 4}}}


async def test_1904_dates(call: ToolCall, files: Path) -> None:
    sheets = {"S": sheet(row(1, number(1, 1, DATE)))}
    write_xlsb(files / "a.xlsb", sheets)
    write_xlsb(files / "b.xlsb", sheets, workbook=workbook(["S"], date_1904=True))
    assert (await call("read_range", path="a.xlsb", sheet="S"))["values"] == [["1900-01-01"]]
    assert (await call("read_range", path="b.xlsb", sheet="S"))["values"] == [["1904-01-02"]]


async def test_no_calculation_settings_are_made_up(call: ToolCall, files: Path) -> None:
    write_xlsb(files / "bare.xlsb", {"S": sheet()})
    info = await call("describe_workbook", path="bare.xlsb")
    assert "calculation" not in info and "doc_properties" not in info


async def test_calculation_settings_and_unfinished_results(call: ToolCall, files: Path) -> None:
    calculation = record(157, struct.pack("<IIIdiH", 0, 0, 50, 0.01, 1, 0b10101))
    names = record(39, struct.pack("<I", 0)) + record(39, struct.pack("<I", 1))
    names += record(39, struct.pack("<I", 1 << 5))  # a hidden and a built-in name do not count
    book = workbook(["S"]).removesuffix(record(132)) + names + calculation + record(132)
    write_xlsb(files / "manual.xlsb", {"S": sheet()}, workbook=book)
    info = await call("describe_workbook", path="manual.xlsb")
    assert info["calculation"] == {
        "mode": "manual",
        "iterative": True,
        "max_iterations": 50,
        "max_change": 0.01,
        "full_calc_on_load": True,
    }
    assert "may be out of date" in info["note"]
    assert "Defined names not listed: 1." in info["note"]


@pytest.mark.parametrize(
    ("content", "problem"),
    [
        (sheet(row(2), row(1)), "row 1 is out of order"),
        (sheet(row(1_048_577)), "row 1048577 is out of order"),
        (sheet(row(1, number(2, 1), number(2, 1))), "column 2 of row 1 is out of order"),
        (sheet(row(1, number(16_385, 1))), "column 16385 of row 1 is out of order"),
        (sheet(row(1, number(1, float("nan")))), "not a number"),
        (sheet(row(1, number(1, 1, style=9))), "cell format 9 does not exist"),
        (sheet(row(1, shared(1, 0))), "shared text 0 does not exist"),
        (sheet(row(1, cell(3, 1, b"\x01"))), "error value 1 does not exist"),
        (sheet(row(1, cell(6, 1, struct.pack("<I", 0x7FFFFFFF)))), "text is longer"),
        (sheet(row(1, cell(5, 1, b"\0"))), "shorter than its fields"),
        (sheet(row(1, short(61, plain("a")))), "row 1 has an unknown form, record 61"),
        (sheet(row(1, number(16_384, 1), short(12))), "column 16385 of row 1 is out of order"),
        (record(129) + record(145) + row(1, number(1, 1)), "cells of a sheet are cut off"),
        (sheet(row(1, number(1, 1)))[:-8], "a record is cut off"),
        (record(129) + b"\x05\xff\xff\xff\x7f", "a record is cut off"),
        (record(129) + b"\x91", "a record is cut off"),
        (b"<worksheet/>", "'S' is not in the binary format"),
        (b"", "'S' is not in the binary format"),
    ],
)
async def test_damaged_sheets_are_refused(
    call_error: ToolCall, files: Path, content: bytes, problem: str
) -> None:
    write_xlsb(files / "bad.xlsb", {"S": content})
    message = await call_error("read_range", path="bad.xlsb", sheet="S")
    assert "bad.xlsb could not be opened as an Excel workbook" in message
    assert problem in message


@pytest.mark.parametrize("part", ["xl/workbook.bin", "xl/worksheets/sheet1.bin", "xl/styles.bin"])
async def test_a_part_cut_off_anywhere_is_refused_or_read(
    client: Client, files: Path, excel: str, part: str
) -> None:
    with zipfile.ZipFile(files / excel) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    for size in range(0, len(parts[part]), len(parts[part]) // 40):
        with zipfile.ZipFile(files / "cut.xlsb", "w") as archive:
            for name, content in parts.items():
                archive.writestr(name, content[:size] if name == part else content)
        result = await client.call_tool("read_range", {"path": "cut.xlsb", "sheet": "Data"})
        if result.is_error:
            message = error_text(result)
            assert "could not be opened" in message or "not found" in message


async def test_damaged_packages_are_refused(call_error: ToolCall, files: Path) -> None:
    (files / "text.xlsb").write_text("not a zip")
    assert "not an Excel workbook" in await call_error("describe_workbook", path="text.xlsb")

    write_xlsb(files / "xml.xlsb", {"S": sheet()}, workbook=b"<workbook/>")
    message = await call_error("describe_workbook", path="xml.xlsb")
    assert "not in the binary format; is it an .xlsx file?" in message

    book = workbook(["S", "Missing"])  # rId2 leads to the styles
    write_xlsb(files / "part.xlsb", {"S": sheet()}, workbook=book)
    message = await call_error("describe_workbook", path="part.xlsb")
    assert "'Missing' is not in the binary format" in message


def _repacked(source: Path, target: Path, method: int, main: str = "workbook.bin") -> None:
    """Copy a package with another compression method and name of the workbook part."""
    with zipfile.ZipFile(source) as old, zipfile.ZipFile(target, "w", method) as new:
        for name in old.namelist():
            content = old.read(name).replace(b"workbook.bin", main.encode())
            new.writestr(name.replace("workbook.bin", main), content)


async def test_unusual_packages(call: ToolCall, call_error: ToolCall, files: Path) -> None:
    source = write_xlsb(files / "plain.xlsb", {"S": sheet(row(1, number(1, 1)))})
    for method in (zipfile.ZIP_BZIP2, zipfile.ZIP_LZMA):
        _repacked(source, files / "packed.xlsb", method)
        message = await call_error("describe_workbook", path="packed.xlsb")
        assert "a method that workbooks do not use" in message
    _repacked(source, files / "named.xlsb", zipfile.ZIP_DEFLATED, "book.dat")
    info = await call("describe_workbook", path="named.xlsb")
    assert info["sheets"][0]["name"] == "S"


async def test_binary_content_under_another_name(
    call_error: ToolCall, files: Path, excel: str
) -> None:
    shutil.copy(files / excel, files / "renamed.xlsx")
    for tool, arguments in (
        ("read_range", {"sheet": "Data"}),
        ("write_range", {"sheet": "Data", "at": "A1", "rows": [[1]]}),
    ):
        message = await call_error(tool, path="renamed.xlsx", **arguments)
        assert "is a binary workbook with the wrong extension" in message
    content = base64.b64encode((files / excel).read_bytes()).decode()
    message = await call_error("import_workbook", path="new.xlsx", content_base64=content)
    assert "binary workbook (.xlsb), which cannot be uploaded" in message


async def test_size_limits_apply(files: Path) -> None:
    write_xlsb(files / "dense.xlsb", {"S": sheet() + b"\0" * 5_000_000})
    write_xlsb(files / "wide.xlsb", {"S": sheet(row(1, number(1, 1)))})
    async with Client(create_server(Settings(allowed_dirs=[files]))) as client:
        result = await client.call_tool("describe_workbook", {"path": "dense.xlsb"})
        assert result.is_error and "compressed too densely" in error_text(result)
    small = Settings(allowed_dirs=[files], limits=Limits(max_file_bytes=100))
    async with Client(create_server(small)) as client:
        result = await client.call_tool("describe_workbook", {"path": "wide.xlsb"})
        assert result.is_error and "the limit is 100" in error_text(result)


async def test_records_that_cross_blocks(
    call: ToolCall, excel: str, monkeypatch: pytest.MonkeyPatch
) -> None:
    whole = await call("read_range", path=excel, sheet="Data")
    monkeypatch.setattr(records, "_CHUNK", 7)
    assert await call("read_range", path=excel, sheet="Data") == whole


async def test_a_sheet_without_a_part_does_not_move_the_active_one(
    call: ToolCall, files: Path
) -> None:
    module = record(156, struct.pack("<III", 2, 9, 0xFFFFFFFF) + text("Module1"))
    book = workbook(["A", "B"]).replace(record(143), record(143) + module)
    view = struct.pack("<iiIIIII", 0, 0, 20000, 10000, 600, 0, 0)
    assert view in book
    book = book.replace(view, view[:-4] + struct.pack("<I", 2))
    write_xlsb(files / "module.xlsb", {"A": sheet(), "B": sheet()}, workbook=book)
    info = await call("describe_workbook", path="module.xlsb")
    assert info["sheets"] == [
        {"name": "A", "used_range": "A1"},
        {"name": "B", "used_range": "A1", "active": True},
    ]
