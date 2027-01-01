"""CSV import and export: field typing, dialects, formula safety, limits and paths."""

import datetime as dt
from collections.abc import AsyncIterator
from pathlib import Path

import pytest
from mcp import Client
from openpyxl import Workbook, load_workbook
from openpyxl.styles.numbers import BUILTIN_FORMATS
from openpyxl.worksheet.formula import ArrayFormula

from excel_mcp.calc.textformat import format_number
from excel_mcp.config import Limits, Settings
from excel_mcp.server import create_server
from tests.conftest import ToolCall, error_text

pytestmark = pytest.mark.anyio


def _csv(files: Path, text: str, name: str = "in.csv", encoding: str = "utf-8") -> str:
    (files / name).write_bytes(text.encode(encoding))
    return name


async def _import(call: ToolCall, files: Path, text: str, **options: object) -> dict[str, object]:
    name = _csv(files, text, encoding=str(options.pop("file_encoding", "utf-8")))
    return await call("import_csv", path="sales.xlsx", csv_path=name, sheet="Imported", **options)


def _sheet(files: Path, name: str = "Imported"):
    return load_workbook(files / "sales.xlsx")[name]


async def test_fields_become_numbers_booleans_dates_and_text(
    call: ToolCall, sample: Path, files: Path
) -> None:
    result = await _import(
        call,
        files,
        'name,qty,price,on,when,at,pct,big,note\r\nAda,3,"1,234.50",true,2026-01-31,'
        '2026-01-31 09:30,12.5%,"1,000",""\r\n',
    )
    assert result == {"sheet": "Imported", "range": "A1:I2", "cells_written": 18}
    row = [cell.value for cell in _sheet(files)[2]]
    assert row == [
        "Ada", 3, 1234.5, True, dt.datetime(2026, 1, 31), dt.datetime(2026, 1, 31, 9, 30),
        0.125, 1000, None,
    ]  # fmt: skip
    sheet = _sheet(files)
    assert sheet["C2"].number_format == "#,##0.00"
    assert sheet["G2"].number_format == "0.00%"
    assert sheet["E2"].number_format == "yyyy-mm-dd"
    assert sheet["E2"].is_date and sheet["F2"].is_date


async def test_text_that_excel_would_alter_stays_text(
    call: ToolCall, sample: Path, files: Path
) -> None:
    fields = [
        "007",
        "0123.5",
        "12345678901234567",
        "31/12/2026",
        "01/02/2026",
        "1e999",
        "NaN",
        "+15551234",
    ]
    await _import(call, files, ",".join(fields) + "\r\n")
    assert [cell.value for cell in _sheet(files)[1]] == fields
    assert _sheet(files)["A1"].data_type == "s"


async def test_zero_and_decimals_below_one_are_numbers(
    call: ToolCall, sample: Path, files: Path
) -> None:
    await _import(call, files, "0,0.5,-0,-7,1e3\r\n")
    assert [cell.value for cell in _sheet(files)[1]] == [0, 0.5, 0, -7, 1000.0]


async def test_scientific_notation_with_signed_zero_padded_exponents(
    call: ToolCall, sample: Path, files: Path
) -> None:
    await _import(
        call,
        files,
        "1e-05,-1.23E+03,2.5e+00,0.05e-02,007e-05,-007E+03\r\n",
    )
    sheet = _sheet(files)
    assert [cell.value for cell in sheet[1]] == [
        1e-05,
        -1230.0,
        2.5,
        0.0005,
        "007e-05",
        "-007E+03",
    ]
    assert [cell.number_format for cell in sheet[1][:4]] == ["0.00E+00"] * 4
    assert [cell.data_type for cell in sheet[1][4:]] == ["s", "s"]

    await call(
        "import_csv",
        path="sales.xlsx",
        csv_path=_csv(files, "1,25E-04;007E-04\r\n", "eu-sci.csv"),
        sheet="EuSci",
        delimiter="semicolon",
        decimal=",",
    )
    eu_sheet = _sheet(files, "EuSci")
    assert [cell.value for cell in eu_sheet[1]] == [0.000125, "007E-04"]
    assert eu_sheet["A1"].number_format == "0.00E+00"
    assert eu_sheet["B1"].data_type == "s"


@pytest.mark.parametrize(
    ("order", "text", "expected"),
    [
        ("dmy", "31/12/2026", dt.datetime(2026, 12, 31)),
        ("dmy", "1.2.2026", dt.datetime(2026, 2, 1)),
        ("mdy", "12-31-2026", dt.datetime(2026, 12, 31)),
        ("mdy", "31/12/2026", "31/12/2026"),
        ("ymd", "31/12/2026", "31/12/2026"),
    ],
)
async def test_numeric_dates_only_in_the_order_given(
    call: ToolCall, sample: Path, files: Path, order: str, text: str, expected: object
) -> None:
    await _import(call, files, text + "\r\n", date_order=order)
    assert _sheet(files)["A1"].value == expected


async def test_decimal_comma_and_semicolon_delimiter(
    call: ToolCall, sample: Path, files: Path
) -> None:
    await _import(call, files, 'a;b;c\r\n"1.234,5";2,5;1.5\r\n', decimal=",")
    sheet = _sheet(files)
    assert [cell.value for cell in sheet[2]] == [1234.5, 2.5, "1.5"]
    assert sheet["A2"].number_format == "#,##0.00"


async def test_euro_amounts_with_decimal_comma_are_numbers(
    call: ToolCall, sample: Path, files: Path
) -> None:
    """German Excel reads these as currency when it opens the CSV; Dutch style puts € first."""
    fields = ["1.698,53 €", "149,62\u00a0€", "-5 €", "€ 1.234,5", "12€", "10,22 %"]
    await _import(call, files, ";".join(fields) + "\r\n", delimiter="semicolon", decimal=",")
    sheet = _sheet(files)
    assert [cell.value for cell in sheet[1]] == [1698.53, 149.62, -5, 1234.5, 12, 0.1022]
    assert [cell.number_format for cell in sheet[1]][:5] == [
        '#,##0.00 "€"', '#,##0.00 "€"', '#,##0 "€"', '"€" #,##0.00', '#,##0 "€"'
    ]  # fmt: skip


async def test_euro_stays_text_where_it_is_not_an_amount(
    call: ToolCall, sample: Path, files: Path
) -> None:
    fields = ["1.698,53 € €", "€ 5 €", "5 % €", "$5 €", "5 Euro", "€"]
    await _import(call, files, ";".join(fields) + "\r\n", delimiter="semicolon", decimal=",")
    assert [cell.value for cell in _sheet(files)[1]] == fields
    await call(
        "import_csv",
        path="sales.xlsx",
        csv_path=_csv(files, '"1,698.53 €"\r\n', "us.csv"),
        sheet="Us",
    )
    assert _sheet(files, "Us")["A1"].value == "1,698.53 €"  # the US form keeps its leading $ only


async def test_numbers_are_read_as_excel_reads_them_when_it_opens_a_csv(
    call: ToolCall, sample: Path, files: Path
) -> None:
    fields = ["0.7%", "$1,234.5", "(5)", "% 7", "1e3", "1 3/16", "(1,234)", "1,234.5"]
    await _import(call, files, ",".join(f'"{field}"' for field in fields) + "\r\n")
    sheet = _sheet(files)
    assert [cell.value for cell in sheet[1]] == [
        0.007, 1234.5, -5, 0.07, 1000.0, 1.1875, -1234, 1234.5
    ]  # fmt: skip
    assert [cell.number_format for cell in sheet[1]] == [
        "0.00%", BUILTIN_FORMATS[8], "General", "0%", "0.00E+00", "# ??/??",
        "#,##0", "#,##0.00",
    ]  # fmt: skip


async def test_as_text_keeps_every_field_text(call: ToolCall, sample: Path, files: Path) -> None:
    await _import(call, files, "1,TRUE,2026-01-31\r\n", as_text=True)
    assert [cell.value for cell in _sheet(files)[1]] == ["1", "TRUE", "2026-01-31"]


async def test_formula_like_fields_are_text_never_formulas(
    call: ToolCall, sample: Path, files: Path
) -> None:
    hostile = ["=1+1", "+1+2", "@SUM(A1)", "-1+2", '=HYPERLINK("http://x.example")', "\tx"]
    await _import(
        call,
        files,
        "\r\n".join(f'"{field.replace(chr(34), chr(34) * 2)}",-5' for field in hostile) + "\r\n",
    )
    sheet = _sheet(files)
    for row, field in enumerate(hostile, start=1):
        cell = sheet.cell(row, 1)
        assert (cell.value, cell.data_type, cell.quotePrefix) == (field, "s", True)
        assert sheet.cell(row, 2).value == -5  # a negative number is a number
        assert not sheet.cell(row, 2).quotePrefix
    assert b"<f>" not in _sheet_xml(files / "sales.xlsx")


def _sheet_xml(path: Path) -> bytes:
    import zipfile

    with zipfile.ZipFile(path) as archive:
        return b"".join(
            archive.read(name) for name in archive.namelist() if name.startswith("xl/worksheets/")
        )


@pytest.mark.parametrize(
    ("encoding", "text"),
    [
        ("utf-8", "Zoë,Müller"),
        ("utf-8-sig", "Zoë,Müller"),
        ("cp1252", "Zoë,Müller"),
        ("utf-16", "Zoë,Müller"),
    ],
)
async def test_encodings(
    call: ToolCall, sample: Path, files: Path, encoding: str, text: str
) -> None:
    await _import(call, files, text + "\r\n", encoding=encoding, file_encoding=encoding)
    assert [cell.value for cell in _sheet(files)[1]] == ["Zoë", "Müller"]


async def test_utf8_import_accepts_a_byte_order_mark(
    call: ToolCall, sample: Path, files: Path
) -> None:
    await _import(call, files, "Zoë,x\r\n", file_encoding="utf-8-sig")
    assert _sheet(files)["A1"].value == "Zoë"


async def test_wrong_encoding_says_what_to_try(
    call_error: ToolCall, sample: Path, files: Path
) -> None:
    _csv(files, "Zoë\r\n", encoding="cp1252")
    message = await call_error("import_csv", path="sales.xlsx", csv_path="in.csv", sheet="N")
    assert "not valid utf-8" in message and "cp1252" in message


@pytest.mark.parametrize(
    ("header", "expected"),
    [("a;b;c", ";"), ("a\tb\tc", "\t"), ("a|b|c", "|"), ('"a,x,y";b;c', ";"), ("abc", ",")],
)
async def test_delimiter_is_detected_from_the_first_record(
    call: ToolCall, sample: Path, files: Path, header: str, expected: str
) -> None:
    await _import(call, files, header + "\r\n")
    assert len([cell.value for cell in _sheet(files)[1] if cell.value is not None]) == (
        1 if expected == "," else 3
    )


async def test_quotes_and_line_breaks_inside_fields(
    call: ToolCall, sample: Path, files: Path
) -> None:
    await _import(call, files, 'a,"line one\r\nline ""two"""\r\nx,y\r\n')
    sheet = _sheet(files)
    assert sheet["B1"].value == 'line one\nline "two"'
    assert sheet["A2"].value == "x"


async def test_import_into_an_existing_sheet_at_a_cell(
    call: ToolCall, sample: Path, files: Path
) -> None:
    _csv(files, "1,2\r\n\r\n3,\r\n")
    result = await call(
        "import_csv", path="sales.xlsx", csv_path="in.csv", sheet="Data", at="C2", delimiter="comma"
    )
    assert result["range"] == "C2:D4"
    sheet = load_workbook(files / "sales.xlsx")["Data"]
    assert (sheet["C2"].value, sheet["D2"].value, sheet["C4"].value) == (1, 2, 3)
    assert sheet["D4"].value is None  # an empty field empties the cell
    assert sheet["A2"].value == "North"
    assert load_workbook(files / "sales.xlsx").sheetnames == ["Data", "Report"]


async def test_dates_widen_their_column(call: ToolCall, sample: Path, files: Path) -> None:
    await _import(call, files, "2026-01-31,2026-01-31 09:30\r\n")
    sheet = _sheet(files)
    assert sheet["B1"].number_format == "yyyy-mm-dd hh:mm:ss"
    assert 10 < sheet.column_dimensions["A"].width < sheet.column_dimensions["B"].width


async def test_the_workbook_is_unchanged_when_the_import_fails(
    call_error: ToolCall, sample: Path, files: Path
) -> None:
    before = sample.read_bytes()
    _csv(files, "a,b\r\nx\x01y,2\r\n")
    message = await call_error("import_csv", path="sales.xlsx", csv_path="in.csv", sheet="N")
    assert "control characters" in message
    assert sample.read_bytes() == before


@pytest.mark.parametrize("text", ["", "\r\n\r\n"])
async def test_an_empty_file_is_refused(
    call_error: ToolCall, sample: Path, files: Path, text: str
) -> None:
    _csv(files, text)
    message = await call_error("import_csv", path="sales.xlsx", csv_path="in.csv", sheet="N")
    assert "no data" in message


async def test_bad_arguments_are_errors(call_error: ToolCall, sample: Path, files: Path) -> None:
    _csv(files, "a\r\n")
    base = {"path": "sales.xlsx", "csv_path": "in.csv"}
    assert "does not exist" in await call_error(
        "import_csv", **{**base, "csv_path": "nope.csv"}, sheet="N"
    )
    assert "1 to 31" in await call_error("import_csv", **base, sheet="x" * 40)
    assert "Invalid arguments" in await call_error("import_csv", **base, sheet="N", delimiter=";")
    _csv(files, "a,b\r\n")
    assert "does not fit" in await call_error("import_csv", **base, sheet="Data", at="XFD1")
    assert await call_error("import_csv", **base, sheet="N", at="nonsense")


@pytest.fixture
async def small(files: Path) -> AsyncIterator[Client]:
    settings = Settings(allowed_dirs=[files], limits=Limits(max_cells=6, max_file_bytes=20_000))
    async with Client(create_server(settings)) as client:
        yield client


async def test_cell_and_file_size_limits(small: Client, sample: Path, files: Path) -> None:
    _csv(files, "1,2,3\r\n4,5,6\r\n7,8,9\r\n")
    result = await small.call_tool(
        "import_csv", {"path": "sales.xlsx", "csv_path": "in.csv", "sheet": "N"}
    )
    assert result.is_error and "more than 6 cells" in error_text(result)
    _csv(files, "x" * 30_000)
    result = await small.call_tool(
        "import_csv", {"path": "sales.xlsx", "csv_path": "in.csv", "sheet": "N"}
    )
    assert result.is_error and "limit is 20,000" in error_text(result)
    assert "N" not in load_workbook(files / "sales.xlsx").sheetnames


async def test_export_is_limited_by_max_cells(small: Client, files: Path) -> None:
    workbook = Workbook()
    workbook.active.append([1, 2, 3])  # type: ignore[union-attr]
    workbook.active.append([4, 5, 6])  # type: ignore[union-attr]
    workbook.active.append([7, 8, 9])  # type: ignore[union-attr]
    workbook.save(files / "big.xlsx")
    result = await small.call_tool(
        "export_csv", {"path": "big.xlsx", "sheet": "Sheet", "csv_path": "out.csv"}
    )
    assert result.is_error and "more than 6 cells" in error_text(result)
    assert not (files / "out.csv").exists()


@pytest.mark.parametrize(
    "csv_path", ["../outside.csv", "sub/../../outside.csv", "notes.txt", "data.xlsx", "C:/x.csv"]
)
async def test_import_and_export_use_the_path_gate(
    call_error: ToolCall, sample: Path, files: Path, csv_path: str
) -> None:
    (files.parent / "outside.csv").write_bytes(b"secret\r\n")
    message = await call_error("import_csv", path="sales.xlsx", csv_path=csv_path, sheet="N")
    assert "outside" in message or "must point to a CSV" in message or "drive" in message
    message = await call_error("export_csv", path="sales.xlsx", sheet="Data", csv_path=csv_path)
    assert "outside" in message or "must point to a CSV" in message or "drive" in message
    assert "secret" not in message
    assert (files.parent / "outside.csv").read_bytes().decode() == "secret\r\n"


async def test_symlinks_out_of_the_root_are_refused(
    call_error: ToolCall, sample: Path, files: Path
) -> None:
    secret = files.parent / "secret.csv"
    secret.write_bytes(b"secret\r\n")
    try:
        (files / "link.csv").symlink_to(secret)
    except OSError:
        pytest.skip("symlinks are not available")
    message = await call_error("import_csv", path="sales.xlsx", csv_path="link.csv", sheet="N")
    assert "outside" in message
    message = await call_error(
        "export_csv", path="sales.xlsx", sheet="Data", csv_path="link.csv", overwrite=True
    )
    assert "outside" in message
    assert secret.read_bytes().decode() == "secret\r\n"


async def test_export_writes_raw_values_with_iso_dates(
    call: ToolCall, sample: Path, files: Path
) -> None:
    result = await call("export_csv", path="sales.xlsx", sheet="Data", csv_path="out.csv")
    assert result == {"path": "out.csv", "sheet": "Data", "range": "A1:D5"}
    lines = (files / "out.csv").read_bytes().decode().split("\r\n")
    assert lines[:2] == ["Region,Product,Units,Price", "North,Apples,10,1.5"]


@pytest.fixture
def rich(files: Path) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    assert sheet is not None
    sheet.title = "Rich"
    sheet.append(["Name", "Amount", "Day", "Ok", "Note"])
    sheet.append(['Zoë, "Z"\nline', 1234.5, dt.date(2026, 1, 31), True, "=1+1"])
    sheet.append(["+15551234", -2, dt.datetime(2026, 1, 31, 9, 30), False, None])
    sheet.append(["x", "=B2*2", None, None, "@cmd"])
    sheet["B2"].number_format = "#,##0.00"
    sheet["C2"].number_format = "mmm d, yyyy"
    sheet["B3"].number_format = "0.0%"
    sheet["E2"].data_type = "s"
    path = files / "rich.xlsx"
    workbook.save(path)
    return path


async def test_export_quotes_and_neutralises_formula_text(
    call: ToolCall, rich: Path, files: Path
) -> None:
    await call("export_csv", path="rich.xlsx", sheet="Rich", csv_path="out.csv")
    text = (files / "out.csv").read_bytes().decode("utf-8")
    assert text == (
        "Name,Amount,Day,Ok,Note\r\n"
        '"Zoë, ""Z""\nline",1234.5,2026-01-31,TRUE,\'=1+1\r\n'
        "'+15551234,-2,2026-01-31T09:30:00,FALSE,\r\n"
        "x,2469,,,'@cmd\r\n"
    )  # a number is not prefixed; there is no BOM


async def test_export_without_escaping_writes_text_as_is(
    call: ToolCall, rich: Path, files: Path
) -> None:
    await call(
        "export_csv", path="rich.xlsx", sheet="Rich", csv_path="out.csv", escape_formulas=False
    )
    text = (files / "out.csv").read_bytes().decode("utf-8")
    assert ",=1+1" in text and "\r\n+15551234," in text


async def test_export_formatted_shows_what_excel_shows(
    call: ToolCall, rich: Path, files: Path
) -> None:
    await call(
        "export_csv", path="rich.xlsx", sheet="Rich", csv_path="out.csv", formatted=True,
        range="B2:C3",
    )  # fmt: skip
    assert (files / "out.csv").read_bytes().decode("utf-8") == (
        '"1,234.50","Jan 31, 2026"\r\n-200.0%,2026-01-31 9:30:00\r\n'
    )


async def test_export_formatted_shows_elapsed_time_as_excel_does(
    call: ToolCall, files: Path
) -> None:
    workbook = Workbook()
    sheet = workbook.active
    assert sheet is not None
    sheet.title = "Hours"
    column = [
        (0.5, "[h]:mm"),
        (1.5, "[h]:mm"),
        (100, "[h]:mm"),
        (0.0625, "[h]:mm:ss"),
        (1.5, "h:mm"),
    ]
    for row, (value, number_format) in enumerate(column, start=1):
        sheet.cell(row, 1, value).number_format = number_format
    workbook.save(files / "hours.xlsx")
    await call(
        "export_csv", path="hours.xlsx", sheet="Hours", csv_path="out.csv", formatted=True
    )  # a timesheet total: 36 hours shows as 36:00
    assert (files / "out.csv").read_bytes().decode("utf-8") == (
        "12:00\r\n36:00\r\n2400:00\r\n1:30:00\r\n12:00\r\n"
    )


async def test_export_formatted_writes_hashes_where_excel_cannot_show_a_number(
    call: ToolCall, files: Path
) -> None:
    workbook = Workbook()
    sheet = workbook.active
    assert sheet is not None
    sheet.title = "Odd"
    column = [
        (-0.5, "[h]:mm"),
        (3000000, "[h]:mm"),
        (-1, "yyyy-mm-dd"),
        (50, "[>100]0;[<0]0"),
        (-0.5, "h:mm"),
    ]
    for row, (value, number_format) in enumerate(column, start=1):
        sheet.cell(row, 1, value).number_format = number_format
    workbook.save(files / "odd.xlsx")
    await call(
        "export_csv", path="odd.xlsx", sheet="Odd", csv_path="out.csv", formatted=True
    )  # Excel's own Save As CSV writes 255 #s for each, whatever the column width
    assert (files / "out.csv").read_bytes().decode("utf-8") == ("#" * 255 + "\r\n") * 5


async def test_export_formatted_refuses_a_format_excel_shows_inconsistently(
    call_error: ToolCall, files: Path
) -> None:
    workbook = Workbook()
    sheet = workbook.active
    assert sheet is not None
    sheet.cell(1, 1, 1.5).number_format = "d [h]:mm"
    workbook.save(files / "days.xlsx")
    message = await call_error(
        "export_csv", path="days.xlsx", sheet="Sheet", csv_path="out.csv", formatted=True
    )
    assert "A1 cannot be written as displayed" in message
    assert "formatted=false" in message


async def test_export_formatted_reads_a_language_tag_in_a_currency_format(
    call: ToolCall, call_error: ToolCall, files: Path
) -> None:
    # Excel writes some currency formats with a language tag, not a hex LCID:
    # [$$-en-US]#,##0.00. Another language changes dates, not numbers.
    workbook = Workbook()
    sheet = workbook.active
    assert sheet is not None
    sheet.cell(1, 1, 85000).number_format = "[$$-en-US]#,##0.00"
    workbook.save(files / "en.xlsx")
    await call("export_csv", path="en.xlsx", sheet="Sheet", csv_path="en.csv", formatted=True)
    assert (files / "en.csv").read_bytes().decode("utf-8") == '"$85,000.00"\r\n'

    sheet.cell(1, 1, 85000).number_format = "[$$-es-CO]#,##0"
    workbook.save(files / "co.xlsx")
    await call("export_csv", path="co.xlsx", sheet="Sheet", csv_path="co.csv", formatted=True)
    assert (files / "co.csv").read_bytes().decode("utf-8") == '"$85,000"\r\n'

    sheet.cell(1, 1, 45000).number_format = "[$-es-CO]d mmmm"
    workbook.save(files / "es.xlsx")
    message = await call_error(
        "export_csv", path="es.xlsx", sheet="Sheet", csv_path="es.csv", formatted=True
    )
    assert "A1 cannot be written as displayed" in message
    assert "number format for another language" in message
    assert "formatted=false" in message
    assert not (files / "es.csv").exists()


async def test_export_formatted_applies_the_text_section_to_text(
    call: ToolCall, files: Path
) -> None:
    # Excel shows a text cell through the format's text section: @" kg" adds the unit,
    # and a four-section format uses its fourth section for text, and for booleans.
    # Text under a numeric format stays as it is.
    workbook = Workbook()
    sheet = workbook.active
    assert sheet is not None
    column = [
        ("Café pergamino", '@" kg"'),
        ("Café pergamino", '"Product: "@'),
        ("Café pergamino", '#,##0;-#,##0;"zero";@" kg"'),
        ("Café pergamino", '"<< "@" >>"'),
        ("00123", '@" kg"'),
        ("plain", "#,##0.00"),
        ("plain", "[$$-es-CO]#,##0"),
        ("plain", "[$@-409]#,##0"),
        ("plain", "_@"),
        ("plain", "*@"),
        ("plain", '"@"'),
        (True, '@" kg"'),
        ("+abc", '@" kg"'),
    ]
    for row, (value, number_format) in enumerate(column, start=1):
        sheet.cell(row, 1, value).number_format = number_format
    workbook.save(files / "text.xlsx")
    await call("export_csv", path="text.xlsx", sheet="Sheet", csv_path="out.csv", formatted=True)
    assert (files / "out.csv").read_bytes().decode("utf-8") == (
        "Café pergamino kg\r\n"
        "Product: Café pergamino\r\n"
        "Café pergamino kg\r\n"
        "<< Café pergamino >>\r\n"
        "00123 kg\r\n"
        "plain\r\n"
        "plain\r\n"
        "plain\r\n"
        "plain\r\n"
        "plain\r\n"
        "plain\r\n"
        "TRUE kg\r\n"
        "'+abc kg\r\n"
    )


async def test_export_computes_formulas_and_pads_ranges(
    call: ToolCall, rich: Path, files: Path
) -> None:
    result = await call(
        "export_csv", path="rich.xlsx", sheet="Rich", csv_path="out.csv", range="A4:C5"
    )
    assert result["range"] == "A4:C5"
    assert (files / "out.csv").read_bytes().decode("utf-8") == "x,2469,\r\n,,\r\n"


async def test_encodings_and_delimiters_on_export(call: ToolCall, rich: Path, files: Path) -> None:
    await call(
        "export_csv", path="rich.xlsx", sheet="Rich", csv_path="a.csv", range="A2:B2",
        encoding="utf-8-sig", delimiter="semicolon",
    )  # fmt: skip
    raw = (files / "a.csv").read_bytes()
    assert raw.startswith(b"\xef\xbb\xbf") and raw.decode("utf-8-sig").endswith(";1234.5\r\n")
    await call(
        "export_csv", path="rich.xlsx", sheet="Rich", csv_path="b.tsv", range="A3:B3",
        encoding="cp1252", delimiter="tab",
    )  # fmt: skip
    assert (files / "b.tsv").read_bytes() == b"'+15551234\t-2\r\n"
    await call(
        "export_csv", path="rich.xlsx", sheet="Rich", csv_path="c.csv", range="A2:A2",
        encoding="utf-16",
    )  # fmt: skip
    assert (files / "c.csv").read_bytes().decode("utf-16").startswith('"Zoë')


async def test_export_refuses_what_the_encoding_cannot_hold(
    call_error: ToolCall, files: Path
) -> None:
    workbook = Workbook()
    workbook.active.append(["日本"])  # type: ignore[union-attr]
    workbook.save(files / "jp.xlsx")
    message = await call_error(
        "export_csv", path="jp.xlsx", sheet="Sheet", csv_path="o.csv", encoding="cp1252"
    )
    assert "cannot hold" in message
    assert not (files / "o.csv").exists()


async def test_export_will_not_replace_a_file_unless_asked(
    call: ToolCall, call_error: ToolCall, sample: Path, files: Path
) -> None:
    (files / "out.csv").write_bytes(b"keep\r\n")
    message = await call_error("export_csv", path="sales.xlsx", sheet="Data", csv_path="out.csv")
    assert "already exists" in message
    assert (files / "out.csv").read_bytes().decode() == "keep\r\n"
    await call("export_csv", path="sales.xlsx", sheet="Data", csv_path="out.csv", overwrite=True)
    assert (files / "out.csv").read_bytes().decode().startswith("Region,")
    assert not list(files.glob(".~*"))


async def test_export_of_an_unknown_sheet_or_workbook_is_an_error(
    call_error: ToolCall, sample: Path
) -> None:
    assert "Available sheets" in await call_error(
        "export_csv", path="sales.xlsx", sheet="Nope", csv_path="o.csv"
    )
    assert "does not exist" in await call_error(
        "export_csv", path="gone.xlsx", sheet="Data", csv_path="o.csv"
    )


async def test_export_then_import_round_trips(call: ToolCall, sample: Path, files: Path) -> None:
    await call("export_csv", path="sales.xlsx", sheet="Data", csv_path="out.csv")
    await call("import_csv", path="sales.xlsx", csv_path="out.csv", sheet="Copy")
    book = load_workbook(files / "sales.xlsx")
    assert [[c.value for c in row] for row in book["Copy"].iter_rows()] == [
        [c.value for c in row] for row in book["Data"].iter_rows()
    ]


async def test_csv_tools_are_listed_and_hidden_in_read_only_mode(
    client: Client, files: Path
) -> None:
    tools = {tool.name: tool for tool in (await client.list_tools()).tools}
    for name in ("import_csv", "export_csv"):
        annotations = tools[name].annotations
        assert annotations and not annotations.read_only_hint and annotations.destructive_hint
        assert annotations.open_world_hint is False
    assert tools["import_csv"].input_schema["required"] == ["path", "csv_path", "sheet"]
    assert tools["export_csv"].input_schema["properties"]["delimiter"]["enum"] == [
        "comma", "semicolon", "tab", "pipe",
    ]  # fmt: skip
    async with Client(create_server(Settings(allowed_dirs=[files], read_only=True))) as read_only:
        names = {tool.name for tool in (await read_only.list_tools()).tools}
    assert not {"import_csv", "export_csv"} & names


async def test_export_prefixes_numbers_whose_format_shows_them_as_a_formula(
    call: ToolCall, files: Path
) -> None:
    # Text in a number format is shown as it is, so the format "=1+1" shows any number as
    # =1+1; the check of the cell's own value never saw that (GHSA-q8w9-f97w-q5j5).
    workbook = Workbook()
    sheet = workbook.worksheets[0]
    cases = [
        (1, '"=1+1"', "'=1+1"),
        (1, '"+1+1"', "'+1+1"),
        (1, '"@SUM(1)"', "'@SUM(1)"),
        (1, '"-1+1"', "'-1+1"),
        (1, '"\t=1"', "'\t=1"),
        (0, '"=A";"=B";"=C"', "'=C"),
        (45000, '"=1"yyyy', "'=12023"),
        (5, "+0;-0", "+5"),
        (-5, "+0;-0", "-5"),
        (-1234, "0.00E+00", "-1.23E+03"),
        (-1234, "$#,##0.00", "-$1,234.00"),
        (-5, '0 "kg"', "-5 kg"),
        (-0.05, "0%", "-5%"),
        (-5, "General", "-5"),
    ]
    for row, (value, number_format, _) in enumerate(cases, start=1):
        sheet.cell(row, 1, value).number_format = number_format
    workbook.save(files / "formats.xlsx")

    for escape, expected in [(True, [shown for *_, shown in cases]), (False, None)]:
        await call(
            "export_csv",
            path="formats.xlsx",
            sheet="Sheet",
            csv_path="out.csv",
            formatted=True,
            escape_formulas=escape,
            overwrite=True,
        )
        written = (files / "out.csv").read_bytes().decode()
        fields = [line.strip('"') for line in written.split("\r\n")[:-1]]
        if expected is None:
            assert fields[0] == "=1+1" and fields[6] == "=12023"
        else:
            assert fields == expected


async def test_import_empty_field_on_covered_merged_cell_is_refused(
    call_error: ToolCall, files: Path
) -> None:
    workbook = Workbook()
    sheet = workbook.worksheets[0]
    sheet.merge_cells("A1:B1")
    path = files / "merged.xlsx"
    workbook.save(path)
    before = path.read_bytes()

    _csv(files, "x,\r\n")
    message = await call_error(
        "import_csv", path="merged.xlsx", csv_path="in.csv", sheet="Sheet", at="A1"
    )
    assert "B1 is inside a merged range" in message
    assert path.read_bytes() == before


async def test_export_csv_formatted_accepts_bare_currency_symbols(
    call: ToolCall, files: Path
) -> None:
    workbook = Workbook()
    sheet = workbook.worksheets[0]
    cases = [
        (1234.5, "€#,##0.00", "€1,234.50"),
        (-1234.5, "€#,##0.00", "-€1,234.50"),
        (99.5, "£#,##0.00", "£99.50"),
        (1000, "¥#,##0", "¥1,000"),
    ]
    for row, (value, fmt, _) in enumerate(cases, start=1):
        sheet.cell(row, 1, value).number_format = fmt
    workbook.save(files / "currencies.xlsx")

    await call(
        "export_csv",
        path="currencies.xlsx",
        sheet="Sheet",
        csv_path="currencies.csv",
        formatted=True,
        overwrite=True,
    )
    written = (files / "currencies.csv").read_bytes().decode()
    fields = [line.strip('"') for line in written.split("\r\n")[:-1]]
    assert fields == [expected for *_, expected in cases]


async def test_export_formatted_shows_builtin_accounting_and_time_formats(
    call: ToolCall, files: Path
) -> None:
    """Formats 44 and 47, which a file names by number only. As Excel's Save As CSV writes them."""
    workbook = Workbook()
    sheet = workbook.worksheets[0]
    for row, value in enumerate((-1234.5, 1234.5, 0, "txt"), start=1):
        sheet.cell(row, 1, value).number_format = BUILTIN_FORMATS[44]
    sheet.cell(5, 1, 0.0432).number_format = BUILTIN_FORMATS[47]
    workbook.save(files / "builtin.xlsx")
    target = {"path": "builtin.xlsx", "sheet": "Sheet"}
    await call("export_csv", **target, csv_path="builtin.csv", formatted=True)
    written = (files / "builtin.csv").read_bytes().decode()
    assert written.split("\r\n")[:-1] == [
        '" $(1,234.50)"',
        '" $1,234.50 "',
        " $-   ",
        " txt ",
        "02:12.5",
    ]


@pytest.mark.parametrize("symbol", ["▲", "\u2013", "•", "°", "±", "№", "™", "|", "`", "]"])
def test_symbols_in_a_number_format_are_shown_as_they_are(symbol: str) -> None:
    assert format_number(1234.5, f"{symbol}#,##0.00") == f"{symbol}1,234.50"
    assert format_number(1234.5, f"#,##0.00{symbol}") == f"1,234.50{symbol}"


@pytest.mark.parametrize("stored", [False, True], ids=["not_stored", "stored"])
async def test_export_formatted_keeps_text_cells_as_text_under_date_formats(
    call: ToolCall, files: Path, stored: bool
) -> None:
    workbook = Workbook()
    sheet = workbook.worksheets[0]
    cases: list[tuple[str | dt.date, str, str, str]] = [
        ("12", "s", "yyyy-mm-dd", "12"),
        ("1234", "s", "hh:mm", "1234"),
        ("20250101", "s", "mmm d, yyyy", "20250101"),
        ("2025-01-15", "s", "mmm d, yyyy", "2025-01-15"),
        ("2025-01-15", "s", 'mmm d, yyyy;;;"Note: "@', "Note: 2025-01-15"),
        ("1885-05-12", "s", "yyyy-mm-dd", "1885-05-12"),
        ("2025-01-15T10:00:00Z", "s", "yyyy-mm-dd", "2025-01-15T10:00:00Z"),
        ('="2025-01-15"', "f", "mmm d, yyyy", "2025-01-15"),
        ('="12"', "f", "yyyy-mm-dd", "12"),
        ('="2025-01-15"', "f", 'mmm d, yyyy;;;"Note: "@', "Note: 2025-01-15"),
        (dt.date(2025, 1, 15), "d", "mmm d, yyyy", '"Jan 15, 2025"'),
        ("=DATE(2025,1,15)", "f", "mmm d, yyyy", '"Jan 15, 2025"'),
    ]
    for row, (value, data_type, fmt, _) in enumerate(cases, start=1):
        cell = sheet.cell(row, 1, value)
        if data_type == "s":
            cell.data_type = "s"
        cell.number_format = fmt
    workbook.save(files / "date_text.xlsx")
    if stored:
        await call("write_range", path="date_text.xlsx", sheet="Sheet", at="C1", rows=[["note"]])

    await call(
        "export_csv",
        path="date_text.xlsx",
        sheet="Sheet",
        range=f"A1:A{len(cases)}",
        csv_path="date_text.csv",
        formatted=True,
    )
    lines = (files / "date_text.csv").read_bytes().decode("utf-8").split("\r\n")[:-1]
    assert lines == [expected for *_, expected in cases]

    await call(
        "copy_range",
        path="date_text.xlsx",
        sheet="Sheet",
        range="A8:A9",
        at="B8",
        paste="values",
    )
    pasted = load_workbook(files / "date_text.xlsx")["Sheet"]
    assert (pasted["B8"].value, pasted["B8"].data_type) == ("2025-01-15", "s")
    assert (pasted["B9"].value, pasted["B9"].data_type) == ("12", "s")


@pytest.mark.parametrize("stored", [False, True], ids=["not_stored", "stored"])
async def test_export_formatted_keeps_error_cells_unformatted(
    call: ToolCall, files: Path, stored: bool
) -> None:
    workbook = Workbook()
    sheet = workbook.worksheets[0]
    cases: list[tuple[str, str, str, str]] = [
        ("=1/0", "f", '@" kg"', "#DIV/0!"),
        ("=1/0", "f", BUILTIN_FORMATS[44], "#DIV/0!"),
        ("#N/A", "e", '0;0;0;"Text: "@', "#N/A"),
        ("#DIV/0!", "s", '@" kg"', "#DIV/0! kg"),
    ]
    for row, (value, data_type, fmt, _) in enumerate(cases, start=1):
        cell = sheet.cell(row, 1, value)
        if data_type in ("e", "s"):
            cell.data_type = data_type
        cell.number_format = fmt
    workbook.save(files / "errors.xlsx")
    if stored:
        await call("write_range", path="errors.xlsx", sheet="Sheet", at="C1", rows=[["note"]])

    await call(
        "export_csv",
        path="errors.xlsx",
        sheet="Sheet",
        range=f"A1:A{len(cases)}",
        csv_path="errors.csv",
        formatted=True,
    )
    lines = (files / "errors.csv").read_bytes().decode("utf-8").split("\r\n")[:-1]
    assert lines == [expected for *_, expected in cases]


async def test_export_formatted_preserves_uncached_spilled_elapsed_time(
    call: ToolCall, files: Path
) -> None:
    workbook = Workbook()
    sheet = workbook.worksheets[0]
    sheet["A1"] = ArrayFormula(ref="A1", text="=_xlfn.VSTACK(1,0.5)")
    sheet["A1"].number_format = "General"
    sheet["A2"].number_format = "[h]:mm"
    workbook.save(files / "spill_elapsed.xlsx")

    await call(
        "export_csv",
        path="spill_elapsed.xlsx",
        sheet="Sheet",
        range="A2",
        csv_path="spill_elapsed.csv",
        formatted=True,
    )
    assert (files / "spill_elapsed.csv").read_bytes().decode("utf-8") == "12:00\r\n"


async def test_export_formatted_shows_spilled_dates_in_the_format_of_their_cell(
    call: ToolCall, files: Path
) -> None:
    workbook = Workbook()
    sheet = workbook.worksheets[0]
    sheet["A1"] = ArrayFormula(ref="A1", text="=_xlfn.VSTACK(45672.5,45672.25,0.5,45672,0.5)")
    sheet["A1"].number_format = "yyyy-mm-dd"
    for row, number_format in enumerate(["General", "0.00%", "0.0", "hh:mm"], start=2):
        sheet.cell(row, 1).number_format = number_format
    workbook.save(files / "spill_dates.xlsx")

    await call(
        "export_csv",
        path="spill_dates.xlsx",
        sheet="Sheet",
        range="A1:A5",
        csv_path="spill_dates.csv",
        formatted=True,
    )
    lines = (files / "spill_dates.csv").read_text().splitlines()
    assert lines == ["2025-01-15", "45672.25", "50.00%", "45672.0", "12:00"]


async def test_export_formatted_shows_iso_date_cells_as_numbers(
    call: ToolCall, files: Path
) -> None:
    workbook = Workbook(iso_dates=True)
    sheet = workbook.worksheets[0]
    moment = dt.datetime(2025, 1, 15, 6)
    formats = ["General", "0.00", '0;0;0;"Text: "@', "yyyy-mm-dd"]
    for column, number_format in enumerate(formats, start=1):
        sheet.cell(1, column, moment).number_format = number_format
    workbook.save(files / "iso.xlsx")

    await call(
        "export_csv",
        path="iso.xlsx",
        sheet="Sheet",
        csv_path="iso.csv",
        formatted=True,
    )
    assert (files / "iso.csv").read_text() == "45672.25,45672.25,45672,2025-01-15\n"


async def test_export_formatted_shows_booleans_in_the_text_section(
    call: ToolCall, files: Path
) -> None:
    workbook = Workbook()
    sheet = workbook.worksheets[0]
    for column, number_format in enumerate(["0.00", '@" kg"', '0;0;0;"="@', ";;;"], start=1):
        sheet.cell(1, column, True).number_format = number_format
        sheet.cell(2, column, "=1>2").number_format = number_format
    workbook.save(files / "booleans.xlsx")

    await call(
        "export_csv",
        path="booleans.xlsx",
        sheet="Sheet",
        csv_path="booleans.csv",
        formatted=True,
    )
    lines = (files / "booleans.csv").read_text().splitlines()
    assert lines == ["TRUE,TRUE kg,'=TRUE,", "FALSE,FALSE kg,'=FALSE,"]
