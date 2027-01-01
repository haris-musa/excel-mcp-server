import random
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.hyperlink import Hyperlink

from excel_mcp.operations.line_edit_rules import _Group, _relocate
from excel_mcp.operations.shifting import Shifter
from excel_mcp.package.lines import LineEdit
from excel_mcp.refs import CellRange
from excel_mcp.rewrite import Mover
from tests.conftest import ToolCall

pytestmark = pytest.mark.anyio


async def insert(call: ToolCall, sheet: str, axis: str, at: int, count: int = 1) -> None:
    await call(
        "insert_rows_or_columns", path="sales.xlsx", sheet=sheet, axis=axis, start=at, count=count
    )


async def delete(call: ToolCall, sheet: str, axis: str, at: int, count: int = 1) -> None:
    await call(
        "delete_rows_or_columns", path="sales.xlsx", sheet=sheet, axis=axis, start=at, count=count
    )


async def test_formulas_everywhere_follow_the_move(call: ToolCall, sample: Path) -> None:
    await call(
        "write_range",
        path="sales.xlsx",
        sheet="Data",
        at="F1",
        rows=[["=B3+A5"], ["=SUM(C2:C5)"], ["=SUM(C:C)"], ["=$C$5*D$2"]],
    )
    await call(
        "write_range",
        path="sales.xlsx",
        sheet="Report",
        at="A1",
        rows=[["=Data!C3+Data!C5"], ["=SUM(Data!C2:C5)"], ["=A1+1"]],
    )
    await insert(call, "Data", "rows", 4, 3)
    data, report = load_workbook(sample)["Data"], load_workbook(sample)["Report"]
    assert [data[f"F{row}"].value for row in (1, 2, 3, 7)] == [
        "=B3+A8",
        "=SUM(C2:C8)",
        "=SUM(C:C)",
        "=$C$8*D$2",
    ]
    assert [report[f"A{row}"].value for row in (1, 2, 3)] == [
        "=Data!C3+Data!C8",
        "=SUM(Data!C2:C8)",
        "=A1+1",
    ]
    assert data["A7"].value == "North"
    assert data["A4"].value is None


async def test_deleted_cells_become_ref_errors(call: ToolCall, sample: Path) -> None:
    await call(
        "write_range",
        path="sales.xlsx",
        sheet="Report",
        at="A1",
        rows=[["=Data!C3"], ["=SUM(Data!C2:C4)"], ["=SUM(Data!C3:C4)"], ["=Data!C5"]],
    )
    await delete(call, "Data", "rows", 3, 2)
    report = load_workbook(sample)["Report"]
    assert [report[f"A{row}"].value for row in (1, 2, 3, 4)] == [
        "=Data!#REF!",
        "=SUM(Data!C2:C2)",
        "=SUM(Data!#REF!)",
        "=Data!C3",
    ]


async def test_columns(call: ToolCall, sample: Path) -> None:
    await call(
        "write_range",
        path="sales.xlsx",
        sheet="Data",
        at="F2",
        rows=[["=C2+D2", "=SUM(B2:D2)", "=B2"]],
    )
    await delete(call, "Data", "columns", 2)
    data = load_workbook(sample)["Data"]
    assert [data[f"{column}2"].value for column in "EFG"] == ["=B2+C2", "=SUM(B2:C2)", "=#REF!"]
    await insert(call, "Data", "columns", 1, 2)
    moved = load_workbook(sample)["Data"]
    assert [moved[f"{column}2"].value for column in "GHI"] == ["=D2+E2", "=SUM(D2:E2)", "=#REF!"]


async def test_names_rules_merges_and_layout(call: ToolCall, sample: Path) -> None:
    await call("set_defined_name", path="sales.xlsx", name="Units", refers_to="Data!$C$2:$C$5")
    await call(
        "set_defined_name", path="sales.xlsx", name="Local", refers_to="Data!$A$3", sheet="Report"
    )
    await call(
        "add_conditional_format",
        path="sales.xlsx",
        sheet="Data",
        range="A3:D5",
        rule={"type": "formula", "formula": "=$C3>5", "fill_color": "FF0000"},
    )
    await call(
        "add_data_validation",
        path="sales.xlsx",
        sheet="Data",
        range="C3:C5",
        rule={"type": "whole", "operator": "lessThan", "minimum": "$C$2"},
    )
    await call("merge_cells", path="sales.xlsx", sheet="Data", range="F3:G4")
    await call(
        "set_sheet_layout",
        path="sales.xlsx",
        sheet="Data",
        layout={
            "freeze_panes": "A3",
            "row_heights_pt": {"3": 30},
            "print_setup": {"print_area": "A1:D5", "title_rows": "1:2"},
        },
    )
    await insert(call, "Data", "rows", 2)
    data = load_workbook(sample)["Data"]
    book = load_workbook(sample)
    assert book.defined_names["Units"].attr_text == "Data!$C$3:$C$6"
    assert book["Report"].defined_names["Local"].attr_text == "Data!$A$4"
    assert [str(entry.sqref) for entry in data.conditional_formatting] == ["A4:D6"]
    assert data.conditional_formatting._cf_rules  # pyright: ignore[reportAttributeAccessIssue]
    rule = next(iter(data.conditional_formatting)).rules[0]
    assert rule.formula == ["$C4>5"]
    validation = data.data_validations.dataValidation[0]
    assert (str(validation.sqref), validation.formula1) == ("C4:C6", "$C$3")
    assert [str(area) for area in data.merged_cells.ranges] == ["F4:G5"]
    assert data.freeze_panes == "A4"
    assert data.row_dimensions[4].height == 30
    assert data.print_area == "'Data'!$A$1:$D$6"
    assert data.print_title_rows == "$1:$3"


async def test_conditional_format_split_by_a_deleted_first_row(
    call: ToolCall, sample: Path
) -> None:
    await call(
        "add_conditional_format",
        path="sales.xlsx",
        sheet="Data",
        range="A3:C8",
        rule={"type": "formula", "formula": "=$A3>$B5", "fill_color": "FF0000"},
    )
    await delete(call, "Data", "rows", 3)
    entries = list(load_workbook(sample)["Data"].conditional_formatting)
    assert [(str(entry.sqref), entry.rules[0].formula) for entry in entries] == [
        ("A3:C7", ["$A3>$B5"])
    ]


async def test_conditional_format_split_in_the_middle(call: ToolCall, sample: Path) -> None:
    await call(
        "add_conditional_format",
        path="sales.xlsx",
        sheet="Data",
        range="A3:C8",
        rule={"type": "formula", "formula": "=$A3>$B5", "fill_color": "FF0000"},
    )
    await insert(call, "Data", "rows", 6)
    entries = list(load_workbook(sample)["Data"].conditional_formatting)
    found = {str(entry.sqref): entry.rules[0].formula for entry in entries}
    assert found == {"A3:C3 A7:C9": ["$A3>$B5"], "A4:C6": ["$A4>$B7"]}


async def test_chart_and_hyperlink_and_note_move(call: ToolCall, sample: Path) -> None:
    await call(
        "create_chart",
        path="sales.xlsx",
        sheet="Report",
        source="Data!B1:C5",
        chart_type="column",
        at="B2",
    )
    await call("set_note", path="sales.xlsx", sheet="Data", cell="A3", text="hello")
    book = load_workbook(sample)
    book["Data"]["A4"].hyperlink = Hyperlink(ref="A4", location="Report!A1")
    book.save(sample)
    await insert(call, "Data", "rows", 3)
    await insert(call, "Report", "rows", 1)
    book = load_workbook(sample)
    chart = book["Report"]._charts[0]  # pyright: ignore[reportAttributeAccessIssue]
    assert chart.series[0].val.numRef.f == "'Data'!$C$2:$C$6"
    assert chart.anchor._from.row == 2
    assert book["Data"]["A4"].comment is not None
    assert book["Data"]["A5"].hyperlink.ref == "A5"


async def test_table_columns_and_structured_references(call: ToolCall, sample: Path) -> None:
    await call("set_table", path="sales.xlsx", sheet="Data", range="A1:D5", name="Sales")
    await call(
        "write_range",
        path="sales.xlsx",
        sheet="Report",
        at="A1",
        rows=[["=SUM(Sales[Units])"], ["=SUM(Sales[Price])"]],
    )
    await insert(call, "Data", "columns", 2)
    table = load_workbook(sample)["Data"].tables["Sales"]
    assert table.ref == "A1:E5"
    assert [column.name for column in table.tableColumns] == [
        "Region",
        "Column1",
        "Product",
        "Units",
        "Price",
    ]
    assert load_workbook(sample)["Data"]["B1"].value == "Column1"
    await delete(call, "Data", "columns", 4)
    book = load_workbook(sample)
    assert [c.name for c in book["Data"].tables["Sales"].tableColumns] == [
        "Region",
        "Column1",
        "Product",
        "Price",
    ]
    assert [book["Report"]["A1"].value, book["Report"]["A2"].value] == [
        "=SUM(#REF!)",
        "=SUM(Sales[Price])",
    ]


async def test_table_rows(call: ToolCall, call_error: ToolCall, sample: Path) -> None:
    await call("set_table", path="sales.xlsx", sheet="Data", range="A1:D5", name="Sales")
    message = await call_error(
        "delete_rows_or_columns", path="sales.xlsx", sheet="Data", axis="rows", start=1, count=2
    )
    assert "header row of table 'Sales'" in message
    await insert(call, "Data", "rows", 3)
    assert load_workbook(sample)["Data"].tables["Sales"].ref == "A1:D6"
    await delete(call, "Data", "rows", 2, 5)
    data = load_workbook(sample)["Data"]
    assert data.tables["Sales"].ref == "A1:D2"
    assert data["A2"].value is None  # Excel keeps one empty data row
    await delete(call, "Data", "rows", 1, 2)
    assert not load_workbook(sample)["Data"].tables


async def test_array_formulas_move_but_cannot_be_split(
    call: ToolCall, call_error: ToolCall, sample: Path
) -> None:
    book = load_workbook(sample)
    book["Report"]["A5"] = ArrayFormula("A5:A7", "=Data!C2:C4*2")
    book.save(sample)
    for tool in ("insert_rows_or_columns", "delete_rows_or_columns"):
        message = await call_error(tool, path="sales.xlsx", sheet="Report", axis="rows", start=6)
        assert "array formula in A5:A7" in message
    await insert(call, "Data", "rows", 2)
    await insert(call, "Report", "rows", 1)
    formula = load_workbook(sample)["Report"]["A6"].value
    assert isinstance(formula, ArrayFormula)
    assert (formula.ref, formula.text) == ("A6:A8", "=Data!C3:C5*2")


async def test_pivot_tables_move_and_cannot_be_split(
    call: ToolCall, call_error: ToolCall, sample: Path
) -> None:
    await call(
        "create_pivot_table",
        path="sales.xlsx",
        source="Data!A1:D5",
        row_fields=["Region"],
        value_fields=[{"field": "Units"}],
        sheet="Report",
        at="B3",
    )
    message = await call_error(
        "insert_rows_or_columns", path="sales.xlsx", sheet="Report", axis="rows", start=4
    )
    assert "PivotTable" in message
    await insert(call, "Report", "rows", 1)
    await insert(call, "Data", "rows", 3)
    pivot = load_workbook(sample)["Report"]._pivots[0]  # pyright: ignore[reportAttributeAccessIssue]
    assert pivot.location.ref == "B4:C7"
    assert pivot.cache.cacheSource.worksheetSource.ref == "A1:D6"


async def test_limits_and_paths(call: ToolCall, call_error: ToolCall, sample: Path) -> None:
    await call("write_range", path="sales.xlsx", sheet="Data", at="A1048500", rows=[[1]])
    message = await call_error(
        "insert_rows_or_columns", path="sales.xlsx", sheet="Data", axis="rows", start=1, count=1000
    )
    assert "past the last" in message
    outside = await call_error(
        "delete_rows_or_columns", path="../outside.xlsx", sheet="Data", axis="rows", start=1
    )
    assert "outside" in outside.lower() or "not allowed" in outside.lower()


async def test_nothing_is_saved_when_an_edit_is_refused(call_error: ToolCall, sample: Path) -> None:
    book = Workbook()
    book.worksheets[0]["A1"] = ArrayFormula("A1:A3", "=B1:B3")
    path = sample.parent / "array.xlsx"
    book.save(path)
    before = path.read_bytes()
    await call_error(
        "insert_rows_or_columns", path="array.xlsx", sheet="Sheet", axis="rows", start=2
    )
    assert path.read_bytes() == before


async def test_inserted_lines_inherit_sizes_and_rule_ranges(call: ToolCall, sample: Path) -> None:
    await call(
        "set_sheet_layout",
        path="sales.xlsx",
        sheet="Data",
        layout={
            "row_heights_pt": {"3": 30},
            "column_widths_chars": {"B": 20},
            "columns": [{"span": "D", "action": "hide"}],
            "rows": [{"span": "4", "action": "hide"}],
        },
    )
    await call(
        "add_data_validation",
        path="sales.xlsx",
        sheet="Data",
        range="A2:A5",
        rule={"type": "list", "options": ["a", "b"]},
    )
    await insert(call, "Data", "rows", 4)
    await insert(call, "Data", "rows", 6)
    await insert(call, "Data", "columns", 3)
    await insert(call, "Data", "columns", 6)
    data = load_workbook(sample)["Data"]
    heights = [data.row_dimensions[row].height for row in (3, 4, 5)]
    hidden = [bool(data.row_dimensions[row].hidden) for row in (4, 5, 6)]
    assert (heights, hidden) == ([30, 30, None], [False, True, False])
    assert data.column_dimensions["C"].width == 20 and not data.column_dimensions["C"].hidden
    assert data.column_dimensions["E"].hidden and not data.column_dimensions["F"].hidden
    assert str(data.data_validations.dataValidation[0].sqref) == "A2:A7"


async def test_insert_rows_skips_sort_condition_without_ref(call: ToolCall, files: Path) -> None:
    from openpyxl.worksheet.filters import SortCondition, SortState

    book = Workbook()
    sheet = book.worksheets[0]
    sheet.title = "Data"
    sheet.append(["Name", "Value"])
    sheet.append(["a", 1])
    sheet.append(["b", 2])
    sheet.auto_filter.ref = "A1:B3"
    sheet.auto_filter.sortState = SortState(ref="A2:B3", sortCondition=[SortCondition()])
    book.save(files / "sort_no_ref.xlsx")

    await call(
        "insert_rows_or_columns",
        path="sort_no_ref.xlsx",
        sheet="Data",
        axis="rows",
        start=2,
        count=1,
    )
    loaded = load_workbook(files / "sort_no_ref.xlsx")["Data"]
    assert loaded.auto_filter.ref == "A1:B4"
    assert loaded.auto_filter.sortState is not None
    assert loaded.auto_filter.sortState.ref == "A3:B4"


async def test_delete_sole_data_row_across_two_tables_is_refused(
    call_error: ToolCall, files: Path
) -> None:
    from openpyxl.worksheet.table import Table

    book = Workbook()
    sheet = book.worksheets[0]
    sheet.title = "T"
    sheet["A1"], sheet["B1"] = "K", "V"
    sheet["A2"], sheet["B2"] = "l1", 1
    sheet["A3"], sheet["B3"] = "l2", 2
    sheet["D1"], sheet["E1"] = "X", "Y"
    sheet["D2"], sheet["E2"] = "r1", 9
    sheet.add_table(Table(displayName="Left", ref="A1:B3"))
    sheet.add_table(Table(displayName="Right", ref="D1:E2"))
    path = files / "two_tables.xlsx"
    book.save(path)

    message = await call_error(
        "delete_rows_or_columns",
        path="two_tables.xlsx",
        sheet="T",
        axis="rows",
        start=2,
        count=1,
    )
    assert "cut through tables" in message
    loaded = load_workbook(path)["T"]
    assert (loaded["A2"].value, loaded["B2"].value) == ("l1", 1)
    assert (loaded["D2"].value, loaded["E2"].value) == ("r1", 9)


def _by_cell(groups: list[_Group]) -> dict[tuple[int, int], str]:
    formulas = {}
    for group in groups:
        row = min(area.min_row for area in group.areas)
        column = min(area.min_col for area in group.areas)
        for area in group.areas:
            for r in range(area.min_row, area.max_row + 1):
                for c in range(area.min_col, area.max_col + 1):
                    formulas[r, c] = Mover(r - row, c - column).operand(group.formulas[0], "S")
    return formulas


def _unordered(formula: str) -> set[str]:
    """The ends of its range: Excel takes SUM(A9:A3) for SUM(A3:A9)."""
    return set(formula.removeprefix("SUM(").removesuffix(")").replace("$", "").split(":"))


@pytest.mark.parametrize("seed", range(4))
def test_every_cell_of_a_rule_keeps_the_formula_it_had(seed: int) -> None:
    """A rule holds after an edit, for each of its cells, what the edit makes of the formula of
    that cell alone."""
    random_ = random.Random(seed)
    for _ in range(300):
        axis = random_.choice(("rows", "columns"))
        edit = LineEdit(
            "S", axis, random_.randint(2, 12), random_.randint(1, 5), random_.random() < 0.7
        )
        shifter = Shifter(edit, {}, {"s"})
        first = random_.randint(1, 12)
        last = first + random_.randint(0, 12)
        a = random_.randint(1, 20)
        b = a + random_.choice([0, 1, 2, 6])
        fixed = [random_.choice(["", "", "$"]) for _ in range(2)]
        if axis == "rows":
            area = CellRange(first, 30, last, 30)
            formula = f"SUM(A{fixed[0]}{a}:A{fixed[1]}{b})"
        else:
            area = CellRange(40, first, 40, last)
            letters = [get_column_letter(number) for number in (a, b)]
            formula = f"SUM({fixed[0]}{letters[0]}1:{fixed[1]}{letters[1]}1)"
        expected = {}
        for offset in range(last - first + 1):
            line = edit.index(first + offset)
            if line is not None:
                rows, columns = (offset, 0) if axis == "rows" else (0, offset)
                own = Mover(rows, columns).operand(formula, "S")
                at = (line, 30) if axis == "rows" else (40, line)
                expected[at] = _unordered(shifter.operand(own, "S"))
        found = _by_cell(_relocate([area], [formula], "S", shifter))
        assert {at: _unordered(found[at]) for at in expected} == expected, (
            area,
            formula,
            edit,
        )


async def test_a_rule_over_a_running_range_stays_right_when_rows_are_deleted(
    call: ToolCall, sample: Path
) -> None:
    await call(
        "add_conditional_format",
        path="sales.xlsx",
        sheet="Data",
        range="B10:B20",
        rule={"type": "formula", "formula": "=SUM(A3:A12)>1", "fill_color": "FF0000"},
    )
    await delete(call, "Data", "rows", 5, 3)
    entries = load_workbook(sample)["Data"].conditional_formatting
    assert {str(entry.sqref): entry.rules[0].formula for entry in entries} == {
        "B7:B8": ["SUM(A3:A9)>1"],
        "B9:B11": ["SUM(A$5:A11)>1"],
        "B12:B17": ["SUM(A5:A14)>1"],
    }
