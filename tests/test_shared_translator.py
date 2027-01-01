"""A shared formula is translated as openpyxl's Translator does, for every formula."""

import random

import pytest
from openpyxl.formula.tokenizer import TokenizerError
from openpyxl.formula.translate import Translator, TranslatorError
from openpyxl.utils import get_column_letter

from excel_mcp.shared_translator import SharedTranslator

REFERENCES = [
    "A1", "$A$1", "$A1", "A$1", "b7", "$C$9", "AA10", "Z9",
    "A1:B5", "$A$1:B$2", "A1:$B$2", "a2:C3", "3:5", "$3:$5", "3:$5", "A:C", "$A:B", "A:$C",
    "Sheet1!A1", "'My Sheet'!$B$2:C3", "Sheet1!A:A", "Sheet1!2:3", "'It''s'!A1",
    "Sheet1:Sheet3!A1", "Total", "tax_rate", "Table1[Col]", "Table1[[#This Row],[Col]]",
    "Name:C2", "C2:Name", "A1:Name:B2", "R1C1", "A1B", "[1]Sheet1!A1",
    "A1#", "INDIRECT",
]  # fmt: skip
OPERANDS = ['"A1 and B2"', '"say ""B2"""', "1", "2.5E3", "TRUE", "#REF!", "{1,2;3,4}", "-3", "50%"]
OPERATORS = ["+", "-", "*", "/", "^", "&", "=", "<>", ">=", "<", " + ", "  *  ", ",", ";"]
FUNCTIONS = ["SUM", "IF", "VLOOKUP", "INDEX", "AND", "TEXT", "_xlfn.XLOOKUP", "MAX"]


def formula(random_: random.Random, depth: int = 0) -> str:
    parts = []
    for _ in range(random_.randint(1, 6)):
        kind = random_.random()
        if kind < 0.5:
            parts.append(random_.choice(REFERENCES))
        elif kind < 0.65:
            parts.append(random_.choice(OPERANDS))
        elif kind < 0.9 and depth < 2:
            arguments = ",".join(formula(random_, depth + 1) for _ in range(random_.randint(1, 3)))
            parts.append(f"{random_.choice(FUNCTIONS)}({arguments})")
        else:
            parts.append(f"({formula(random_, depth + 1)})" if depth < 2 else "1")
        parts.append(random_.choice(OPERATORS))
    return parts[0] if len(parts) == 1 else "".join(parts[:-1])


def as_openpyxl(text: str, origin: str, dest: str) -> bool:
    """Whether the results are equal; openpyxl refuses what leaves the sheet."""
    try:
        expected = Translator(text, origin).translate_formula(dest)
    except (TranslatorError, TokenizerError):
        return True
    return SharedTranslator(text, origin).translate_formula(dest) == expected


@pytest.mark.parametrize("seed", range(8))
def test_every_formula_translates_as_openpyxl_translates_it(seed: int) -> None:
    random_ = random.Random(seed)
    for _ in range(250):
        text = "=" + formula(random_)
        origin = f"{get_column_letter(random_.randint(1, 40))}{random_.randint(1, 60)}"
        for _ in range(6):
            dest = f"{get_column_letter(random_.randint(1, 60))}{random_.randint(1, 90)}"
            assert as_openpyxl(text, origin, dest), (text, origin, dest)


@pytest.mark.parametrize(
    "text", ["", "=", "text", "=  ", "= A1", "=A1 ", "\n=A1", "=A1+\nB1", "=SUM(\n A1,\n B1 )"]
)
def test_odd_formulas_translate_as_openpyxl_translates_them(text: str) -> None:
    for dest in ("A1", "B2", "C9", "AB40"):
        assert as_openpyxl(text, "B2", dest)


@pytest.mark.parametrize(
    ("text", "dest", "expected"),
    [
        ("=SUM(A1048574:A1048575)", "C3", "=SUM(A1048576:A1)"),
        ("=A1048574", "C4", "=A1"),
        ("=A1", "A1", "=XFC1"),
        ("=SUM(ZIP1:A3)", "C5", "=SUM(ZIP1:A7)"),
        ("=A1048577+ZIP1", "D2", "=A1048577+ZIP1"),
    ],
)
def test_a_shared_formula_goes_on_at_the_opposite_edge(text: str, dest: str, expected: str) -> None:
    """What Excel shows for a file with the formula shared from C1."""
    assert SharedTranslator(text, "C1").translate_formula(dest) == expected


def test_row_and_column_offsets_can_be_given_instead_of_a_cell() -> None:
    translator = SharedTranslator("=A1+$B$2+C$3:$D4", "A1")
    assert translator.translate_formula(row_delta=2, col_delta=3) == Translator(
        "=A1+$B$2+C$3:$D4", "A1"
    ).translate_formula(row_delta=2, col_delta=3)


@pytest.mark.parametrize(
    ("formula_text", "origin", "dest", "expected"),
    [
        ("=T!MyName+1", "A1", "A2", "=T!MyName+1"),
        ("=Sheet1!Name+A1", "A1", "B3", "=Sheet1!Name+B3"),
        ("='My Sheet'!Rate*A1", "A1", "A2", "='My Sheet'!Rate*A2"),
        ("='It''s'!Tax+B2", "B2", "C4", "='It''s'!Tax+C4"),
        ("=[1]Sheet1!Rate+A1", "A1", "A2", "=[1]Sheet1!Rate+A2"),
    ],
)
def test_sheet_qualified_defined_names_keep_their_sheet_prefix(
    formula_text: str, origin: str, dest: str, expected: str
) -> None:
    """Unlike openpyxl's Translator (which drops the Sheet! prefix on names),
    SharedTranslator preserves sheet qualifiers so cross-sheet defined names stay valid."""
    assert SharedTranslator(formula_text, origin).translate_formula(dest) == expected
