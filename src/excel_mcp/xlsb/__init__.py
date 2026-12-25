"""Reading .xlsb workbooks, Excel's binary format ([MS-XLSB]), which openpyxl cannot open.

The package around an .xlsb file is the one of .xlsx, but the workbook, its sheets, styles and
shared strings are streams of binary records instead of XML. Only saved values are read: the
formulas are stored compiled, and turning them back into text is not supported.
"""

from excel_mcp.xlsb.records import DamagedError
from excel_mcp.xlsb.workbook import is_binary_package, load_binary

__all__ = ["DamagedError", "is_binary_package", "load_binary"]
