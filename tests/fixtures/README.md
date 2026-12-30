# Test fixtures

Workbooks that tests cannot build in code.

| File | Source | License |
| --- | --- | --- |
| `vbaProject.bin` | [XlsxWriter](https://github.com/jmcnamara/XlsxWriter) `examples/vbaProject.bin` | BSD-2-Clause, Copyright John McNamara |
| `macro01.xlsm` | [XlsxWriter](https://github.com/jmcnamara/XlsxWriter) `xlsxwriter/test/comparison/xlsx_files/macro01.xlsm` | BSD-2-Clause, Copyright John McNamara |
| `excel_sparklines.xlsx` | Created in Microsoft Excel (COM) for this project | Same as the project |
| `excel_chartex.xlsx` | Created in Microsoft Excel (COM) for this project | Same as the project |
| `excel_charts.xlsx` | Created in Microsoft Excel (COM) for this project | Same as the project |
| `excel_pictures.xlsx` | Created in Microsoft Excel (COM) for this project | Same as the project |
| `excel_slicers.xlsx` | Created in Microsoft Excel (COM) for this project | Same as the project |
| `excel_pivot_groups.xlsx` | Created in Microsoft Excel (COM) for this project | Same as the project |
| `excel_shapes.xlsx` | Created in Microsoft Excel (COM) for this project | Same as the project |
| `excel_shapes.xlsx` | Created in Microsoft Excel (COM) for this project | Same as the project |
| `excel_objects.xlsx` | Created in Microsoft Excel (COM) for this project | Same as the project |
| `excel_controls.xlsx` | Created in Microsoft Excel (COM) for this project | Same as the project |
| `excel_controls.xlsm` | `macro01.xlsm` with controls added in Microsoft Excel (COM) for this project | BSD-2-Clause, Copyright John McNamara |
| `excel_dynamic_arrays.xlsx` | Created in Microsoft Excel (COM) for this project | Same as the project |
| `excel_pivot_source.xlsx` | Created in Microsoft Excel (COM) for this project | Same as the project |
| `excel_notes.xlsx` | Created in Microsoft Excel (COM) for this project | Same as the project |
| `excel_query_table.xlsx` | Created in Microsoft Excel (COM) for this project | Same as the project |
| `excel_binary.xlsb` | Created in Microsoft Excel for Mac for this project | Same as the project |
| `pivot_golden.json` | Cells recorded from Microsoft Excel by `scripts/pivot_golden.py` | Same as the project |
| `formula_golden.json` | Results recorded from Microsoft Excel by `scripts/excel_golden.py` | Same as the project |
| `audit_golden.json` | Precedents, dependents and Goal Seek results recorded from Microsoft Excel by `scripts/audit_golden.py` | Same as the project |

`macro01.xlsm` and `vbaProject.bin` were saved by Excel and contain small VBA projects. Tests
only parse them; the macros are never run. `excel_controls.xlsm` adds a button that runs the macro
and an ActiveX check box.

The `excel_*.xlsx` files hold what openpyxl cannot model, as Excel itself saved it, so that
tests check the package layer against the real thing: sparklines with extended conditional
formats and data validation; a waterfall, histogram, treemap and funnel chart with a text box,
shape and picture; a line chart with labels taken from cells, a column chart with a filtered
series and a text box linked to a cell, and rotated 3-D charts on a sheet and on a chart sheet; a cropped picture with a shadow, pictures with links, a metafile, an SVG picture and a group with a picture; shapes, a text box, a connector, a group and a picture fill; an embedded object, a protected range and an ignored error; table, PivotTable and timeline slicers; form controls with a note; and the
dynamic array formulas `FILTER`, `SORT`, `SEQUENCE`, `UNIQUE` and `SUM(range*2)`. The local
path and user name that Excel records were removed.

`excel_binary.xlsb` holds numbers, dates, texts, booleans, errors, shared, array and spilled
formulas with the results Excel stored, a table, a chart, a defined name, hidden and very hidden
sheets and structure protection. The local path and user name were removed from it as well.

`excel_notes.xlsx` holds notes in a wide green box, in a box filled with a picture, and in a callout
that is always shown. The author's name was removed.

`excel_query_table.xlsx` holds a Power Query (a literal `#table`, no outside source) loaded to
the table `Stock`, with its connection and query table part.

`excel_pivot_source.xlsx` holds formulas with the results Excel stored (text, numbers, a date,
booleans and errors, and a host-dependent `INFO` result the calculator cannot reproduce), as a
PivotTable source.
