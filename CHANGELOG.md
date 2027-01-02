# Changelog

All notable changes to this project are documented here. The format follows
[Keep a Changelog](https://keepachangelog.com/en/1.1.0/) and the project uses
[Semantic Versioning](https://semver.org/).

## [Unreleased]

### Fixed

- `SUBTOTAL` and `AGGREGATE` with `COUNT` (2/102) or `COUNTA` (3/103) no longer turn ranges with
  error cells into errors: `COUNT` skips errors and `COUNTA` counts them unless `AGGREGATE` is set
  to ignore errors. `SUBTOTAL` rejects negative function numbers instead of wrapping them modulo
  100, and both `SUBTOTAL` and `AGGREGATE` return `#VALUE!` for references across several sheets
  (`Jan:Mar!A1:A3`) as Excel does (#475 by @xujiantop-crypto).
- `AGGREGATE` returns `#VALUE!`, as Excel does, for an option between -1 and 0, and when the cell that
  gives `k` holds an error.
- A result longer than the 32,767 characters a cell can hold is an error as in Excel: `#VALUE!` for
  `SUBSTITUTE` with an `instance_num`, and `#CALC!` for `VALUETOTEXT` and `ARRAYTOTEXT`. The first two
  returned the long text, and `ARRAYTOTEXT` gave `#VALUE!` (#476 by @xujiantop-crypto).
- `NUMBERVALUE` reads what is left once its separators are swapped for Excel's the way `VALUE` does,
  as Excel does: currency (`"$1,234"`), parentheses (`"(123)"`), a leading percent sign and times
  (`"1:30"`) give numbers instead of `#VALUE!`, and text that may be a date is left uncalculated. A
  separator longer than one character uses its first character, and only spaces, tabs and line
  breaks are dropped from the text, not other white space such as a no-break space.

## [2.6.7] - 2027-01-01

### Security

- The formula check refuses `IMPORTCSV` and `IMPORTTEXT`, which newer versions of Excel use to load files,
  also from the web, and every spelling of a blocked function that is passed by name, such as
  `(_xleta.HYPERLINK)`. Only the plain spelling was refused (GHSA-p24x-m5h5-vxc8).

### Fixed

- `BIN2DEC`, `OCT2DEC`, `HEX2DEC`, and `ERF.PRECISE` now accept only a single argument,
  matching Excel's function signatures, and `REDUCE` and `SCAN` exactly three
  (#471 by @xujiantop-crypto).
- Editing or copying a sheet keeps pictures, shapes and charts in their original stacking order.
  New objects go on top and replacing a chart keeps its place, even across chart types.
  Copied slicers stay visible in Excel.
- Editing a workbook keeps charts whose graphic is wrapped in `mc:AlternateContent`. They disappeared
  even after an edit on another sheet.
- A chart in a group follows its cells when rows or columns are inserted, deleted or a sheet is renamed,
  and in a copied sheet it draws the data of the copy. Excel could not open some workbooks with such a
  copy: one whose chart has a text box, or draws data of another sheet.
- Splitting text into columns with `merge_delimiters` keeps an empty field in quotes (`a,"",b`) in its own
  column, as Excel does (#462 by @zhaozhan110527-commits).
- Transposing a formula with a name that looks like a cell past the edge of the sheet (`A12345678`) keeps the
  name instead of refusing (#462 by @zhaozhan110527-commits).
- A row number of thousands of digits, in a span or in a formula of the workbook, no longer makes an edit
  fail with an internal error (#462 by @zhaozhan110527-commits).
- A series filled from one cell with a stop ends at the edge of the sheet also when the stop is far past
  it. A series that never reaches its stop, such as 0 multiplied by 2, no longer fills cells over with
  the same value but says there is nothing to fill, and a step that is not a finite number is refused
  (#461 by @zhaozhan110527-commits).
- Formulas that calculate with whole columns or rows count the unused cells too, as Excel does:
  `=SUMPRODUCT(--(A:A=""))`, `=ROWS(A:A="")` and `=AVERAGE(--(A:A=4))` were calculated from the used
  part of the sheet only. Whole columns of two sheets with data of different lengths can be combined.
- Lookups in whole columns, such as `=XLOOKUP(E1,A:A,B:B)`, `=LOOKUP(2,1/(A:A<>""),B:B)` and
  `=XLOOKUP(1,(A:A=E1)*(B:B=F1),C:C)`, are calculated instead of left out.
- Array formulas entered with Ctrl+Shift+Enter keep their stored results when the workbook is edited, so
  previews and Protected View show them, and a single row or column fills a larger range as in Excel.
  Errors in the range of an array formula are saved as errors instead of text, and `ROW()` and `COLUMN()`
  in it stand for the whole range.
- A range from or to a name of `LET` or `LAMBDA`, such as the running total
  `=MAP(A1:A9,LAMBDA(c,SUM(A1:c)))`, and a newer function after `:` or `@`, such as
  `=SUM(XLOOKUP(1,A:A,B:B):XLOOKUP(3,A:A,B:B))` and `=SUM(@SORT(A1:A9))`, are stored as Excel does.
  They showed `#NAME?`, summed whole columns (`a:b`) or made a file that Excel could not open.
  Reading shows them without the storage prefixes, and `@` is no longer calculated as `#NAME?`.
- `LET` formulas whose name is also a column or a function, such as `=LET(sum,2,SUM(A1:A3,sum))`, or that
  hold an array constant before a name, are stored as Excel does.
- Each part of a range with its ends written apart, such as `INDEX(A1:A10,2):A10`, `Data!A2:Data!A10`,
  `Start:A10`, `Sales[[#Headers],[Qty]]:B9` or `A1:B2:C3`, moves as in Excel when rows or columns are
  inserted or deleted, cells are copied, sorted or filled, and a sheet is renamed or copied. Often only
  one end moved, so the formula used the wrong cells without a warning. Shared formulas such as
  `A1:INDEX(A1:A3,2)` are also read right (#466 by @agerescue).
- `Data!A2:Data!A10` is calculated as `Data!A2:A10`. An edit replaced its saved result with `#REF!`, as
  it did for `B2:Sales[Qty]`.
- A workbook with a formula such as `INDEX(Data!A1:A10,2):Data!A10` or `INDEX(A1:A10,2):#REF!` can be
  edited, and such a formula can be written. It was refused.
- `export_csv` with `formatted=true` keeps text in date-formatted cells as text, leaves error
  values unformatted, uses the workbook's 1904 date system, and formats uncached spilled elapsed
  times in days. Results that spill from a date-formatted cell and dates stored as ISO text show
  in the format of their own cell, and booleans in its text section. `copy_range` with
  `paste="values"` also keeps text formula results in date-formatted cells as text
  (#469 by @kami-io).
- `TEXT` and formatted exports add no second minus sign to a negative time whose format has a
  section for negative numbers, such as `h:mm;(h:mm)`.
- `copy_range` with `paste="values"`, filters, `remove_duplicates`, PivotTables and slicers use the results
  of all formulas of a range that holds long text. Results below the text were read as empty. A range
  with more text than a call may read is refused.
- `remove_duplicates` and `sort_range` refuse a range with some of the cells of an array formula, as Excel
  does. They moved the other cells of the rows away from them.
- An edit of a large sheet no longer makes text results of its other formulas read as empty, and files
  that earlier versions saved so are read right.
- Array formulas over several cells that were never calculated show a result in each of their cells, in
  `read_range`, in `export_csv` and when their values are used, also by other formulas. Only the first
  cell had one, and formulas took the others as empty.
- A cell with a date format keeps a number that is no date here: 29 February 1900 (60), which was read and
  saved as 28 February, and numbers past the year 9999, which were read and saved as `#VALUE!` or made
  the read fail. They are read as numbers, and formatted exports show them as Excel does.
- Text that looks like a formula is read as it is: `=abc  def` lost a space.
- The first day of the 1904 date system is read as `1904-01-01` from stored values too, not as `00:00:00`,
  and filters find it.
- The copy of a sheet whose table has a short name such as `Tbl` can be opened in Excel. The table in it was
  named `Tbl2`, which is a cell; it is now `Tbl_2`.
- Names that look like a cell past the last column or row, such as `ZIP1`, stay as they are when a formula is
  copied, and the other end of `ZIP1:A10` moves when rows or columns are inserted or deleted.
- Sorting rows and removing duplicates leave references that name a sheet, such as `Data!A1`, as they are, as
  Excel does, also when that is the sheet itself.
- A reference that is copied, filled or sorted past an edge of the sheet becomes `#REF!`, as in Excel. Past the
  last row or column it became a name, and above the first row the call failed with an internal error.
- A formula with a range from a cell or a name to a sheet, such as `A2:Data!A10` or `Start:Data!A10`, can be
  written and edited, and both ends follow inserted and deleted lines and a renamed or copied sheet.
- The formulas that set the thresholds of a color scale, data bar or icon set name the new sheet after the sheet
  is renamed or copied.
- `GROUPBY`, `PIVOTBY`, `PERCENTOF`, `TRIMRANGE`, `REGEXTEST`, `REGEXEXTRACT` and `REGEXREPLACE` are stored with
  the prefix Excel expects. Without it, an Excel that has these functions shows `#NAME?`.

## [2.6.6] - 2026-12-30

### Security

- An edit of a crafted workbook could bring back drawing content that `import_workbook` refuses, such as
  a shape with a picture from the internet: from a part that was not named as a legacy drawing, or
  through an escaped quote mark in a namespace. Such parts are now left out and namespaces are escaped
  (GHSA-rj3j-839v-gpmh).
- A small crafted workbook could keep a read busy for hours with a row far past the last one a sheet can
  have. Reading now stops at the last row (GHSA-6vhj-8xf6-vp54).

### Changed

- Large workbooks need much less memory: about half as much at the peak for an edit of a workbook with
  100,000 rows, a copy of its sheet or a PivotTable made from it. Reading a range of a large sheet that
  does not state its size is up to four times faster.

### Fixed

- Notes already in a workbook keep their look when it is edited: the size, place, colours and picture
  of the box, the fonts and colours of the text, and whether the note is always shown. An edit of any
  cell put all of them in a small plain box. A note written by `set_note` also keeps its size now
  (#457 by @Mort1d).
- A form control, such as a button, no longer appears twice after an edit when another sheet has notes.
- A macro-enabled workbook opens in Excel after a note with a picture is deleted or replaced, and after
  notes are added to several sheets. Excel refused the saved file.
- Copying a cell with a threaded comment leaves the thread on its cell and gives the copy a plain note.
  The thread moved to the copy.
- `SUMIF` and `AVERAGEIF` use every criterion of an array or a range in array formulas and inside
  functions such as `SUMPRODUCT`, as in `SUMPRODUCT(SUMIF(A1:A9,D1:D2,B1:B9))`. They used only the
  one in the formula's own row. `COUNTIF`, `SUMIFS`, `LARGE`, `RANK`, `MATCH`, `XLOOKUP` and others,
  which had no result there, have one (#460 by @SandipBuildsAI).
- `COUNTIF` and `COUNTIFS` count the blank cells of a whole row or column to its end, as in
  `COUNTIF(A:A,"")`. They stopped at the last used row or column.

## [2.6.5] - 2026-12-30

### Security

- `import_workbook` accepted a blocked function, such as `WEBSERVICE`, in a PivotTable's calculated
  field or item when the formula could not be read, as with a bracket or an apostrophe in a quoted
  name. Such a formula is now read as Excel does, or refused. `copy_sheet` now also checks the
  formulas of calculated columns (GHSA-g53j-vxx7-cr47).
- `import_workbook` left the macros in a workbook saved as `.xlsx` or `.xltx` when the file gave them
  another name than Excel does, such as `vbaproject.bin`. Excel does not open such a file, so they
  could not run. They are now removed, or the upload is refused (GHSA-6xwp-2892-9f8c, reported by
  @mannansainicyber).

### Changed

- Writing formulas, editing large sheets and calculating are faster.

### Fixed

- `NETWORKDAYS.INTL` and `WORKDAY.INTL` read weekend text such as `"0000011"` from a cell; it was
  taken for the number 11. An error as the weekend gives the error it gives in Excel (#441 by
  @xqnode).
- `WORKDAY`, `NETWORKDAYS` and their `.INTL` forms accept holidays given as text, such as
  `"2025-01-02"`, and give `#NUM!` for a holiday that is not a date.
- Reversed whole-row (`5:2`) and whole-column (`C:A`) formula references (including through
  `INDIRECT`) are now normalized to ascending bounds like cell ranges (`B5:A1`), instead of
  evaluating to empty ranges (`0`) or leaving `ROW`/`COLUMN` uncalculated (#442 by @xqnode).
- `PPMT`, `IPMT`, `CUMPRINC`, `CUMIPMT` and `PMT` keep their digits at very high, low and negative
  rates and over long terms, where they could be far off. `FV` and `PV` accept the same powers of a
  negative number as Excel.
- A macro-enabled workbook with a form control or an ActiveX control, such as a button that runs a
  macro, opens in Excel after an edit. Excel could not open the saved file (#454 by @Mort1d).
- `RATE` searches as Excel does, so it finds a rate from a negative or a distant guess, and gives
  `#NUM!` where Excel does.
- `ODDLPRICE` and `ODDLYIELD` lay out coupon periods as Excel does when dates fall at the end of a
  month. Such dates were often refused, and a few results were wrong.
- `BINOM.INV` returns one success more when the target equals the chance of none, as in Excel.
- A required range left out between commas, as in `LARGE(,1)` or `HSTACK(A1:A3,)`, gives the result
  or the error it gives in Excel.
- Numbers in a format with another language, such as `[$-407]0` or `[$€-407]#,##0.00`, are shown,
  exported and compared by Remove Duplicates. Only dates in another language are still refused.
- `TEXT` shows a currency symbol such as `[$€-407]` where the format has it, after the minus sign,
  and leaves the minus sign out of the sections where Excel does, as in `[<-1]0;0`.
- `SORTBY` sorts the columns of a range by a row.
- Results in the first day of 1904 read as a date in formats such as `mm h:mm` too.
- An edit no longer deletes every chart of a sheet that also has a shape or picture with a 3-D
  effect such as a bevel, a text box with tab stops, or WordArt with a reflection. A chart with a
  bevel, or with tab stops, a reflection or an inner shadow in its title, is no longer lost either.
  A workbook where the shadow of a text lies above it can be opened (#455 by @Mort1d).
- A damaged workbook is reported as such, not as an unexpected error, when its main part is not
  declared (#440), or a part is in an encoding that cannot be read (#439), both by
  @mannansainicyber, or in one that does not exist.
- `set_table` stores newer functions, such as `XLOOKUP` or `UNIQUE`, in column and total formulas so
  that rows added in Excel no longer show `#NAME?`. A formula with a spill reference such as `A1#`
  works, and one with a mistake gives a clear error.
- Pictures already in a workbook stay as Excel saved them when it is edited. An edit of any cell
  deleted EMF and WMF pictures, added a second copy of each group that holds a picture, and dropped
  links, shadows, transparency and SVG originals. Excel could not open a sheet with pictures linked
  to different places afterwards. `describe_sheet` now lists EMF and WMF pictures, and no longer
  lists a group as a picture (#452 by @Mort1d).
- `CHAR` and `CODE` give Excel's results for the codes Windows-1252 leaves undefined, and `CODE` gives
  63 for a character outside Windows-1252, such as `中`, instead of failing. `UNICHAR` gives `#N/A`
  for surrogates and noncharacters (#446 by @zhaozhan110527-commits).
- `AGGREGATE` calculates `LARGE`, `SMALL`, `PERCENTILE` and `QUARTILE` (functions 14 to 19) over a
  calculated array, as in `AGGREGATE(15,6,A1:A9/(B1:B9="x"),1)`, instead of leaving the cell without
  a result (#450 by @kabiirmathur).
- `LOOKUP` takes a calculated array in an ordinary formula, as in `LOOKUP(2,1/(A1:A9="x"),B1:B9)`,
  which gave an error or a wrong value after an edit of any cell. Its array form, as in
  `LOOKUP(57,{0,"Low";50,"High"})`, is calculated too (#456 by @SandipBuildsAI).
- A shape or button that links to a place in the workbook, such as `#Report!A1`, keeps its link when
  the workbook is edited. Excel could not open the saved file, or the link did nothing (#451 by
  @Mort1d).

## [2.6.4] - 2026-12-29

### Security

- A blocked function, such as `WEBSERVICE`, or a link built from cells could pass the formula check
  when it stood between references to table columns with a bracket in their name, such as `T['[]`.
  The check now reads such names as Excel does. The formula of a calculated column is also checked
  when its table has no data rows (GHSA-ppj5-p877-86gw).

### Fixed

- Table columns with an unmatched bracket in their name, such as `x[`, can be used in formulas and
  renamed. A `"` in a column name no longer keeps a spill reference such as `A1#` after it from
  being understood.
- `DATEVALUE` and `TIMEVALUE` of a number are `#VALUE!`, as in Excel (#425 by @borkys522).
- Sorting and AutoFilters compare dates with numbers as Excel does in a workbook with the 1904 date
  system. Dates were taken for 1,462 days later, also in the date criteria of a filter (#428; #430
  by @hippi345).
- Every other tool uses a workbook's 1904 date system as well. Results of formulas with dates were
  saved four years off, as were dates pasted as values, date validation limits, and the labels,
  figures and date filters of PivotTables. Excel could not open a PivotTable with times as items
  (#433).
- Calculated formulas read times in text as Excel does: `24:00` and `25:30`, `1:2:3`, `12:60`,
  `18:00:30.5`, `6:30 PM`, `2024/3/5 6 PM` and a time before its date. They were `#VALUE!` or were
  left without a result.
- `<>5` in `COUNTIF`, `SUMIF` and their relatives leaves out the number 5 only, not also a cell
  with the text `5`, as in Excel.
- Removing duplicates keeps equal numbers that are shown differently, such as a date and its serial
  number, or 0.5 and 50%, and takes `TRUE` and the text `TRUE` for the same, as Excel does.
- Deleting a column of a filtered range keeps showing the rows that a filter by dates on another
  column shows. They were all hidden.
- `HOUR`, `MINUTE`, `SECOND`, `DAY` and `TEXT` round a time that ends in half a second to the same
  second as Excel.
- `OFFSET` preserves the reference's height or width when the optional `height` or `width` argument
  is omitted between commas (such as `OFFSET(A1:B3,1,0,,1)`), instead of evaluating the omitted
  argument as `0` and returning `#REF!` (#432 by @xqnode).
- An argument left out between commas, as in `WEEKNUM(A1,)` or `XLOOKUP(A1,B:B,C:C,"no",0,)`, takes
  the value Excel gives it in about 100 more functions; most read it as 0. `REDUCE` and `SCAN`
  without a start value begin with the first element, and a required argument left out of functions
  such as `EDATE` and `WORKDAY` is `#N/A`.
- `OFFSET` takes a negative height or width, which counts up or to the left.
- `AMORDEGRC` uses Excel's coefficient of 1.5 for rates of 25% and of more than 33%.
- `BINOM.DIST`, `BINOM.DIST.RANGE` and `BINOM.INV` calculate more than 1,029 trials, and `VDB` takes
  a factor of 0. `BINOM.INV` is also right for probabilities very close to 1.
- `ODDLPRICE` and `ODDLYIELD` count 30/360 days to a maturity on the 31st as Excel does.
- `BITLSHIFT`, and `BITRSHIFT` with a negative shift, overflow as in Excel: a result of 2^48 or more
  is `#NUM!`, and a shift of 49 to 53 bits, or of 0, gives 0. Some gave a wrapped number, or the
  other of the two (#431 by @xqnode).
- `COUNTIF`, `COUNTIFS`, `SUMIFS`, `AVERAGEIFS`, `MINIFS` and `MAXIFS` match error criteria such as
  `#N/A` and `1/0` as Excel does. They returned the criterion's error. All conditional functions
  return the error of a range such as `#REF!`, where `SUMIF` and `AVERAGEIF` gave `#VALUE!`
  (#436 by @xqnode).
- `PV`, `FV`, `PMT`, `IPMT`, `PPMT` and `MIRR` give Excel's `#NUM!` or `#DIV/0!` for rates of -100%
  and less. Some of these results made `read_range` fail, others were wrong numbers or left without
  a result. `IPMT` and `PPMT` accept a last period that is only partly in the term (#437 by
  @xqnode).

## [2.6.3] - 2026-12-28

### Fixed

- Editing a large Strict Open XML workbook now explains how to save it as a standard Excel
  workbook instead of reporting an internal error.
- `find_cells` matches booleans as `TRUE` and `FALSE` and whole numbers without `.0`, as Excel
  shows them. A case-sensitive search for `TRUE` found no boolean, and an exact search for `5`
  missed a number that a file stores as `5.0`, which `replace_cells` did find
  (#412 by @SanderYaz).
- Changing a header cell of a table with any tool renames the table's column too, as in Excel,
  and formulas, names, rules and slicers follow. The file did not open in Excel without a repair
  before (#414, #423).
- `[@Price]` and `Sales[@Price]` in written formulas are stored the way Excel stores them. Excel
  showed `#REF!` for them (#423).
- An edit whose result would be too large for the server to open again is refused, also in a
  large sheet, and the file is left as it was (#423).
- `export_csv` with `formatted=true` shows the built-in Accounting format as Excel does, and
  currency and other symbols in number formats as they are (#419, #420; #422 by @MicroMilo).
- `DAYS360` and `YEARFRAC` count 30/360 days from the end of February as Excel does (#410 by
  @eeshsaxena).
- `TEXTBEFORE`, `TEXTAFTER` and `TEXTSPLIT` cut at the right place when they ignore case and the
  text has a letter such as `ß` before the delimiter (#408; #409 by @Elifanny).
- `SUBTOTAL` and `AGGREGATE` skip only cells that call one of them, not every formula with the
  name in a text (#415; #417 by @MicroMilo).
- `ADDRESS` reads a reference to a blank cell as 0 or FALSE, as Excel does, and not as an omitted
  argument (#418; #421 by @MicroMilo).
- A timeline includes records with a time on its last day (#413; #416 by @MicroMilo).
- Numbers with a very large exponent, fraction or row number are kept as text or refused with a
  clear message instead of an internal error (#411 by @zhaozhan110527-commits).

## [2.6.2] - 2026-12-27

### Security

- `import_workbook` could be led past a link to a network location, a macro of another workbook or
  a cell of another workbook in a legacy (VML) drawing, by a quote opened in a comment or in
  another attribute before it. Such a drawing is now refused
  (GHSA-rffh-2qh9-g6m6, reported by @mrAndreyIsachenko).
- A small workbook whose drawing repeats one chart or picture many times could fill the server's
  memory when it was opened. Charts and pictures now count towards `--max-loaded-cells`, each time
  they are repeated (GHSA-r5fj-g5jm-h644, reported by @Mort1d).

### Fixed

- `sort_range` leaves rows hidden by a filter or by hand where they are, as Excel does, and says
  how many. It moved their values into visible rows, so a filtered sheet or table showed rows that
  fail the filter and hid rows that pass. Hidden rows in an outline group are now rejected.
- `set_sheet_layout` accepted column widths and autofit for columns past XFD, Excel's
  last column, writing a column definition outside the grid. They are now refused.
- `sort_range`, `transform_range` and the auto filter of `set_sheet_layout` given an unknown
  column of up to three letters outside A-Z, such as `año` or `年纪`, list the headers and columns
  to use instead of reporting an unexpected error.
- `add_data_validation` accepted `between`/`notBetween` without a maximum (and a
  maximum for single-bound operators), writing a rule Excel cannot use; a date before
  1900 was stored as serial 0 and `24:00` as midnight. All are now refused.
- Any edit of a workbook, even of a cell on another sheet, rebuilt every chart in it and lost what
  openpyxl has no model for: labels taken from cells, series hidden with the chart filter, text
  boxes and pictures drawn on a chart, the rotation of 3-D charts, automatic titles and chart
  styles. Charts are now saved as Excel wrote them, and inserting or deleting rows and columns,
  renaming a sheet and `copy_sheet` update the references in them.

## [2.6.1] - 2026-12-26

### Security

- On Linux and macOS, another user of the same machine could stop every write by creating the
  server's lock folder in a shared `/tmp` first. The locks are now in the cache folder of the
  server's own user, `~/.cache/excel-mcp-server/locks`. If that user has no writable home
  folder, set `XDG_CACHE_HOME` to a folder only they can write to
  (GHSA-v6vp-m563-rv6p, reported by Antoine Gaubil of Konvu).

### Changed

- The locked dependencies, which the desktop bundle and the Docker image use, are the latest
  releases, among them version 2.4.1 of the MCP Python SDK.

## [2.6.0] - 2026-12-26

### Security

- The limits on the work and memory a workbook can cost now hold for files built to get
  around them (all reported by @beartester34):
  - `trace_formula` with `direction="evaluate"` has one limit on calculation for the whole
    call. It started again for every step of the formula (GHSA-pw63-qh5g-3vq2).
  - Saving a workbook recalculates its array formulas within one limit for all of them,
    instead of one for each formula and pass, and refuses array formulas that together cover
    more than `--max-loaded-cells`. Results there is no work left for are dropped, and Excel
    calculates them when it opens the file (GHSA-3q4v-fm3g-j2cc).
  - The formula text that shared formulas expand to, and the cells of large sheets, are
    counted however the XML writes them: with a namespace prefix, escaped, or in a CDATA
    section (GHSA-r8qq-jfch-qp29).
- `import_workbook` could store a workbook with an unsafe formula, such as `WEBSERVICE`:
  - in a part that uses the "Strict Open XML" namespaces, or whose content type is declared
    under an escaped name such as `sh%65et1.xml` (GHSA-qq64-fmq7-c577, reported by
    @beartester34). A part declared with two types, and a worksheet named `.vml`, are refused.
  - after another element inside the formula, which hid the text that followed it
    (GHSA-6g88-4g7j-v8fq, reported by
    @beartester34). Such formulas are refused; Excel never writes them.
- A small part with many `=` signs outside its tags, or many unclosed comments, no longer
  takes minutes to read (GHSA-4w9q-qw64-gwq9, reported by @antoinegaubil).

### Added

- `.xlsb` (Excel Binary Workbook) files can be read: `describe_workbook`, `read_range`,
  `find_cells`, `export_csv` and `read_vba` open them and `list_workbooks` lists them. Other
  tools say to save the file as `.xlsx` first (#389, by @annikovk).

### Changed

- Reading a bounded range opens the sheet once less, and looks for formulas in one pass, so
  pages near the top of a large sheet come back about a third faster.

### Fixed

- Two servers that edit the same workbook at the same time no longer lose one of the edits:
  a workbook is locked across processes while it is edited (#379, by @yuga-hashimoto; fixes
  #378, reported by @online-engineer). On Windows, a save also waits up to a second for
  another program, such as a virus scanner, that has the file open.
- Reading part of a sheet includes the values that a dynamic array formula outside the range
  spills into it when Excel has not calculated the workbook (#376, by @Abhiram-745; fixes
  #375, reported by @ifen1).
- `IFERROR`, `IFNA`, `IFS`, `SWITCH` and `CHOOSE` work on whole ranges in array formulas,
  instead of on one cell (#372, by @mdemrc).
- `LET` passes whole ranges and arrays to the operators and functions that use its names
  (#373, by @mdemrc).
- `SUMIFS`, `COUNTIFS`, `VLOOKUP`, `RANK`, `PERCENTILE.INC` and others that get a range for
  an argument that takes one value are stored as array formulas, so Excel shows the right
  result (#374, by @mdemrc).
- `INDIRECT` returns `#REF!` for text in the other reference style and for references outside
  the sheet, as Excel does (#371, by @scar164).
- `TEXTJOIN` calculates with several delimiters (#377, by @xfurqan0).
- `CELL("width")` is left uncalculated for every column that shares its width with others,
  not only the first (#391, by @zuraiz-anjum).
- Inserting and deleting rows no longer fails on a table or filter whose sort condition has no
  range, and a delete that would cut two tables is refused before anything changes (#383, by
  @MicroMilo; fixes #380 and #381).
- A PivotTable name with spaces around it is found by the tools that take it (#384, by
  @MicroMilo; fixes #382).
- `rename_sheet` can change only the case of a name (#385, by @zhaozhan110527-commits).
- A blank header cell is no longer taken for a column named "None" (#386, by
  @zhaozhan110527-commits).
- Sheet names no longer accept "History", which Excel reserves and repairs (#390, by
  @zhaozhan110527-commits).
- `import_csv` reads scientific notation with zero-padded exponents, such as `1e-05`, as numbers
  (#387, by @xqnode).
- `fill_range` stops a series at its limit instead of failing when a later value would
  overflow (#388, by @xqnode).
- A workbook saved as "Strict Open XML Spreadsheet", which cannot be read, is refused with a
  message that says to save it as an ordinary workbook, instead of an unexpected error.
- Dates before 1900, such as `1885-05-12`, stay text in `write_range`, `replace_cells` and
  text to columns, as in Excel and `import_csv`. They were stored as negative numbers, which
  Excel shows as `####`. Filters treat them as text too (#394, by @agerescue).
- A table can no longer share a defined name in another case or with the scope of one sheet,
  and links to a host with a space or another character that is not valid there are refused:
  Excel could not open the workbook. A malformed address such as `https://[::1` is refused
  instead of failing the check (#395, by @zhaozhan110527-commits).
- An `EXCEL_MCP_PORT` that is not a number no longer crashes the server. `stdio` ignores it,
  and `streamable-http` reports it as a usage error (#393, by @hunar2006).
- `import_csv` says which cell is in the way when an empty field lands inside a merged range,
  instead of failing with an unexpected error (#399, by @MicroMilo; fixes #396).
- A timeline with a period works on a PivotTable whose date column has blank cells, and
  `add_slicer` refuses a PivotTable listed twice in `connect` (#400, by @MicroMilo; fixes
  #397 and #398).

## [2.5.8] - 2026-12-21

### Fixed

- `RATE` now finds rates at or near zero when payments exactly or almost repay the
  starting balance. For example, `=RATE(10,-100,1000)` now returns a rate near zero
  instead of `#NUM!` (#368, by @scar164).

## [2.5.7] - 2026-12-21

### Security

- `import_workbook` could still store a legacy (VML) drawing with a link to another
  workbook or a macro from another workbook (GHSA-7m9v-8239-vr8w, reported by
  @mrAndreyIsachenko). A `>` inside a quoted attribute hid the attributes after it from
  the check; every `macro`, `textlink`, `linkedCell`, `listFillRange` and form-control
  formula in the drawing is now checked wherever it appears. A form-control formula that
  cannot be read, a formula tag with attributes, and a link to a legacy drawing whose name
  carries `#`, `?` or `%` are refused, since Excel never writes them.

### Fixed

- Editing a workbook no longer strips in-cell rich text (bold, italic or colored parts of a
  cell's text) from every cell in the workbook, including cells the edit did not touch.
  Copying, sorting and other moves keep the runs too (#362, by @a5768549; reported by
  @MicroMilo in #359).
- Text made only of spaces keeps its spaces when saved. Excel read it back as empty text, and
  a rich-text run of only spaces made the file impossible to open (#364).
- Edits keep the namespace prefix of a query table written with one (`<x:queryTable>`),
  instead of writing its fields in no namespace (#360, by @MicroMilo; fixes #358).
- An empty criterion (`""`) in `COUNTIF`, `COUNTIFS`, `SUMIF` and the other
  conditional aggregates counts cells whose formula returns `""` as well as
  truly blank cells, as Excel does. It counted only blank cells, like `"="`;
  `"<>"` still counts a formula returning `""` as not blank (#357, by @baimocn).
- A criterion of a bare `"<"`, `">"`, `"<="` or `">="` matches nothing, as in Excel, in
  `COUNTIF`, `SUMIFS` and the other conditional aggregates and in the database
  functions; it matched blank cells and text.
- `DCOUNT` counts the numbers in its field and passes over errors, as Excel does,
  instead of returning the first error it met.
- `format_range` applies bold, italic, underline, strikethrough, font name, size and
  color to every run of a cell with formatted runs, as Excel does, and keeps each run's
  other settings. Before, the run's own font overrode the change.
- Calculating formulas with ordinary bounded references no longer counts every cell of the
  sheet for each reference. On a large sheet whose formulas have no stored results, reading
  a page of calculated values took over 20 seconds; it now takes under a second (#361, by
  @zhaozhan110527-commits).
- `copy_range` with `paste="all"` copies merged ranges and cell notes, as Excel's Paste does:
  a note at the destination is replaced, and a paste over part of a merged range is refused.
  Merges were dropped and old notes stayed on the overwritten cells (#363, by
  @zhaozhan110527-commits).

## [2.5.6] - 2026-12-19

### Security

- `import_workbook` could still store a legacy (VML) drawing with an unsafe link, a link to
  another workbook or a macro from another workbook (GHSA-fgqh-p4hj-c77j, reported by
  @mrAndreyIsachenko). A legacy drawing declared under a name that does not end in `.vml`,
  which Excel loads but the check skipped, is refused. A form-control formula tag that is
  self-closed with text after it, or left unmatched, is refused instead of read as empty.
  `macro`, `textlink`, `linkedCell` and `listFillRange` attributes in a legacy drawing are
  checked as they are in other drawings.

### Fixed

- Workbooks whose XML puts attributes in single quotes (`r='A1'`) or has spaces around the
  `=`, as some programs other than Excel write them, are edited like Excel's own files. Any
  edit could disconnect slicers from their PivotTable, drop pictures, duplicate notes and
  save a workbook part with duplicate attributes, so that neither Excel nor the server could
  open the file again.
- Slicer caches that list their PivotTable as `<pivotTable ...></pivotTable>`, or slicers that
  name their cache in single quotes, are read like Excel's own. `delete_pivot_table` no longer
  misses the slicers of such a table, and an unrelated edit no longer deletes their caches
  (#345, #346, by @MicroMilo).
- Names scoped to a sheet stay on that sheet when a chart sheet comes before it. The saved
  file pointed them at the chart sheet, so it could not be opened again, and the hidden range
  of a query table was not updated (#347, by @MicroMilo).
- `SORT` defaults an omitted index and order to 1, and `SORTBY` an omitted order to
  ascending, as Excel does: `=SORT(A1:A3,,-1)` sorts the first column descending instead of
  giving `#VALUE!`. A blank cell or an explicit 0 still gives `#VALUE!` (#344, by
  @zhaozhan110527-commits).
- A shared formula that uses a name of another sheet (`=T!MyName+1`) keeps the sheet in every
  cell it fills, and so do copied, sorted and moved formulas. The name lost its sheet and
  gave `#NAME?` or the wrong value (#348, by @MicroMilo).
- Timelines write four-digit years, which some systems left unpadded so that the next edit
  failed, and a timeline period that starts before 1900-01-01, which Excel cannot open, is
  refused (#349, by @MicroMilo).

## [2.5.5] - 2026-12-18

### Security

- `import_workbook` checks legacy (VML) drawings, form controls and shapes for everything that
  reaches outside the file (GHSA-24cc-g67m-mhv7). An unquoted `href`, or a `src` that loads an
  image from a network share when the file opens, now counts as a link: unsafe ones are removed
  like other unsafe hyperlinks. Form-control and shape cell links go through the formula
  check. Macros assigned to buttons and shapes must be in the workbook itself. A legacy drawing
  that is not single-byte text is refused.

### Fixed

- `TAKE` keeps all rows when `rows` is omitted. `=TAKE(A2:C4,,2)` returns the first two
  columns of all three rows instead of `#CALC!` (#327, by @xqnode). `DROP` returns `#CALC!`
  when a negative count drops every row or column, and both read a text count as `#VALUE!`
  before checking for zero, as Excel does.
- `SEQUENCE` defaults an omitted argument to 1, as Excel does: `=SEQUENCE(5,,10)` is one
  column starting at 10 and `=SEQUENCE(,5)` is one row, instead of `#CALC!`. A blank cell is
  still 0, a negative size gives `#VALUE!`, zero still gives `#CALC!`, and the arguments are
  read in order, so text before an error gives `#VALUE!` (#342, by @zhaozhan110527-commits).
- `ROMAN` treats `TRUE` as classic form 0 and `FALSE` as simplified form 4, as in Excel.
  `=ROMAN(499,TRUE)` gives `CDXCIX` and `=ROMAN(499,FALSE)` gives `ID` (#331, by @xqnode).
- `merge_cells` refuses a range that overlaps a table, and `set_table` refuses to create or
  resize a table over merged cells. Excel does not open a file whose table holds merged
  cells (#332, by @MicroMilo).
- `import_workbook` removes links to files and network locations from UTF-16 encoded parts,
  as it does from UTF-8 ones, and keeps each part's encoding. Such workbooks were refused or
  failed with a decoding error (#333, by @MicroMilo).
- `add_slicer` with `selected_items` on a PivotTable whose sheet was copied no longer makes
  Excel repair the file. The copy's table and the original share one data cache, as in Excel:
  a slicer on one of them wrote a second cache with the same `cacheId`. Every table on the
  cache is now made again on the rebuilt one, so their items match it even after the source
  changed (#335, by @zhaozhan110527-commits; #334, by @FFXFF1). A cache shared by two tables
  that a slicer had just rebuilt was also written twice.
- Rows inserted at a table's first data row get the calculated column's formula for their
  own row, and the table's stored formula stays anchored there; they took the formula of the
  row below (#339, by @MicroMilo).
- Error values stay apart from text that reads the same. `transform_range`
  `remove_duplicates` no longer removes a row whose text `"#DIV/0!"` matches an earlier
  `#DIV/0!` error (#340, by @MicroMilo). Paste values (`copy_range` with `paste="values"`)
  pastes an error as an error rather than text, and a PivotTable source formula that returns
  the text `"#N/A"` gives a text item, not an error.
- Data bar settings saved in Excel's x14 extension (solid fill, axis, negative colors)
  survive row and column edits and `clear_range` when the rule's range lists its areas out
  of order, such as `B1:B5 A10:A15` (#341, by @MicroMilo).

## [2.5.4] - 2026-12-14

### Fixed

- `FLOOR`, `CEILING`, `FLOOR.MATH`, `CEILING.MATH`, `FLOOR.PRECISE`, `CEILING.PRECISE` and
  `ISO.CEILING` keep a number that is already a multiple of the significance:
  `=FLOOR(0.3,0.1)` gives 0.3 and `=CEILING(2.1,0.3)` gives 2.1, as in Excel. Floating-point
  division left the quotient just below or above a whole number, so they moved one multiple
  too far (0.2 and 2.4) (#321, by @sarankumar1325).
- `MROUND` rounds halfway values like Excel: `=MROUND(2.05,0.1)` gives 2.1 and
  `=MROUND(8.25,1.1)` gives 8.8, while `=MROUND(0.2835,0.003)` stays at 0.282. Excel rounds
  the quotient to 14 decimal places before rounding half up (#322).

## [2.5.3] - 2026-12-12

### Fixed

- `export_csv` with `formatted=true` now applies a format's text section to text cells, as
  Excel shows them: `Café pergamino` under `@" kg"` exports as `Café pergamino kg`, and a
  four-section format uses its fourth section for text. It exported the raw text, dropping
  the decoration. `TEXT` of text also reads only the text section now, so text under a
  format such as `[$$-es-CO]#,##0` gives the text instead of staying uncalculated
  (#319, by @iglm).
- A currency format with a language tag instead of a hex LCID, such as `[$$-en-US]#,##0.00`
  or `[$$-es-CO]#,##0`, no longer fails with an unexpected error in `export_csv` with
  `formatted=true` (or stay uncalculated in `TEXT`). English tags format as the `409` LCID
  does; another language gets the same clear refusal as its LCID, pointing at
  `formatted=false` (#318, by @iglm).

## [2.5.2] - 2026-12-11

### Fixed

- Text dates with a month name after a dash or slash, such as `22-MAY-2011`, `5-JUL`, `10/Dec/2026`
  and `Dec-2026`, are treated as possible dates, as `22 May 2011` is. Formulas that use one as a
  number or in a criterion are left uncalculated. `=DATEVALUE("22-MAY-2011")` gave `#VALUE!` and
  `=SUMIF(A1:A3,">=1-Feb-2026",B1:B3)` gave 0, and edits saved those results in the file. A month
  counts in any form Excel reads: its first three letters or more, such as `Janu` (#316, by
  @agerescue).

## [2.5.1] - 2026-12-10

### Fixed

- A formula shown as elapsed time, such as `[h]:mm`, counts in days, as a constant does. Its saved
  result was taken in seconds, so `copy_range` with `paste="values"` pasted 24.5 hours as 88200
  instead of 1.0208, and filters, Remove Duplicates and PivotTables used a number 86,400 times too
  large (#312, reported and fixed by @agerescue).
- `read_range` returns such a formula in seconds, as it does a constant, also when the file has no
  saved result for it. It returned a date such as `1900-01-01T00:30:00`, which also made
  `export_csv` with `formatted` show a total between 60 and 61 days as 24 hours less.
- `copy_range` with `paste="values"` pastes a formula's time of day as a number and keeps the
  destination's format, as it does for a constant. It gave the destination the format `h:mm:ss`.

## [2.5.0] - 2026-12-10

### Security

- `export_csv` with `formatted=true` prefixes a number whose format shows it as a formula, as
  it does text. Text in a number format is shown as it is, so a workbook could give a cell the
  format `"=1+1"`, and the CSV held `=1+1`, which a spreadsheet opening the file runs
  (GHSA-q8w9-f97w-q5j5, reported by @ucsurf). Signed numbers such as `-5` are not prefixed.

### Added

- Edits save each formula with the result the built-in calculator gets for it, as Excel does,
  so totals show in Excel's Protected View, in previews and in readers such as openpyxl that
  do not calculate. Excel still recalculates when it opens the file. Formulas the calculator
  cannot reproduce, those left once about a second of calculating is used up, and those on
  large sheets that an edit reads only in part are saved without a result, as before (#307,
  reported by @maxishk).

### Changed

- `read_range` calculates sheets with thousands of formulas that have no saved result many
  times faster: the calculator no longer goes through every cell of a sheet for each
  reference it reads.

### Fixed

- `DATE` counts Excel's 29 February 1900 when the month it starts from is January or February
  1900: `=DATE(1900,1,100)` gave 101 and now gives 100, and `=DATE(1900,2,29)` gives 60, as
  Excel does. A day counted from a month before January 1900 is `#NUM!` (#309, reported and
  contributed by @agerescue).
- `DATE` rounds its arguments down as Excel does, so `=DATE(2000,1,-0.5)` is 30 December 1999
  rather than 31 December, and takes a day beyond 32767 or below -32768 as 32767, as Excel does.

## [2.4.0] - 2026-12-09

### Security

- Defined names built from other defined names can no longer keep a `read_range`,
  `trace_formula` or `goal_seek` call busy for minutes (GHSA-rrhx-q7vg-p5jc). The scan for the
  cells a formula depends on expanded every use of a name, which took time exponential in the
  depth of the names and ran before the work limit counted anything. It now expands each name
  once per depth.

### Added

- `import_csv` with `decimal=","` reads amounts with a euro sign as numbers, as German or Dutch
  Excel does when it opens a CSV: `1.698,53 €`, `149,62 €` with a no-break space, and
  `€ 1.234,5` become numbers with the format `#,##0.00 "€"` or `"€" #,##0.00`. They used to stay
  text, so `SUM` and `SUMIF` skipped them (#304, reported and contributed by @maxishk).

## [2.3.10] - 2026-12-08

### Fixed

- A workbook whose `xl/workbook.xml` declares the relationships prefix on each `<sheet>` rather
  than on the root, as openpyxl writes it when lxml is installed, can be edited again: editing a
  large sheet, or any edit that has content to put back, failed with "Unexpected error"
  (`KeyError: ''`), and content openpyxl cannot model, such as threaded comments, was dropped on
  save (#300, reported and fixed by @maxishk).

## [2.3.9] - 2026-12-03

### Fixed

- Text that becomes a number (in `replace_cells`, text to columns in `transform_range`, filter
  criteria, `import_csv` and `VALUE`) is read the way Excel reads it, as recorded from Excel:
  - a percentage stores the decimal that was written: `0.7%` is `0.007`, not
    `0.006999999999999999` (reported in #295 by @mokshupadhyay);
  - a decimal point gives `0.00%` and `#,##0.00`, as Excel formats them, not one zero per
    digit typed;
  - `$5`, `($5)`, `(5)`, `7 %`, `% 7`, exponents such as `1e3` and fractions such as `1 1/2`
    become numbers with the format Excel gives them, instead of staying text.

## [2.3.8] - 2026-12-01

### Fixed

- `export_csv` with `formatted` shows a cell in an elapsed-time format such as `[h]:mm` as Excel
  does. The cell was read as a duration in seconds and those seconds were formatted as days, so
  36 hours came out as `3110400:00`, and a total of more than about 34 days failed with
  "Unexpected error in export_csv".
- `export_csv` with `formatted` writes a number that its format cannot show, such as a negative
  date or time, the way Excel's own Save As CSV does (255 `#` characters) instead of failing with
  "Unexpected error in export_csv".
- `TEXT` and formatted output handle elapsed-time formats as Excel does: `[h]` alone counts
  negative and very large hours; `[s].0` refuses a negative value; two elapsed units, or one with
  AM/PM or after a larger time unit, give `#VALUE!`. An elapsed unit after a date part or before
  a larger unit, where Excel shows inconsistent numbers, is left uncalculated rather than guessed.
- `TEXT` reads `m` after seconds as minutes, as Excel does, when no minute came before it
  (`s mm` is seconds and minutes, not seconds and month).
- `create_pivot_table` on a column with a negative duration or date no longer writes a file that
  Excel refuses to open: the value is cached as a number, and its subtotal caption is the one
  Excel gives it.

## [2.3.7] - 2026-11-26

### Fixed

- Defined names are not case sensitive in Excel, so `set_defined_name` with `TAXRATE` now
  replaces `TaxRate` instead of writing both names, and `delete_defined_name` finds a name
  whatever its case (#283, reported and fixed by @goranai).
- A hyperlink to a defined name is accepted whatever the case of the name, as Excel follows it
  (following #283).

## [2.3.6] - 2026-11-25

### Fixed

- Filters match the way Excel does. Applying a stored filter again, which happens when a column
  with its own criteria is deleted, read an escaped `*` at the start or end of a text pattern as a
  wildcard, so a filter that excludes cells containing `*` (stored as `*~**`) showed the rows it
  hides (#279, reported and fixed by @goranai). It also read `*` in the middle of a pattern and
  `?` as plain text: Excel's `Sm?th` matches `Smith`, and `a*b` matches `axb`. Text filters such
  as `contains` no longer match numbers, booleans or blanks, which Excel never matches with a
  pattern. Equality criteria without `*` or `?` store `~` as it is, because Excel reads `~` as an
  escape only next to wildcards.

## [2.3.5] - 2026-11-24

### Security

- `import_workbook` stored two kinds of external-data content that it should refuse: Power Query
  queries (`DataMashup` parts, which can be binary) and XML parts that start with more than 64
  bytes of whitespace, which the upload scan took for binary data and did not check, so a
  padded data connection was stored. The scan now parses every part and refuses Power Query
  parts (GHSA-rqj5-pgwc-mwjx, reported by @nikhilagrawalsf).

### Fixed

- Text that Excel reads as a time of day, such as `5 PM`, `5 a` or `5:30 p`, is no longer
  converted to `#VALUE!`: the calculator now leaves formulas that turn such text into a number
  uncalculated, as it does for date text. The pattern for it ended in a backspace character instead
  of a word boundary and missed the one-letter forms (#277, reported and fixed by @kayaal34).

## [2.3.4] - 2026-11-24

### Fixed

- `RATE` returns `#NUM!` instead of -100% when the search steps below -100% and finds no rate,
  as Excel does. For example `=RATE(12,2800,-10000)` gave -0.99999999999999 and now gives
  `#NUM!`. A guess such as `=RATE(12,2800,-10000,0,0,25%)` still finds the rate (#272, reported
  and fixed by @goranai).
- `YIELD` and `ODDFYIELD` find yields below -100% a year, which Excel returns for bonds priced
  far above par; only the yield per coupon period has to stay above -100%. For example
  `=ODDFYIELD(DATE(2024,3,10),DATE(2025,1,15),DATE(2024,1,5),DATE(2024,7,15),0,250,80,4,0)`
  gave -100% and now gives -114.2%, like Excel.
- A guess of -100% or less is `#VALUE!` in `RATE` and `IRR` and `#NUM!` in `XIRR`, as in Excel,
  instead of being ignored.
- `BETA.INV`, `CHISQ.INV`, `T.INV` and `T.INV.2T` at extreme probabilities return Excel's answer
  instead of the end of the search range: `=BETA.INV(1E-300,1,1)` gave 3.1E-61 and now gives
  1E-300, `=T.INV(1E-300,1)` gave -1.3E+154 and now gives -3.2E+299. `BETA.INV` is `#NUM!` where
  the answer rounds to 0 or 1, as in Excel, and an inverse whose answer is too large for a
  number is `#NUM!`.

## [2.3.3] - 2026-11-20

### Security

- The calculator's work limit now counts the work a formula really does, so one `read_range`,
  `trace_formula` or `goal_seek` call can no longer keep the server busy far beyond it
  (GHSA-v993-rc79-g9xf, reported by @arpitjain099). Arrays are counted each time an operation
  builds or passes them on, every LAMBDA call counts the formula it evaluates, and defined
  names count each use. Functions whose work grows faster than their arguments are counted
  for that work: matrix products and inverses, regressions, text splitting, database
  criteria, coupon schedules, distribution searches, workday ranges and Bessel series. The
  scan for the cells a formula depends on counts the cells it walks. Since the work is now
  counted in full, the limit is raised so workbooks that calculated before still do.
- Some formulas took quadratic or worse time in the calculator however little they were
  charged, and now take linear time: wildcard patterns with long segments, text that almost
  reads as a number, a complex number or a date, `LCM` of many large numbers, `COMBINA` and
  `HYPGEOM.DIST` with large arguments, `AMORDEGRC` far past the asset's life, `BESSELJ` and
  `BESSELY` of high orders, and defined names built from other names in the dynamic array
  check. `TEXTJOIN`, `CONCAT` and `ARRAYTOTEXT` refuse a result longer than a cell before
  building it, `CHOOSEROWS`, `CHOOSECOLS` and `MAP` refuse arrays beyond the array limit
  before building them, and `SUBTOTAL` no longer adds a row record to the sheet for every row
  it reads.

### Fixed

- `GAMMA.INV` calculates for shape parameters of 1E16 and more instead of failing with an
  internal error, and a LAMBDA that calls itself through `LET` stops at Excel's nesting limit
  instead of running into Python's recursion limit.

## [2.3.2] - 2026-11-16

### Fixed

- A conditional format or data validation rule with several ranges keeps its formula pointing at
  the right cells when rows or columns are inserted or deleted more than once (#265).
- A table loaded from Power Query keeps its query table part when the workbook is saved.
  Without it Excel could not open the file (#264).
- Inserting, deleting or resizing the columns of a table loaded from Power Query keeps its
  query table part and its data range in step with the table, as Excel does, so the file still
  opens and refreshes. A copied sheet gets a plain table with the same data, since Excel's copy
  would also duplicate the query itself.

## [2.3.1] - 2026-11-16

### Fixed

- Threaded comments on more than one sheet are kept when a workbook is saved. The threads of
  one sheet could be replaced by those of another and then dropped by a later edit (#259).
- Text shaped like an ISO date but written with digits of another script, such as Arabic-Indic
  or fullwidth digits, is stored as text. It was rejected as an invalid date.
- Digits of other scripts are read as Excel reads them. The native digits Excel treats as 0-9
  (Arabic, Persian, Indic, Thai and a few more) count as digits in typed text (`replace_cells`,
  text to columns, filter values), CSV imports, cell references and the calculator (`VALUE`,
  `NUMBERVALUE`, `DATEVALUE`, criteria and others). Fullwidth and other digits that Excel keeps
  as text are no longer read as numbers or references.

## [2.3.0] - 2026-11-09

The formula calculator now covers 479 Excel functions (from about 366): statistical
distributions, regression, database, engineering, complex-number, securities and LAMBDA helper
functions, checked against more than 25,000 results recorded in Excel 16. Every tool was
exercised with damaged workbooks and hostile arguments, and every crash that turned up was fixed.

### Added

- The calculator computes `BASE`, `DECIMAL`, `FACTDOUBLE`, `COMBINA`, `PERMUTATIONA`,
  `MULTINOMIAL`, `SERIESSUM`, `ARABIC`, `ROMAN` (all five forms), `ASINH`, `ACOSH`, `ATANH`,
  `ACOT`, `ACOTH`, `COT`, `COTH`, `CSC`, `CSCH`, `SEC`, `SECH`, `GAMMA`, `GAMMALN`,
  `GAMMALN.PRECISE`, `ERF`, `ERF.PRECISE`, `ERFC`, `ERFC.PRECISE`, `GAUSS`, `PHI`, `FISHER`,
  `FISHERINV`, `DELTA`, `GESTEP`, `CEILING.PRECISE`, `FLOOR.PRECISE`, `ISO.CEILING`, the
  conversions between binary, octal, decimal and hexadecimal (`BIN2DEC`, `DEC2HEX`, ...),
  `BITAND`, `BITOR`, `BITXOR`, `BITLSHIFT`, `BITRSHIFT`, `MMULT`, `MDETERM`, `MINVERSE`,
  `MUNIT`, `TRANSPOSE`, `TOCOL`, `TOROW`, `WRAPROWS`, `WRAPCOLS`, `EXPAND`, `TEXTBEFORE`,
  `TEXTAFTER`, `TEXTSPLIT`, `VALUETOTEXT`, `ARRAYTOTEXT`, `ISREF`, `ISFORMULA`, `FORMULATEXT`,
  `SHEET`, `SHEETS`, `AREAS`, `ADDRESS`, and the older names `NORMDIST`, `NORMINV`, `NORMSDIST`,
  `NORMSINV`, `POISSON`, `EXPONDIST`, `BINOMDIST`, `CONFIDENCE` and `COVAR`. The range
  intersection operator (a space) is calculated.
- `TEXT` and the number formats of exported files support sections with conditions, colours,
  scientific notation, fractions, elapsed time (`[h]:mm`), the text section, General, and the
  1900 calendar's day 0 and 29 February.
- The calculator computes the probability distributions with their inverses (`BETA.DIST`,
  `BETA.INV`, `CHISQ.DIST`, `CHISQ.DIST.RT`, `CHISQ.INV`, `CHISQ.INV.RT`, `CHISQ.TEST`,
  `F.DIST`, `F.DIST.RT`, `F.INV`, `F.INV.RT`, `F.TEST`, `T.DIST`, `T.DIST.2T`, `T.DIST.RT`,
  `T.INV`, `T.INV.2T`, `T.TEST`, `GAMMA.DIST`, `GAMMA.INV`, `WEIBULL.DIST`, `LOGNORM.DIST`,
  `LOGNORM.INV`, `HYPGEOM.DIST`, `NEGBINOM.DIST`, `BINOM.INV`, `BINOM.DIST.RANGE`,
  `CONFIDENCE.T`, `Z.TEST`, `PROB`, and the older `BETADIST`, `BETAINV`, `CHIDIST`, `CHIINV`,
  `CHITEST`, `FDIST`, `FINV`, `FTEST`, `TDIST`, `TINV`, `TTEST`, `GAMMADIST`, `GAMMAINV`,
  `WEIBULL`, `LOGNORMDIST`, `LOGINV`, `HYPGEOMDIST`, `NEGBINOMDIST`, `CRITBINOM`, `ZTEST`),
  regression (`LINEST` and `LOGEST` with statistics, several variables and Excel's removal of
  repeated columns; `TREND` and `GROWTH` with several variables), `FREQUENCY`, `MODE.MULT`,
  `SKEW.P`, `TRIMMEAN`, `STEYX`, `STDEVA`, `STDEVPA`, `VARA`, `VARPA`, `ECMA.CEILING`, and the
  twelve database functions (`DSUM`, `DAVERAGE`, `DCOUNT`, `DCOUNTA`, `DGET`, `DMAX`, `DMIN`,
  `DPRODUCT`, `DSTDEV`, `DSTDEVP`, `DVAR`, `DVARP`) with AND across a row, OR across rows,
  wildcards, comparison operators and computed criteria.
- The calculator computes the complex-number functions (`COMPLEX`, `IMREAL`, `IMAGINARY`,
  `IMABS`, `IMARGUMENT`, `IMCONJUGATE`, `IMSUM`, `IMSUB`, `IMPRODUCT`, `IMDIV`, `IMPOWER`,
  `IMSQRT`, `IMEXP`, `IMLN`, `IMLOG10`, `IMLOG2` and the trigonometric and hyperbolic
  functions `IMSIN` to `IMCSCH`), `CONVERT` (every unit and prefix Excel has), `BESSELI`,
  `BESSELJ`, `BESSELK`, `BESSELY` and `ENCODEURL`.
- The calculator computes `ACCRINT`, `ACCRINTM`, `PRICEMAT`, `YIELDMAT`, `ODDFPRICE`,
  `ODDFYIELD`, `ODDLPRICE`, `ODDLYIELD`, `AMORLINC` and `AMORDEGRC`, and `LAMBDA` with `BYROW`,
  `BYCOL`, `MAP`, `REDUCE`, `SCAN`, `MAKEARRAY` and `ISOMITTED`, also for a LAMBDA called by the
  name a `LET` gave it. `COUPDAYS` on an actual basis now follows Excel at month-end maturities
  (found by bisecting 11,500 recorded settlements) and `YIELD` and the other bond functions at
  month-ends; where Excel's result cannot be reproduced (`ACCRINT` and the odd-coupon
  functions with coupon dates at the end of a month, `ACCRINT` counted from the first interest
  date on an actual basis, the statistics of a perfect `LINEST` fit, which are rounding noise in
  Excel) the cell is left uncalculated and listed, never guessed.
- `tests/fixtures/formula_golden.json` records more than 25,000 formulas from Excel 16 for the
  calculator to match.

### Fixed

- `ENCODEURL`, `FILTERXML`, `WEBSERVICE`, `FORECAST.ETS.CONFINT`, `FORECAST.ETS.SEASONALITY`,
  `FORECAST.ETS.STAT`, `STOCKHISTORY`, `IMAGE`, `FIELDVALUE` and the complex-number functions
  `IMCOSH`, `IMCOT`, `IMCSC`, `IMCSCH`, `IMSEC`, `IMSECH`, `IMSINH` and `IMTAN` were stored
  without the prefix Excel needs and showed `#NAME?` when the file was opened. A LAMBDA called
  by the name a `LET` gave it (`f(5)`) is stored with the prefix too.
- `YIELD` in the last coupon period counted the days to maturity from the coupon period, not
  from the dates, so it differed from Excel at the end of a month on a 30/360 basis.
- `COUNTIF` and the functions that share its criteria compared `"<=TRUE"` as text.
- `function_arguments.json` lists the argument counts of the functions added above.
- `goal_seek` also limits the total calculation across its iterations (5 million cell
  calculations) and stops with a clear error, where each iteration was limited alone.
- Number formats over 255 characters (Excel's limit) and formats that need more digits than the
  calculator holds are left uncalculated instead of failing with "Unexpected error" in
  `TEXT`, `FIXED`, `DOLLAR`, `export_csv` and PivotTable subtotal captions, and a hostile
  format can no longer make every caption tens of kilobytes long.
- `import_csv` counted delimiters inside quotes when refusing a line with too many cells; only
  field separators count now.
- `trace_formula` with `evaluate` steps through a run of operators (`=A1+A2+...`, up to
  Excel's 8,192 characters) in a loop, instead of refusing a formula more than 150 levels deep:
  nesting is bounded by the 64 levels the parser already accepts.
- `describe_sheet` lists at most 200 entries of each list and cuts a note at 1,000 characters;
  `more` counts what was left out.
- A damaged sheet part (XML that is not well formed, a corrupt compressed part, a cell style
  that does not exist) is reported as an unreadable workbook, not "Unexpected error", by
  `describe_workbook`, `read_range`, `find_cells`, `export_csv`, `goal_seek` and the others
  that read sheets while streaming them.
- A workbook file opened by a tool that then failed to read it is closed again at once.
- `insert_rows_or_columns` and `delete_rows_or_columns` refuse rows or columns past Excel's last
  before saving, instead of failing after the file was written; inserting rows or columns next
  to a cell without a format no longer fails.
- `goal_seek` and `trace_formula` on a workbook without worksheets give a clear error.
- Numbers typed in a formula or coerced from text keep their first 15 digits, as in Excel
  (`=GCD(9007199254740993,3)` is 3). Multiplication, division and `^` give 0 for a result below
  the smallest normal double; addition, subtraction and most functions keep it. A stored
  number that small, or too large for a double, is read as Excel reads it.
- `MATCH`, `XMATCH`, `VLOOKUP`, `HLOOKUP`, `LOOKUP` and `XLOOKUP` follow Excel's bisection on
  unsorted data and data of mixed types, treat a blank lookup value as Excel does, and take
  every search mode. `ROWS`, `COLUMNS` and `INDEX` know the true size of a whole row or
  column, and `INDEX` returns a reference. An undefined name is `#NAME?`.
- `SUBTOTAL` and `AGGREGATE` count manually hidden rows and leave out rows hidden by a filter
  (any hidden row of a sheet with an active filter). `DATEDIF` gives `"MD"`, `"YD"` and
  `#NUM!` for an unknown unit as Excel does. `PRICE`, `YIELD`, `DURATION` and `MDURATION`
  with month-end maturities and Actual/Actual are calculated. `VDB` over fractional periods
  is calculated where the result is certain. `ROW` and `COLUMN` of a name and of whole rows.
- `YEAR`, `MONTH`, `DAY`, `WEEKDAY`, `HOUR`, `DAYS` and friends follow Excel for serial
  numbers 0, 60 and 2958465 and give `#NUM!` beyond them; `MOD` of tiny divisors, `SMALL`
  and `LARGE` with k below 1, `AND`/`OR`/`XOR` with typed-in text, `VALUE(TRUE)`, and the
  text of numbers beyond 15 digits (rounded, not cut) match Excel. Text that Excel could read
  as a date or time is left uncalculated rather than guessed.
- Arithmetic that overflows a double now gives `#NUM!` as in Excel instead of an uncalculated
  cell or a wrong value. Whole numbers stored in cells are calculated as doubles, so a chain like
  `=A1^A1^...` with `A1` holding 3 no longer builds a huge exact integer. `COMBIN`, `PERMUT`,
  `CEILING`, `FLOOR`, `MROUND`, `QUOTIENT`, `SINH` and `COSH` return `#NUM!` when the result is
  too large, and the calculator reproduces Excel's other limits: `MOD` with a quotient from
  1.1259E12 on, `SIN`/`COS`/`TAN` from 2^27 on, `GCD` and `LCM` beyond 2^53, `COMBIN` and `PERMUT`
  from 2^31-1 on, and a negative base raised to a whole number of 2^32-1 or more. `ROUND` and
  `TRUNC` of a number with more than 28 digits no longer fail.

## [2.2.9] - 2026-11-09

### Fixed

- A formula with a long chain of operators (`=A1+A1+...` up to Excel's 8,192 characters)
  overflowed the stack of the calculator: `read_range` reported the cell as uncalculated and
  `trace_formula` and `goal_seek` failed with "Unexpected error". The calculator, the
  dependency walks and the dynamic array check now loop over operator chains instead of
  recursing, and calculate them. `trace_formula` with `evaluate` refuses a formula more than
  150 levels deep with a clear message, and a run of more than 64 `%` operators counts toward
  the 64 nesting levels like other nesting.

## [2.2.8] - 2026-11-09

### Security

- A shared formula (a formula filled down, stored once) is translated for each cell that uses
  it when a sheet is loaded or streamed, so one long formula shared by many cells kept the
  server busy far longer than the cells suggested (GHSA-gpj4-f8p7-cg2v, found by the
  maintainers). The text that a workbook's shared formulas expand to is now counted before any
  of it is translated and refused past 128 characters per loaded cell on average
  (`--max-loaded-cells` times 128), whatever range the file says the formula covers. An
  array formula whose declared range is larger than `--max-cells` is refused when the file is
  edited, instead of filling the range with cells. A shared formula is also taken apart once
  for the whole group instead of once per cell, which makes loading one several times faster.

## [2.2.7] - 2026-11-09

### Security

- `transform_range` (text to columns) and the other tools that build something from what cells
  hold now count it as they build it and refuse at the limit, so a refused call costs no more
  than the limit allows (GHSA-g84x-r4rx-gp3v, reported by @arpitjain099). Text to columns
  counts the pieces as it makes them instead of after splitting every row. One call reads,
  sorts, compares, exports, searches or returns at most 256 characters of text per cell on
  average (`--max-cells` times 256): `read_range` ends a page when its text reaches that,
  `replace_cells` works out a text shared by many cells once and refuses results longer than a
  cell, `import_csv` refuses a record with too many fields before reading it, and the
  calculator counts the text of the cells it reads. PivotTables count the text of their source
  and refuse a table that the items of its axes would make too large before building it. Table
  slicers and totals rows no longer make a cell for every row a file declares for its table, and
  saving refuses a workbook whose text would expand past what the server can open again.

### Fixed

- A weekday date series with a large step no longer takes time in proportion to the step, and
  `fixed_widths_chars` widths must be positive. `autofit_columns` reads the sheet once however
  many columns it lists.


## [2.2.6] - 2026-11-01

### Fixed

- A workbook with a table slicer made before a PivotTable slicer or timeline no longer fails
  to open in Excel: the `<ext>` entries of the workbook's and sheets' `<extLst>` are written in
  the order Excel uses.

## [2.2.5] - 2026-10-31

### Security

- `import_workbook` no longer stores uploads as macro-enabled workbooks (`.xlsm`, `.xltm`)
  unless the server is started with `--allow-vba-write`, the same rule `create_workbook`
  follows, whatever the upload holds (GHSA-px2f-qx58-w2qr, reported by
  @anelyberdecias-oss). Uploads to `.xlsx` and `.xltx` paths still have macros removed.
- `create_chart` now checks the size of the ranges it is given, and the number of series they
  make, before it builds anything, so one request cannot make the server work for minutes
  (GHSA-pwqg-v6rw-x2xh, reported by @anelyberdecias-oss). Chart ranges are limited by
  `--max-cells` like other ranges, and one call to `set_sheet_layout` can change at most 10,000
  rows in total.
- Slicer and timeline names are written to the workbook escaped, and names read back from a
  file are unescaped, so a name can no longer change the structure of the XML around it
  (GHSA-xw9m-c2v4-2hhq, reported by @anelyberdecias-oss). Slicer names and captions are limited
  to 255 characters as in Excel, and every tool refuses text with characters that XML cannot
  hold (control characters other than tab and line break).

## [2.2.4] - 2026-10-31

- Saving a workbook after a cell patch is fast again on huge sheets that have only a few cells
  to patch (dynamic array cells): a few cells are looked up by address instead of scanning
  every cell, which GHSA-5px3-v5xm-4jhw's fix made about 1.3 s slower per 2 million cells.

### Fixed

- A workbook with a sparkline that has no location (`<xm:sqref>`) no longer fails with
  "Unexpected error" and a logged traceback when rows or columns are edited or sparklines are
  deleted. Excel itself cannot open such a file, so the server refuses it with a clear error.
  Ignored errors and protected ranges without `sqref`, sort conditions without `ref`, and a
  malformed list of slicer caches are refused the same way.

## [2.2.3] - 2026-10-30

### Security

- A crafted workbook can no longer make saving it take quadratic time (GHSA-5px3-v5xm-4jhw,
  reported by @q7256). Conditional formats of Excel 2010 that the server cannot restore are
  removed in one pass over the sheet's extensions instead of one pass per rule. The same flaw
  is fixed wherever preserved content was rescanned per item: elements that close themselves
  in sparkline, conditional format and validation extensions, the relationships and part names
  of a package, cells with dynamic array metadata, and slicer caches that no slicer uses.

## [2.2.2] - 2026-10-21

### Security

- A small workbook can no longer make the server use gigabytes of memory by holding millions of
  cells: the size limits counted bytes, and memory depends on cells (GHSA-5p2h-j6m4-5fm2,
  reported by @arpitjain099). The cells and rows of each worksheet, and the cells of merged and
  hyperlink ranges, are now counted before the sheet is parsed, and a workbook that would create
  more than 3,000,000 is refused. `--max-loaded-cells` (`EXCEL_MCP_MAX_LOADED_CELLS`) sets the
  limit. Reads that stream (`read_range`, `export_csv`) are not affected.
- Pillow, used to read images for `insert_image`, is required at 13.0 or later, which fixes
  memory-safety and denial-of-service issues in its image decoders (CVE-2026-112895 and
  others); 2.2.1 allowed only 12.x.

- Sheets whose rows or cells carry no `r` attribute, as some writers make them, are edited
  through the large-sheet path like any other, instead of being loaded whole.
- `describe_sheet` of a large sheet no longer parses every cell: it reads the notes, links, hidden
  rows and used range from the rows that carry them and from the sheet's XML, with the same result.
  A `create_pivot_table` source whose formulas have no stored results, which needs the cells in
  memory to be calculated, says to open and save the workbook in Excel when it is over the limit.

## [2.2.1] - 2026-10-18

- Edits that look at every cell of a large sheet no longer load it whole. On a 200,000-row
  sheet with four filled-down formula columns (Excel's file / one written by openpyxl):
  inserting or deleting rows took 140-170 s and now takes 9 / 16 s, inserting or deleting columns
  93-218 s and now 10-13 / 13-18 s, `replace_cells` about 100 s (any text) and now 4 s when the text is
  rare (40 / 32 s when it changes 200,000 formulas), `sort_range` of 100,000 rows 31 / 25 s and
  now 21 / 15 s, `copy_sheet` of 950,000 cells 94 s and now 4 s, and `create_pivot_table`
  108 s (50,000 rows: 28 s) and now 19 s (8 s). Their results are the ones loading
  the whole sheet gave. How:
  - Rows that only move are renumbered in their XML, and the references in their formulas are
    rewritten as text; a group of filled-down formulas that the edit cuts, or whose references
    it cuts, is parsed and becomes ordinary formulas, as Excel splits it. Only the rows around
    the edit are parsed.
  - `replace_cells` parses only the blocks of rows that may hold the text. A copy of a sheet
    shares the original's rows that were not parsed. A PivotTable source is read as the file
    stores it (the stored results of formulas) when every formula has one.
  - Rows that are parsed are read and written as text instead of through an XML library, 2 to 3
    times faster, in the forms Excel and openpyxl write; any other form goes through openpyxl.
  - Formulas made only of plain cell references are moved, translated and checked by the formula
    check once per shape instead of by the tokenizer one by one. The check gives the same
    answers (tests compare it with the tokenizer on random formulas).
- Inserting columns creates the formats of the inserted cells once per kind of neighbour
  instead of once per cell, which was most of the 130 s that inserting two columns into a
  200,000-row sheet took.
- `copy_sheet` of a sheet over the cell limit is refused without loading the sheet (it took
  31 s to count its cells). `rename_sheet` of a sheet that a large sheet refers to, and
  `create_pivot_table` on the sheet of its source, no longer parse every row of the large
  sheet.

## [2.2.0] - 2026-10-18

### Added

- `import_csv` reads a `.csv` or `.tsv` file into a sheet (new or existing) at a cell, and
  `export_csv` writes a range as a CSV file. Import detects the delimiter (or takes `comma`,
  `semicolon`, `tab`, `pipe`), reads UTF-8 with or without a BOM, UTF-16 and `cp1252`, keeps
  quoted fields and line breaks in them, and types fields as Excel's import does: numbers
  (also `1,234.50` and `12%`; `decimal` for a decimal comma), `TRUE`/`FALSE` and ISO dates
  become values. Text Excel would alter stays text: leading zeros, more than 15 digits and
  numeric dates such as `01/02/2026`, which are read only in the `date_order` you name.
  `as_text` keeps everything as text. Export writes raw values (ISO dates) or, with
  `formatted`, what Excel shows, with any delimiter and encoding including `utf-8-sig` (a BOM
  for Excel). Both stay within `--max-cells` and the file size limit, and go through the path
  gate (only `.csv` and `.tsv` files).
- CSV formula injection: imported fields are never formulas. Text starting with `=`, `+`, `-`
  or `@` (or a tab or carriage return) is stored as text with Excel's quote prefix, so editing
  the cell does not run it; a field that is a number, such as `-5`, is a number. On export,
  text cells starting with those characters get a `'` prefix (`escape_formulas`, on by
  default); numbers never do.
- `--tools AREAS` (`EXCEL_MCP_TOOLS`) offers only the core tools (`describe_workbook`,
  `describe_sheet`, `read_range`) and the chosen areas, to cut the context the tool list uses.
  Areas: `workbooks`, `csv`, `sheets`, `data`, `formulas`, `formatting`, `tables`, `charts`, `pivots`,
  `slicers`, `names`, `notes`, `images`, `vba`. It combines with `--read-only` and
  `--allow-vba-write` (VBA writing needs the flag and the `vba` area). An unknown area stops the
  server at startup with the valid names.
- `trace_formula` audits formulas like Excel's Formulas tab, calculated by the built-in engine
  (read-only): `precedents` (the cells and ranges a formula uses) and `dependents` (the
  formulas that use a cell or range), one level or all, across sheets, defined names, table
  references and spill references, merged into A1 ranges by sheet, with `INDIRECT` and
  `OFFSET` followed to the cells they compute and the formulas where that cannot be worked
  out listed as `unknown`; and `evaluate`, the steps of Evaluate Formula (each
  sub-expression with its value, innermost first, only the branches Excel takes). Results are
  capped at 200 ranges and 100 steps, with `more` counting what was left out.
- `goal_seek` is Excel's Goal Seek: it changes a constant until a formula reaches a value
  (within 0.001, at most 100 iterations) and stores the answer, or changes nothing and says
  that it may not have found a solution. It refuses a target without a formula, an input that
  holds a formula or text, a formula that does not depend on the input, and a formula the
  calculator cannot calculate. Results are checked against `Range.GoalSeek` and
  `Range.DirectPrecedents`, `Precedents`, `DirectDependents` and `Dependents` recorded from
  Excel (`tests/fixtures/audit_golden.json`).

- Edits and descriptions of large workbooks are much faster. A sheet of 1 MB or more (of XML)
  is loaded without its rows: an edit parses only the blocks of 128 rows it touches, and the
  save writes those and copies the other rows as the file has them (their stored formula
  results are dropped, as for any edit). A 10-cell write to a 200,000-row sheet went from
  about 50 s to 3 s (50,000 rows: 11 s to under 1 s), and `describe_workbook` finds the used range in the sheet's XML text instead of
  parsing every cell (200,000 rows: 12 s to 1.4 s). Sheets with array or data-table formulas or cell
  metadata, and macro-enabled workbooks, are still loaded whole; so are edits that look at
  every cell (inserting rows, sorting, replacing).
- Sheets with shared formulas, which Excel writes whenever a formula is filled down, get the
  same fast edits, so most large workbooks made in Excel do. A block of rows is translated from
  the master formula wherever it is, and a master in a block that was parsed is written as a
  master again, so the rows kept from the file still refer to it. Overwriting a master parses
  the blocks of its range, and its formulas become ordinary ones, as when every row is parsed.

### Fixed

- `=EXP(1000)` and other overflowing exponentials are `#NUM!`, as in Excel, instead of
  leaving the formula uncalculated.

## [2.1.1] - 2026-10-16

### Fixed

- `create_pivot_table` (and the slicers and timelines that make PivotTables again) accept the
  sources Excel pivots without complaint, and show what Excel shows: columns that mix text,
  numbers, dates, booleans and blanks; cells with errors or formulas (their stored results, or
  the calculator's); times and durations. Row, column and filter fields list every kind of
  item in Excel's order; sum, average, min and max use the numbers (and dates, as serial
  numbers) and skip the rest, count counts what is not blank, and an error among the values
  is the result, including in the counts of totals. The cache holds the flags and items Excel
  writes (`containsMixedTypes`, `b`, `e`, `d` ...), a field's number format is the one all its
  cells share, and a timeline needs a field of dates only. Grouping a mixed field is refused
  as in Excel ("Cannot group that selection"). Fixes #215.

- Editing a workbook that holds a large PivotTable no longer parses its cache records: any tool
  on a 134,000 by 13 source now takes as long as on the same workbook without the PivotTable
  (`add_slicer` 93 s to 40 s, `write_range` 90 s to 36 s, `describe_sheet` 60 s to 19 s) and
  peaks at 1 GB instead of 2.9 GB. The records are kept as they are in the file; a slicer on a
  field without shared items reads that one column from them.

## [2.1.0] - 2026-10-16

### Added

- `--max-pivot-cells` (`EXCEL_MCP_MAX_PIVOT_CELLS`) sets the largest PivotTable source, and
  `--max-cells` (`EXCEL_MCP_MAX_CELLS`) the most cells one call may read, write or format.
  `--max-file-mb` now has `EXCEL_MCP_MAX_FILE_MB`. The error for an oversized source names the
  option that raises it (#210).

- PivotTable sources may have up to 3,000,000 cells (was 100,000, the general range limit), so
  a sheet of 134,000 rows by 13 columns can be summarized. Creating a PivotTable from such a
  source is faster (92 s to 54 s) and uses half the memory (2.1 GB to 1.0 GB), because the
  pivot cache records are written as XML text instead of one object per value.

### Fixed

- TOOLS.md now documents every nested parameter (arrays of objects, optional objects and
  objects within objects, such as `create_pivot_table`'s `value_fields`) with each field's
  type, requirement, default, allowed values and description, and describes `path`, `sheet`,
  `range`, `at` and `cell` (#209).

## [2.0.0] - 2026-10-11

2.0 grows the server from 26 to 42 tools: charts of every Excel type, PivotTables, slicers,
sparklines, sorting, find and replace, print setup, protection and opt-in VBA writing. It
calculates formulas without Excel, updates references on every structural edit as Excel does,
and keeps content it cannot model instead of deleting it. Tool parameters and results are now
consistent, which breaks 1.x clients; see "Upgrading from 1.x" at the end.

### Added

- Tools: `set_table`, `create_pivot_table`, `delete_pivot_table`, `delete_chart`,
  `add_sparklines`, `delete_sparklines`, `add_slicer`, `delete_slicer`, `sort_range`,
  `transform_range`, `replace_cells`, `set_defined_name`, `delete_defined_name`, `set_note`,
  `delete_note`, `insert_image`, `delete_image` and `set_workbook_settings`.
- Opt-in VBA writing: `--allow-vba-write` (or `EXCEL_MCP_ALLOW_VBA_WRITE=1`) adds
  `write_vba_module` and `delete_vba_module` for `.xlsm`/`.xltm` files (standard, class,
  `ThisWorkbook` and sheet modules; creates the VBA project if needed). Absent by default and
  in `--read-only` mode; code is stored, never run. `create_workbook` can then create
  `.xlsm`/`.xltm`.
- Formula calculation: `read_range` in `values` mode calculates formulas with no stored result
  (about 260 functions, including `LET`, `SORT`, `FILTER`, `UNIQUE`, `SEQUENCE`, `SUBTOTAL`,
  `AGGREGATE`, `INDIRECT`, `CELL`, `INFO`, `HYPERLINK`, structured references and spill
  references `A1#`), checked against 2,800+ results recorded from Excel. Results Excel stored
  are kept; formulas it cannot reproduce are returned as null and listed in `uncalculated`.
  Work per call is bounded. `read_range` also accepts whole-column and whole-row spans
  (`B:B`, `2:3`).
- Formulas are checked against Excel's syntax and argument counts before anything is written,
  in every place a formula can be stored (`Formula '=SUM(A1:' is not valid: unclosed '('.`).
  Functions added after 2007 are stored with the `_xlfn.` prefix. Formulas that return several
  values are stored as dynamic array formulas, as Excel stores them, and every save
  recalculates their spill ranges (`#SPILL!` where cells are in the way); `write_range`
  reports formulas that a non-empty cell blocks in `blocked`.
- `create_chart`: any ranges on any sheet through `series` (or a `source` block, with
  `series_in`), `replace` and `name`, a chart sheet when `at` is omitted; types `doughnut`,
  `radar`, `bubble` and the Excel 2016 `waterfall`, `histogram`, `pareto`, `box_whisker`,
  `treemap`, `sunburst` and `funnel`; scatter subtypes (`scatter_style`); combo charts and
  secondary axes; trendlines and error bars; axis title, scale, `log`, `reverse`, number
  format, gridlines and label position; data labels; series colors and markers; `grouping`,
  `colors`, `legend`, `title_size`, `plot_color` and `style`. Options that do not fit the chart
  type are rejected.
- `create_pivot_table` makes a real PivotTable that Excel refreshes, with its figures also
  written to the cells (matching Excel's, checked against about 200 recorded PivotTables):
  `show_as` and `number_format` per values field, `field_settings` (`show_items`, `sort`,
  `group_dates`, `group_numbers`), `calculated_fields`, `layout`, `subtotals`, `values_in`.
- `add_slicer` and `delete_slicer`: slicers for tables and PivotTables and timelines for
  PivotTable date fields, with selection (filtering the PivotTable or table), style, columns,
  sort, and one slicer for several PivotTables that share a cache. Grouped dates work.
- `add_sparklines`: line, column and win/loss sparklines with colors, emphasized points, axis
  options and date axes.
- `set_table` takes `options` like Excel's Table Design tab (style, header row, totals row with
  a function per column, banded rows and columns, first and last column, filter buttons),
  calculated columns (`=[@Price]*[@Qty]`, filled into new rows) and resizing through `range`.
- `add_conditional_format`: the rule types of Excel's menu (`top`, `bottom`, `above_average`,
  `below_average`, `duplicate`, `unique`, `contains_text`, `not_contains_text`, `begins_with`,
  `ends_with`, `date`, `blanks`, `no_blanks`, `errors`, `no_errors`, `icon_set` with the 17
  standard sets plus `3Stars`, `3Triangles` and `5Boxes`, custom `icons`, `thresholds`,
  `reverse`), Excel 2010 data bars (gradient or solid, border, negative bars, axis),
  `hide_values`, `stop_if_true` and `priority`.
- `add_data_validation`: list `source` from cells or a name, `time` type, input message
  (`prompt_title`, `prompt`), `error_style`, `error_title`, and dates written as `2026-01-31`.
- `set_sheet_layout`: hide, show and group rows and columns (`rows`, `columns`); sheet
  `visibility`, `position` and `view` (zoom, gridlines, headings, right to left, active sheet,
  selected cell); `print_setup`; sheet `protection`; and `auto_filter` with criteria (values,
  comparisons, top or bottom N, average, fill color) that hides the rows that fail. A table is
  filtered by passing its name as `range`.
- `write_range` takes `links`: hyperlinks to `http`, `https`, `mailto` or places in the
  workbook, with a tooltip. `format_range` sets `locked` and `formula_hidden`. `clear_range`
  has `clear: "rules"` (conditional formats and validation).
- `copy_range` takes `paste` (`all`, `values`, `formulas`, `formats`), `transpose` and
  `skip_blanks`. `transform_range` runs `remove_duplicates`, `text_to_columns` and `fill`
  (Fill Down, Right and Series).
- `describe_sheet` lists charts, images, PivotTables, slicers, timelines, sparklines, notes,
  hyperlinks, hidden rows and columns, the print area, protection and view, each object by
  `name`. `describe_workbook` also returns document properties, calculation settings, the
  active sheet, `chart_sheets` and object counts per sheet.
- Editing keeps content that openpyxl cannot model, byte for byte: sparklines, Excel 2010
  conditional formats and validation, slicers and timelines, newer chart types, threaded
  comments, dynamic array metadata, shapes, form controls, header and footer pictures, custom
  XML and PivotTable extensions. Content whose target is deleted follows Excel (an unused
  slicer cache is removed, validation formulas become `#REF!`).
- `Limits` gains `max_copy_cells` (`copy_sheet`), `max_unpack_factor` and
  `max_compression_ratio`.

- Built on the MCP Python SDK 2.3, which supports the 2026-07-28 protocol revision. Tool
  schemas write unions as `anyOf` of single types instead of `"type": [...]` lists, which some
  clients (Gemini, strict validators) reject.
- **Breaking:** consistent parameters, one name per concept: `sheet`, `range`, `at` (the
  top-left cell of whatever is placed), `source`, `name`, with units in names (table below).
  Charts and images are selected by `name`, not by index.
- **Breaking:** `set_table` replaces `create_table` and also changes an existing table
  (`style` and `striped_rows` moved into `options`; new tables use `TableStyleMedium2`).
  `create_pivot_table` replaces `create_summary_table`; its result is a PivotTable.
- **Breaking:** `create_chart` loses `show_legend`, `data_sheet` and the options
  `x_axis_title` and `y_axis_title`; `options.legend` is `bottom`, `right`, `left`, `top` or
  `none` and defaults to Excel's for the chart type; `at` is optional. `create_chart` is
  marked destructive, since `replace` overwrites a chart.
- **Breaking:** charts are drawn as current Excel draws them: gray text, light gridlines, no
  rounded corners, one color per series, gaps between clustered columns. Scatter charts plot
  points, line charts are straight without markers unless `smooth` or `markers` is set, and
  horizontal bar charts list rows top-down.
- **Breaking:** compact results. `read_range` returns `{range, values, next_range?}` (no
  `sheet` or `truncated`; page on while `next_range` is present) and omits trailing empty
  cells and rows. `find_cells` returns `matches` as `{sheet: {cell: value}}`.
  `describe_workbook` returns `sheets`, `defined_names` (objects with `name`, `refers_to`,
  `sheet`; hidden names left out) and `has_vba`, without path, size or counts.
  `list_workbooks` returns `{path: size_bytes}`. `describe_sheet` drops `chart_count` (use
  `charts`) and empty fields. Midnight dates read as `2026-01-31`.
- **Breaking:** tools that change a workbook return a small object (`sheet`, `range`, `name`,
  and a `note` where needed) instead of a sentence, and list no output schema; only tools
  that return data keep one.
- **Breaking:** `set_sheet_layout` takes `column_widths_chars` and `row_heights_pt` as objects
  (`{"A": 20}`, `{"1": 30}`), and `auto_filter` is an object (`range`, `filters`, `remove`).
- **Breaking:** `add_conditional_format` rules that format cells need a `fill_color` or
  `font_color`, and fields that do not fit the rule type are rejected. New rules take the next
  free priority.
- **Breaking:** `add_data_validation` `error_message` and `prompt` are limited to 255
  characters, and a list needs `options` or `source`.
- `insert_rows_or_columns`, `delete_rows_or_columns` and `rename_sheet` update references as
  Excel does, workbook-wide: formulas, names, conditional formats, validation, merges, tables,
  filters, print settings, charts, images, PivotTables, sparklines and shapes. Like Excel,
  an edit that would cut through an array formula, a PivotTable or a table header fails and
  saves nothing. Rows inserted into a table get its calculated column formulas.
- `copy_sheet` copies what Excel's "Create a copy" does: validation, conditional formats,
  images, charts (re-pointed at the copy), tables (renamed), PivotTables, slicers and
  timelines, shapes, form controls, embedded objects, protected ranges, freeze panes, filters,
  print setup, protection and sheet-scoped names. What it cannot copy is named in the
  result's `note`.
- `INDIRECT`, `CELL` and `INFO` are allowed in formulas, since they only read the open
  workbook and the host. `HYPERLINK` is allowed with a literal `http://`, `https://`,
  `mailto:` or `#Sheet!A1` link.
- `read_range`, `find_cells` and `describe_workbook` stream the workbook: memory stays flat
  instead of growing with the sheet, and formulas without stored results are calculated from
  the rows they use. `import_workbook` checks uploads without loading every cell.
- Invalid arguments are reported as one readable line per problem, with suggestions
  (`rnage: unknown field; did you mean 'range'?`). Invalid formula syntax fails with
  `InvalidFormulaError`.
- An edit whose saved file would exceed the file size limit is refused and leaves the file
  unchanged.
- Tool schemas are much smaller: no generated titles, `null` unions or defaults for absent
  values, and `path`, `sheet` and range parameters are explained once in the server
  instructions. A test keeps the total under a budget.

### Removed

- **Breaking:** `create_table` (use `set_table`) and `create_summary_table` (use
  `create_pivot_table`).

### Fixed

- `write_range` stored formulas that return several values (`=SUM(A1:A5*2)`) as plain
  formulas, which Excel showed with `@` and a single value; they are now dynamic array
  formulas.
- Formulas using `IFS`, `XLOOKUP`, `TEXTJOIN`, `STDEV.S`, `SORT` and other newer functions
  showed `#NAME?` in Excel (`SORT` made the file unopenable) because the `_xlfn.` prefix was
  missing. Formulas are shown as typed, without `_xlfn.`, `_xlws.` or `_xlpm.`.
- Editing a workbook silently deleted sparklines, slicers, timelines, threaded comments,
  newer chart types, shapes, form controls and the other content listed under Added, and
  damaged charts (chart style, rounded corners, plot area fill, area chart axes, empty labels
  shown as "None"). With several PivotTable caches, every cache after the first was linked to
  the first one's records.
- Chart titles, axis titles and legends sat on top of the plot in Excel.
- Date limits in data validation (`2026-01-31`) were stored as the formula `2026-01-31`.
- Inserting or deleting rows or columns left hyperlinks in place; they move with their cells,
  and `copy_range` copies them.
- `set_sheet_layout` could write overlapping column definitions.
- `format_range` `font_name` took no effect in Excel on files this server creates; setting a
  name now clears the theme font scheme, as picking a font in Excel does.
- Dates written with `write_range` into a default-width column showed `####`; the column now
  widens to fit.
- `import_workbook` into an `.xlsx` or `.xltx` path left an orphan VBA project; it is removed,
  as Excel does.
- New workbooks named "openpyxl" as their creator.
- A drive-relative path such as `C:book.xlsx` gets a clear error.
- A tool that fails unexpectedly reports "Unexpected error in <tool>; see server log" and logs
  the exception, instead of the SDK's "Error executing tool <tool>".

### Security

- Every workbook the server opens is checked against the zip bomb limits
  (`max_unpack_factor`, `max_compression_ratio`), not only uploads. GHSA-jf2g-fjwq-rjr6
- `import_workbook` checks every XML part wherever it is stored; rejects duplicate or unsafe
  part names, data connections, query tables, external links, linked OLE objects and external
  relationships other than hyperlinks; caps expanded size and compression ratio while
  reading; and scans in constant memory with a nesting limit. Hyperlinks to files, network
  locations, schemes other than `http`, `https` and `mailto`, or with credentials are removed
  and reported in `note`. GHSA-99mr-c7r6-xhrc
- Network (UNC) paths, Windows device paths and reserved device names are rejected, with or
  without `--allow-dir`, unless the allowed folder is on that share; the rules apply again to
  the resolved path. GHSA-wgvf-cmgr-7573
- Excel 4.0 macro functions that read files, the system or workbook internals, or run other
  programs (`FILES`, `GET.*`, `APP.*`, `RUN`, `EXEC`, `SEND.KEYS`, `SQL.*`, `MAIL.*` and
  related) are blocked in every formula, including defined names. GHSA-w7wm-p57p-8q22
- The formula calculator matches wildcards without backtracking, limits formula length and
  nesting, checks sizes before building text and arrays, and ends hostile formulas as
  uncalculated cells.
- Reading a VBA project fails fast on malformed containers and caps the module count and the
  decompressed size. GHSA-mvpx-mwxr-g2f5

### Upgrading from 1.x

| 1.x | 2.0 |
| --- | --- |
| `create_table` (`style`, `striped_rows`) | `set_table` (`options.style`, `options.striped_rows`) |
| `create_summary_table` (`source_range`, `group_by`, `values`, `target_sheet`, `target_cell`) | `create_pivot_table` (`source`, `row_fields`, `value_fields`, `sheet`, `at`); a value's `aggregation` is `function` |
| `create_sheet` `sheet` | `new_name` |
| `insert_rows_or_columns`, `delete_rows_or_columns` `at` | `start` |
| `write_range` `start_cell` | `at` |
| `copy_range` `target_cell`, `target_sheet` | `at`, `to_sheet` |
| `create_chart` `anchor_cell`, `data_range`, `data_sheet` | `at`, `source` (`Data!A1:C13`) |
| `create_chart` `options.show_legend`, `x_axis_title`, `y_axis_title` | `options.legend`, `options.x_axis.title`, `options.y_axis.title` |
| `set_sheet_layout` `column_widths`, `row_heights` (lists) | `column_widths_chars`, `row_heights_pt` (objects) |
| `set_sheet_layout` `auto_filter: "A1:F100"` | `auto_filter: {"range": "A1:F100"}` |
| `describe_sheet` `chart_count`, `column_widths` | `charts`, `column_widths_chars` |
| `describe_workbook` `defined_names` (strings) | objects with `name`, `refers_to`, `sheet` |
| `read_range` `sheet`, `truncated` | removed; page while `next_range` is present |
| `find_cells` `matches` as a list | `{sheet: {cell: value}}` |
| Results as sentences | objects with `sheet`, `range`, `name` |

## [1.1.2] - 2026-10-08

### Security

- `import_workbook` checked only cell formulas, so a blocked function or a link to another
  workbook could be stored in a defined name (including a print area), a conditional
  format, a data validation rule or an Excel 2010 extension. It now checks every formula in
  the uploaded file. GHSA-69rc-6f6g-43xj (@NotAFlightRisk). Workbooks whose data
  validation uses `INDIRECT` (a common way to build dependent drop-down lists) or `CELL`
  are now rejected on import, as those rules already are when written through the tools.
- The formula check missed links to another workbook written without square brackets
  (`=Budget.xlsx!Sales`, `='\\server\share\book.xlsx'!Sales`), references to another
  workbook that end in a function call, and blocked functions after a range operator
  (`=SUM(A1:INDIRECT("B2"))`). A reference can now only name sheets of the workbook it is
  written to, so a formula that refers to a sheet that does not exist yet is rejected
  until that sheet is created. GHSA-frr9-2j4w-q923 (@zachary-satterly).
- Warnings from libraries such as openpyxl, which can quote workbook content (for example
  a defined name used as a print area), are no longer written to stderr. They are logged
  only with `--log-level DEBUG`.

## [1.1.1] - 2026-09-28

### Fixed

- `read_vba` hides procedure attributes such as `Attribute Macro1.VB_ProcData...`, as the
  VBA editor does.

- The README setup instructions cover current clients: Claude Desktop, Claude Code,
  Cursor, VS Code, OpenAI Codex, Gemini CLI and Devin Desktop.

## [1.1.0] - 2026-09-28

### Added

- `read_vba` shows the VBA macro code in `.xlsm` and `.xltm` workbooks, module by module,
  with each module's kind (standard, class, document or form). The code is only read,
  never run. `describe_workbook` reports `has_vba`.

- The license names the author in full.

## [1.0.0] - 2026-09-28

A rewrite on the MCP Python SDK 2 and the MCP specification 2026-07-28, with a redesigned
tool set, a security hardening pass and a test suite.

### Security

- Formulas are checked on every write path, including `write_range`, conditional formats
  and data validation. The old check could be bypassed with lowercase names, a space before
  the parenthesis, or by writing through `write_data_to_excel`. The new check tokenizes
  formulas, normalizes function names, blocks a wider set of functions (including Excel 4
  macro functions and Google Sheets `IMPORT*` functions) and rejects DDE links and
  references to other workbooks. GHSA-vx23-x2cw-j2pq (@ACD421), GHSA-hcx2-gw6f-x9fq
  (@kkkh1), GHSA-h9g4-ghf5-r372 (@cawa102), GHSA-fqrm-pw9q-4hx4 (@arpitjain099),
  GHSA-wxp4-xc9x-vpxj (@hackchang), GHSA-9h7m-8h6c-6jh7 (@geo-chen), #119 (@joergmichno)
  and #134 (@EmersonZh).
- Every operation on a range is limited to 100,000 cells, and reads are paged, so a request
  for the whole grid no longer hangs the server. GHSA-27w4-5876-h4xq (@EQSTLab, @min8282)
  and GHSA-9r4q-rmpw-qv95 (@EQSTLab).
- Paths are confined to the `--allow-dir` folders after resolving symlinks, only Excel file
  extensions are accepted, and existing workbooks are never overwritten unless requested.
  GHSA-9h7m-8h6c-6jh7 (@geo-chen), #119 (@joergmichno), #115 (@starbuck100) and #128
  (@8endit).
- Streamable HTTP binds to `127.0.0.1` by default, enables DNS rebinding protection,
  supports a bearer token (`EXCEL_MCP_AUTH_TOKEN`) and refuses a public `--host` without
  one. #145 (@pzr21).
- Opened files are limited in size (`--max-file-mb`), and workbooks are saved atomically,
  so a failed save never corrupts the original file.

### Added

- `list_workbooks`, `export_workbook` and `import_workbook` for finding files and moving
  them to and from a remote server (#20, #62, #75).
- `find_cells`, `clear_range`, `set_sheet_layout` (column widths and autofit, row heights,
  frozen panes, auto filter, tab color; #67), `add_conditional_format` and
  `add_data_validation`.
- `read_range` modes for formula results or formula text (#94, #118), and paging for
  large ranges.
- Structured output with output schemas for every tool that returns data (#101).
- `--read-only` mode, `--max-file-mb` and `--log-level` options.
- Dates are read and written as ISO 8601 strings.
- Pictures in workbooks are kept when a workbook is edited (Pillow is now a dependency).
- MCP Registry metadata (`server.json`), a Dockerfile, and an MCPB bundle that runs with uv.
- CI on Linux, macOS and Windows for Python 3.11 to 3.14, with lint, type checks, tests
  and a dependency audit.

- The tool set is redesigned. Old tools map to new ones as follows:

  | 0.x tool | 1.0 tool |
  | --- | --- |
  | `create_workbook` | `create_workbook` (refuses to overwrite unless `overwrite=true`) |
  | `get_workbook_metadata` | `describe_workbook` |
  | `create_worksheet` | `create_sheet` |
  | `copy_worksheet`, `rename_worksheet`, `delete_worksheet` | `copy_sheet`, `rename_sheet`, `delete_sheet` |
  | `read_data_from_excel` | `read_range` |
  | `write_data_to_excel`, `apply_formula` | `write_range` |
  | `validate_formula_syntax` | removed; `write_range` validates formulas |
  | `format_range` | `format_range` (options move into a `style` object) |
  | `merge_cells`, `unmerge_cells` | `merge_cells` with `action` |
  | `get_merged_cells`, `get_data_validation_info`, `validate_excel_range` | `describe_sheet` |
  | `copy_range` | `copy_range` |
  | `delete_range` | `clear_range`, or `delete_rows_or_columns` to shift cells |
  | `insert_rows`, `insert_columns` | `insert_rows_or_columns` |
  | `delete_sheet_rows`, `delete_sheet_columns` | `delete_rows_or_columns` |
  | `create_table` | `create_table` |
  | `create_chart` | `create_chart` (adds `column` and `bar` as separate types) |
  | `create_pivot_table` | `create_summary_table` |

- Failures are reported as MCP tool errors (`isError: true`) with actionable messages
  instead of "Error: ..." text (#144, #157).
- Every parameter is typed and documented, which fixes clients such as Gemini CLI and
  OpenCode that rejected untyped schemas (#89, #114, #158).
- `describe_workbook` reports the used range from cells that hold values, not cells that
  only carry formatting (#96).
- `create_summary_table` writes to the sheet and cell you choose, supports an aggregation
  per value column and no longer deletes sheets (#159).
- Charts show their axes in current Excel versions, including area charts already in a
  workbook, which openpyxl used to hide on every save.
- Concurrent edits to the same workbook are applied one after another instead of
  overwriting each other.
- Invalid files, including CSV and legacy `.xls` files renamed to `.xlsx`, give a clear
  error (#35).
- Configuration uses `--host`, `--port`, `--allow-dir` or the `EXCEL_MCP_*` variables.
  `FASTMCP_HOST` and `FASTMCP_PORT` are no longer read. `EXCEL_FILES_PATH` still works and
  now applies to stdio too.
- The server logs to stderr and no longer writes `excel-mcp.log`.
- Requires Python 3.11 or newer and the MCP Python SDK 2.

### Removed

- The SSE transport, deprecated by the MCP specification. Use Streamable HTTP.
- The unused `fastmcp` and `typer` dependencies.

### Thanks

Ideas and fixes from these pull requests were reimplemented in this release: #78
(@sawyer-shi), #90 (@davideconsonni), #93 (@ktan-bsp), #107 (@xanathar), #111
(@SOVALINUX), #113 (@RinZ27), #133 (@yagna-1), #136 (@JacobBrackett), #144 and #150
(@sanjibani), #157 (@Int-0X7FFFFFFF), #163 (@zk-hypersolid), and #165 and #166
(@vishalhabib99).

## [0.1.8] and earlier

See the [GitHub releases](https://github.com/haris-musa/excel-mcp-server/releases).

[Unreleased]: https://github.com/haris-musa/excel-mcp-server/compare/v2.6.7...HEAD
[2.6.7]: https://github.com/haris-musa/excel-mcp-server/compare/v2.6.6...v2.6.7
[2.6.6]: https://github.com/haris-musa/excel-mcp-server/compare/v2.6.5...v2.6.6
[2.6.5]: https://github.com/haris-musa/excel-mcp-server/compare/v2.6.4...v2.6.5
[2.6.4]: https://github.com/haris-musa/excel-mcp-server/compare/v2.6.3...v2.6.4
[2.6.3]: https://github.com/haris-musa/excel-mcp-server/compare/v2.6.2...v2.6.3
[2.6.2]: https://github.com/haris-musa/excel-mcp-server/compare/v2.6.1...v2.6.2
[2.6.1]: https://github.com/haris-musa/excel-mcp-server/compare/v2.6.0...v2.6.1
[2.6.0]: https://github.com/haris-musa/excel-mcp-server/compare/v2.5.8...v2.6.0
[2.5.8]: https://github.com/haris-musa/excel-mcp-server/compare/v2.5.7...v2.5.8
[2.5.7]: https://github.com/haris-musa/excel-mcp-server/compare/v2.5.6...v2.5.7
[2.5.6]: https://github.com/haris-musa/excel-mcp-server/compare/v2.5.5...v2.5.6
[2.5.5]: https://github.com/haris-musa/excel-mcp-server/compare/v2.5.4...v2.5.5
[2.5.4]: https://github.com/haris-musa/excel-mcp-server/compare/v2.5.3...v2.5.4
[2.5.3]: https://github.com/haris-musa/excel-mcp-server/compare/v2.5.2...v2.5.3
[2.5.2]: https://github.com/haris-musa/excel-mcp-server/compare/v2.5.1...v2.5.2
[2.5.1]: https://github.com/haris-musa/excel-mcp-server/compare/v2.5.0...v2.5.1
[2.5.0]: https://github.com/haris-musa/excel-mcp-server/compare/v2.4.0...v2.5.0
[2.4.0]: https://github.com/haris-musa/excel-mcp-server/compare/v2.3.10...v2.4.0
[2.3.10]: https://github.com/haris-musa/excel-mcp-server/compare/v2.3.9...v2.3.10
[2.3.9]: https://github.com/haris-musa/excel-mcp-server/compare/v2.3.8...v2.3.9
[2.3.8]: https://github.com/haris-musa/excel-mcp-server/compare/v2.3.7...v2.3.8
[2.3.7]: https://github.com/haris-musa/excel-mcp-server/compare/v2.3.6...v2.3.7
[2.3.6]: https://github.com/haris-musa/excel-mcp-server/compare/v2.3.5...v2.3.6
[2.3.5]: https://github.com/haris-musa/excel-mcp-server/compare/v2.3.4...v2.3.5
[2.3.4]: https://github.com/haris-musa/excel-mcp-server/compare/v2.3.3...v2.3.4
[2.3.3]: https://github.com/haris-musa/excel-mcp-server/compare/v2.3.2...v2.3.3
[2.3.2]: https://github.com/haris-musa/excel-mcp-server/compare/v2.3.1...v2.3.2
[2.3.1]: https://github.com/haris-musa/excel-mcp-server/compare/v2.3.0...v2.3.1
[2.3.0]: https://github.com/haris-musa/excel-mcp-server/compare/v2.2.9...v2.3.0
[2.2.9]: https://github.com/haris-musa/excel-mcp-server/compare/v2.2.8...v2.2.9
[2.2.8]: https://github.com/haris-musa/excel-mcp-server/compare/v2.2.7...v2.2.8
[2.2.7]: https://github.com/haris-musa/excel-mcp-server/compare/v2.2.6...v2.2.7
[2.2.6]: https://github.com/haris-musa/excel-mcp-server/compare/v2.2.5...v2.2.6
[2.2.5]: https://github.com/haris-musa/excel-mcp-server/compare/v2.2.4...v2.2.5
[2.2.4]: https://github.com/haris-musa/excel-mcp-server/compare/v2.2.3...v2.2.4
[2.2.3]: https://github.com/haris-musa/excel-mcp-server/compare/v2.2.2...v2.2.3
[2.2.2]: https://github.com/haris-musa/excel-mcp-server/compare/v2.2.1...v2.2.2
[2.2.1]: https://github.com/haris-musa/excel-mcp-server/compare/v2.2.0...v2.2.1
[2.2.0]: https://github.com/haris-musa/excel-mcp-server/compare/v2.1.1...v2.2.0
[2.1.1]: https://github.com/haris-musa/excel-mcp-server/compare/v2.1.0...v2.1.1
[2.1.0]: https://github.com/haris-musa/excel-mcp-server/compare/v2.0.0...v2.1.0
[2.0.0]: https://github.com/haris-musa/excel-mcp-server/compare/v1.1.2...v2.0.0
[1.1.2]: https://github.com/haris-musa/excel-mcp-server/compare/v1.1.1...v1.1.2
[1.1.1]: https://github.com/haris-musa/excel-mcp-server/compare/v1.1.0...v1.1.1
[1.1.0]: https://github.com/haris-musa/excel-mcp-server/compare/v1.0.0...v1.1.0
[1.0.0]: https://github.com/haris-musa/excel-mcp-server/compare/v0.1.8...v1.0.0
[0.1.8]: https://github.com/haris-musa/excel-mcp-server/releases/tag/v0.1.8
