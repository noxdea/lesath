# Changelog

## [0.1.3] - 2026-12-28

### Added

- `Workbook#set` accepts `array:`, the number of rows and columns that the results
  of a formula fill, and `Workbook#array_size` returns it. New formulas such as
  `=SORT(...)` spill in Excel instead of giving a single value.
- `Workbook#defined_names` and `Workbook#define_name` read and change the names that
  a workbook or a sheet defines.

## [0.1.2] - 2026-12-28

### Added

- `Workbook#set` accepts `Date`, `Time`, and `DateTime` values, and a number format
  through `format:`. New and existing XLSX files are written with them.
- `Workbook#date` returns the date or time of a cell with a date format.
- `Workbook#set_column_width` sets the width of a column in XLSX files.
- RBS signatures of the public API.
- XLSX files with array formulas, such as a `=SORT(...)` that fills several
  cells, can be opened, edited, and saved. They were rejected.
- XLSX files with formulas that have no calculated value, as openpyxl writes
  them, can be opened. The value of such a cell is `nil`.
- XLSX files with charts, images, shapes, comments, or tables can be opened and
  saved, and these parts stay as they were. They were rejected.
- XLSX files are read in about a third less time, and ODS files in 10 to 30% less.

### Fixed

- Formulas with functions such as `XLOOKUP`, `IFS`, and `NORM.DIST` are written
  to XLSX files with the `_xlfn.` prefix that Excel needs. They were `#NAME?`.
- `A1#` and `@A1:A9` in formulas are written to XLSX files as the functions
  that Excel stores for them.
- `LET`, `LAMBDA`, `MAP`, and similar functions are written with the prefixes
  that Excel needs on them and their parameters. They were `#NAME?`.
- Optional parameters of `LAMBDA`, as in `LAMBDA(x,[y],x+y)`, are written the way
  Excel stores them.
- Formulas are read as Excel shows them, such as `=XLOOKUP(...)` and not
  `=_xlfn.XLOOKUP(...)`, when writing them gives the same stored text.

## [0.1.1] - 2026-12-24

### Added

- XLSX files that Excel saved can be read, edited, and written with their
  formatting: styles, themes, column widths, row heights, merged cells, frozen
  panes, filters, conditional formats, data validation, page setup, hyperlinks,
  defined names, hidden sheets, rich text, and document properties.
- Shared strings, shared formulas, and error results (`Lesath::CellError`) in
  XLSX files.
- `Workbook#number_format` and `Workbook#date1904?`, to tell dates from numbers.
- ODS strings with leading, trailing, or repeated spaces, tabs, and line breaks,
  through `text:s`, `text:tab`, and `text:line-break`.

### Changed

- Reading and writing large sheets is several times faster, and writing XLSX
  no longer slows down quadratically with the number of rows.

### Fixed

- XLSX strings keep carriage returns, and `_xHHHH_` sequences are escaped on
  export and decoded on import, as Excel does.
- Cells and formulas in packages that use other namespace prefixes are read
  instead of being dropped or reported as missing.
- XLSX numbers such as `5.` are read on Ruby 3.2 and 3.3 instead of raising
  `ArgumentError`.
- Parts whose bytes do not match their ZIP checksum are rejected.
- Directory entries and empty parts raise `Lesath::InvalidPackage`.
- Undefined entities, characters that XML forbids, and missing content types
  raise a `Lesath::Error` subclass.
- Tabs and line breaks in sheet names and ODS formulas are written as character
  references, so that other applications do not read them as spaces.
- Written files get the permissions of a normally created file instead of being
  readable only by their owner, and can be written to volumes without hard links.

## [0.1.0] - 2026-09-24

- Initial release.
