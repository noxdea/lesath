<h1 align="center">Lesath</h1>

<p align="center">
  <strong>Strict XLSX and ODS spreadsheet interchange for Ruby</strong>
</p>

<p align="center">
  <a href="https://rubygems.org/gems/lesath"><img src="https://img.shields.io/gem/v/lesath.svg" alt="Gem version"></a>
  <a href="https://rubygems.org/gems/lesath"><img src="https://img.shields.io/gem/dt/lesath.svg" alt="Gem downloads"></a>
  <a href="https://github.com/noxdea/lesath/actions/workflows/main.yml"><img src="https://github.com/noxdea/lesath/actions/workflows/main.yml/badge.svg?branch=main" alt="CI"></a>
  <a href="lesath.gemspec"><img src="https://img.shields.io/badge/CRuby-%3E%3D%203.2-cc342d.svg" alt="CRuby 3.2 or newer"></a>
  <a href="LICENSE.txt"><img src="https://img.shields.io/badge/license-MIT-blue.svg" alt="MIT license"></a>
</p>

<p align="center">
  <a href="https://noxdea.github.io/lesath/">Website</a> ·
  <a href="https://noxdea.github.io/lesath/docs/">User Guide</a> ·
  <a href="#features">Features</a> ·
  <a href="#installation">Installation</a> ·
  <a href="#quick-start">Quick start</a>
</p>

---

Lesath reads and writes a documented subset of `.xlsx` and `.ods` workbooks.
It preserves supported cell content and rejects unsupported features instead
of silently dropping them. It is a library for spreadsheet interchange, not a
spreadsheet UI or calculation engine. The name comes from Lesath (υ Scorpii),
from Arabic *lasʿa*, “sting.”

## Features

- Read and write XLSX and ODS with multiple ordered sheets and sparse cells.
- Store strings, finite numbers, booleans, and same-format formula text with a
  cached scalar value.
- Open, edit, and save workbooks that Excel wrote: styles, column widths, merged
  cells, frozen panes, conditional formats, rich text, defined names, charts, images, comments, and
  tables stay as they were.
- Write and read dates, and set the number format of a cell, such as `0.0%`, and the width of a column in XLSX files.
- Keep leading, trailing, and repeated spaces, tabs, and line breaks in strings.
- Convert supported scalar workbooks between XLSX and ODS without translating formulas.
- Reject unsupported package parts, XML content, and spreadsheet features on
  import; refuse to overwrite an existing file on export.

## Installation

Requires CRuby 3.2 or newer:

```sh
gem install lesath
```

Or add Lesath to your application's Gemfile and run `bundle install`:

```ruby
gem "lesath"
```

## Quick start

```ruby
require "lesath"

book = Lesath::Workbook.new
book.add_sheet("Sales")
book.set("Sales", 1, 1, "Item")
book.set("Sales", 2, 1, "Tea")
book.set("Sales", 2, 2, 12.5)

Lesath.write(book, "sales.xlsx")
copy = Lesath.read("sales.xlsx")
copy.cell("Sales", 2, 2).value # => 12.5
```

Cell coordinates are one-based. `Lesath.read` and `Lesath.write` infer the
format from `.xlsx` or `.ods`; use `format: :xlsx` or `format: :ods` to select it
explicitly. `Lesath.write` raises an error if the target already exists.
Continue with the [User Guide](https://noxdea.github.io/lesath/docs/) for
reading, editing, iterating over cells, and writing another format.

## Supported subset and limits

Lesath supports up to 200 sheets, 100,000 populated cells, 1,048,576 rows,
16,384 columns, 15-digit integers, 32,767 UTF-16 units per string, and 31
characters per sheet name. ODS supports unstyled scalar cells and repeated *blank* rows and
cells. Both formats retain sheet order and names.

Formula text and its cached value are stored, but never evaluated. XLSX
formulas begin with `=`, ODS formulas with `of:=`. A formula that no
program has calculated yet has the value `nil` in XLSX and is rejected in ODS. Lesath rejects formula export to the other format: it does not
translate formula languages. An array formula from an XLSX file keeps the range
that it fills until its formula changes, but Lesath cannot create one. Callers must update cached values after formula
inputs change. Without formulas, supported cells can be written to either format.

XLSX formatting is written back unchanged, not interpreted, except for number
formats. Only number formats and column widths can be created, and none of it can be written to ODS. Charts, images,
comments, and tables are kept as they are, and a file whose table has another
header than before is not written. Pivot tables, chart sheets, form controls, macros, external workbooks, and
other unsupported package parts are rejected on import with
`Lesath::UnsupportedFeature`, and so is any formatting in an ODS file. ODS strings with carriage returns are also
rejected on export, because ODS has no markup for them. Invalid ZIP packages,
corrupt parts, size limits, malformed XML, and XML DTDs raise
`Lesath::InvalidPackage`. Generated
files are checked against the same ZIP limits before creating the target
path. An Excel file either opens with all of its content or raises an error.

`Rukbat::Workbook` is not directly accepted: its formatting and formula
semantics need an explicit adapter and loss policy. Until then, CSV remains
the broader interchange path. See [ADR 001](docs/adr/001-lossless-subset.md)
for the exact boundary and source standards.

## Documentation

- [User Guide](https://noxdea.github.io/lesath/docs/)
- [Workbook API](https://noxdea.github.io/lesath/docs/usage.html)
- [Formulas and cached values](https://noxdea.github.io/lesath/docs/formulas.html)
- [Compatibility, limits, and errors](https://noxdea.github.io/lesath/docs/compatibility.html)
- [Development](https://noxdea.github.io/lesath/docs/development.html)
- [Changelog](CHANGELOG.md)

## Development

```sh
bundle install
bundle exec rake spec
gem build --strict lesath.gemspec
```

The website and User Guide use GitHub Pages' built-in Jekyll support. See the
[development guide](https://noxdea.github.io/lesath/docs/development.html)
for documentation sources, local previews, and publishing.

## License

Lesath is released under the [MIT License](LICENSE.txt).
