---
layout: guide
title: Formulas and cached values
description: Preserve formula text and its cached result within the same spreadsheet format.
---

Lesath stores formulas and cached scalar values. It does not evaluate a
formula, verify its result, or translate formula languages. Your application
must supply and maintain the cached value.

**On this page**

* Contents
{:toc}

## XLSX formulas

XLSX formula text starts with `=`. Pass the cached result as the ordinary
cell value:

```ruby
require "lesath"

book = Lesath::Workbook.new.add_sheet("Sales")
book.set("Sales", 1, 1, 12.5)
book.set("Sales", 2, 1, 8.0)
book.set("Sales", 3, 1, 20.5, formula: "=SUM(A1:A2)")

Lesath.write(book, "formula.xlsx")
restored = Lesath.read("formula.xlsx")
cell = restored.cell("Sales", 3, 1)
cell.formula # => "=SUM(A1:A2)"
cell.value   # => 20.5
```

Cached results can be supported strings, finite numbers, booleans, or a
`Lesath::CellError` such as `Lesath::CellError.new("#DIV/0!")`. The value is
`nil` for a formula that no program has calculated yet, as in files from
openpyxl. Excel calculates it when it opens the file. Excel stores a formula that was filled down once and
shares it; Lesath gives each cell its own text.

XLSX files store functions that came after Excel 2007 with a prefix, such as
`_xlfn.XLOOKUP`, and mark the names that `LET` and `LAMBDA` define. Lesath adds
these marks when it writes and removes them when it reads, so you see
`=LET(x,A1,x*2)` as in Excel. It leaves a formula as the file holds it when
writing would not give the same text again.

An array formula from a file, such as a `=SORT(A1:A9)` that spills, keeps the
range that it fills until you change the formula. The other cells of the range
hold plain values.

A new formula is written as one that gives a single value. For a formula that
fills several cells, or that calculates with whole ranges, pass the number of
rows and columns of its results as `array:`, and set the values of the other cells:

```ruby
book.set("Sales", 1, 3, 8.0, formula: "=SORT(A1:A2)", array: [2, 1])
book.set("Sales", 2, 3, 12.5)
book.array_size("Sales", 1, 3) # => [2, 1]
```

`array_size` returns `nil` for cells without an array formula. Lesath does not
check whether the ranges of two array formulas overlap.

## Defined names

`defined_names` returns the names of an XLSX workbook with their formulas, and
`define_name` adds, replaces, or, with `nil`, removes one:

```ruby
book.define_name("Prices", "=Sales!$A$1:$A$2")
book.defined_names # => {"Prices" => "=Sales!$A$1:$A$2"}
book.define_name("Prices", nil)
```

Pass a sheet for the names that belong to it: `defined_names("Sales")` and
`define_name(name, formula, sheet: "Sales")`. Excel keeps the print area of a sheet
as `_xlnm.Print_Area`.

## ODS formulas

ODS uses OpenFormula syntax with the prefix `of:=` and its own reference
notation:

```ruby
book = Lesath::Workbook.new.add_sheet("Sales")
book.set("Sales", 1, 1, 12.5)
book.set("Sales", 2, 1, 8.0)
book.set("Sales", 3, 1, 20.5, formula: "of:=SUM([.A1:.A2])")

Lesath.write(book, "formula.ods")
restored = Lesath.read("formula.ods")
cell = restored.cell("Sales", 3, 1)
cell.formula # => "of:=SUM([.A1:.A2])"
cell.value   # => 20.5
```

ODS formula import and export require a cached value. String results follow
the same [whitespace rules](compatibility.html#string-whitespace) as other
strings.

## Update cached results

Changing an input does not update dependent cells. Update both formula text
and its cached result explicitly:

```ruby
book = Lesath.read("formula.xlsx")
book.set("Sales", 1, 1, 15.0)
book.set("Sales", 3, 1, 23.0, formula: "=SUM(A1:A2)")
Lesath.write(book, "formula-updated.xlsx")
```

If you only change A1, A3 still holds the old cached result. Lesath does not
track dependencies or recalculate the workbook. Formula text is preserved
within the supported syntax; this is not a promise that its cache is current.

## Conversion between formats

An imported workbook containing formulas cannot be exported to the other
format. This raises `Lesath::UnsupportedFeature` because XLSX and ODS use
different formula languages:

```ruby
book = Lesath.read("formula.xlsx")
Lesath.write(book, "formula.ods") # raises Lesath::UnsupportedFeature
```

For a new workbook, formula prefixes must match the export format. Explicitly
selecting a different `format:` does not convert those prefixes or references.

If your application needs only cached values, remove formulas explicitly
before converting. This discards formula text and keeps the current caches:

```ruby
book = Lesath.read("formula.xlsx")
book.sheet_names.each do |sheet|
  book.each_cell(sheet) do |row, column, cell|
    book.set(sheet, row, column, cell.value) if cell.formula
  end
end
Lesath.write(book, "values-only.ods")
```

Do this only when cached values meet your application's needs. They may be
stale, and all values must still satisfy the destination's
[compatibility rules](compatibility.html).
