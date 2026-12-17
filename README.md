# openpyxl-toolkit

[![PyPI](https://img.shields.io/pypi/v/openpyxl-toolkit?style=flat-square&color=1d3557)](https://pypi.org/project/openpyxl-toolkit/)
[![Python versions](https://img.shields.io/pypi/pyversions/openpyxl-toolkit?style=flat-square&color=1d3557)](https://pypi.org/project/openpyxl-toolkit/)
[![CI](https://img.shields.io/github/actions/workflow/status/emily-chan2/openpyxl-toolkit/ci.yml?branch=main&style=flat-square&label=ci&color=1d3557)](https://github.com/emily-chan2/openpyxl-toolkit/actions/workflows/ci.yml)
[![License](https://img.shields.io/badge/license-MIT-1d3557?style=flat-square)](https://github.com/emily-chan2/openpyxl-toolkit/blob/main/LICENSE)

openpyxl formatting without the boilerplate.

## Purpose

It is our opinion that formatting and styling worksheets with openpyxl is clunky
and non-intuitive. We wanted to build something to make the process less painful
and the end result more readable.

For example, openpyxl stores a cell's style as an immutable object. This means
changing one attribute results in building an entirely new `Font` object and
assigning it, which drops the size, the color, and anything else that was set:

```python
>>> from copy import copy
>>> from openpyxl import Workbook
>>> from openpyxl.styles import Font

>>> wb = Workbook()
>>> ws = wb.active
>>> ws["A1"] = "My cell text"

>>> ws["A1"].font = Font(size=14, color="FF1D3557") # openpyxl takes ARGB
>>> ws["A1"].font = Font(bold=True) # the size and the color are now gone
```

If you try `ws["A1"].font.bold = True`, you get `Style objects are immutable and
cannot be changed. Reassign the style with a copy`. So if you wanted to modify
just one part of a font, you would have to make a copy, modify it, and assign
it:

```python
>>> font = copy(ws["A1"].font)
>>> font.bold = True
>>> ws["A1"].font = font
```

This toolkit allows you to change attributes one by one without having to copy
previously set attributes.

```python
>>> from openpyxl_toolkit import WorksheetToolkit

>>> toolkit = WorksheetToolkit(ws)
>>> toolkit.set_font(cells="A1", size=14, color="#1d3557")
>>> toolkit.set_font(cells="A1", bold=True) # size and color are not discarded
```

## Install

```bash
pip install openpyxl-toolkit
```

Python 3.10 or newer, and openpyxl 3.1 or newer.

## Methods

### Cell formatting

| Method | What it sets |
| --- | --- |
| `set_alignment` | horizontal, vertical, text_rotation, wrap_text, shrink_to_fit, indent, reading_order |
| `set_border` | style and color, on any of six sides |
| `set_outside_border` | one border around the edge of a block, leaving the inside alone |
| `set_fill` | fill_type, start_color, end_color |
| `set_font` | name, size, bold, italic, underline, strike, color |
| `set_number_format` | how a value is displayed: currency, percent, dates, decimal places |

### Row and column formatting

| Method | What it sets |
| --- | --- |
| `set_column_width` / `set_row_height` | an explicit size; 0 hides the column or row |
| `set_column_best_fit` | a column width that fits the widest cell |
| `set_row_best_fit` | a row height that fits the tallest cell |
| `merge_cells` / `unmerge_cells` | a merged range |

`set_row_best_fit` reads column widths rather than setting them: a wrapped cell
takes as many lines as its column is narrow. Run it last, after the widths are
settled.

```python
>>> toolkit.set_column_best_fit(columns=[1], max_width=40)
>>> toolkit.set_alignment(cells="A1:A20", wrap_text=True)
>>> toolkit.set_row_best_fit(padding=2)
```

### Sheet-level controls

| Method | What it sets |
| --- | --- |
| `freeze_panes` | rows above and columns left of a cell stay visible |
| `set_autofilter` | Excel's filter controls on a range |
| `set_gridline_visibility` | whether the grid between cells is drawn on screen |
| `set_sheet_visibility` | whether the sheet is shown, hidden, or hidden from the unhide list too |
| `set_tab_color` | the color of the sheet's tab |
| `set_zoom_scale` | the zoom level when the reader opens the file: 10 to 400 |

```python
>>> toolkit.set_tab_color("#1d3557")
>>> toolkit.set_gridline_visibility(visible=False)
>>> toolkit.set_autofilter(cells="A1:C3")
>>> toolkit.set_sheet_visibility(state="hidden")
```

Each method returns the toolkit, so calls can chain. Most parameters are
keyword-only.

Anything not named is left as is. `None` is not the same as leaving out an
argument: `set_font(color=None)` clears the color, while omitting `color`
keeps whatever was there.

## Copying a sheet between workbooks

openpyxl will not do this. `Workbook.copy_worksheet` works inside one workbook,
and the `WorksheetCopy` behind it raises rather than cross a workbook boundary.

The reason is the one this package exists for. A cell does not store its own
styling: `cell._style` is a row of index numbers into the workbook's own tables
of fonts, fills and borders, so the same numbers name something else in another
workbook. Either there are fewer entries and reading the style raises
`IndexError`, or there are enough and the cell is quietly dressed in a different
one. A cell set to 20pt bold red comes out 8pt Courier New, and nothing reports
it.

`copy_sheet` rebuilds each style in the destination workbook instead.

```python
>>> from openpyxl_toolkit import copy_sheet

>>> client = Workbook()
>>> client.active.title = "FX rates"
>>> report = Workbook()
>>> rates = copy_sheet(client["FX rates"], into=report, title="Rates")
```

Values, number formats, fonts, fills, borders, alignment, row heights, column
widths, merged ranges and the sheet's own view settings come across together.

| Argument | What it sets |
| --- | --- |
| `into` | the workbook to copy into |
| `sheet` | which sheet to take, when a filename was given in place of a worksheet |
| `title` / `index` | the new sheet's name, and where it sits among the others |
| `formulas` | `'keep'` copies the formula text, `'values'` the number Excel last calculated |
| `unsupported` | `'raise'` refuses what cannot be reproduced, `'skip'` leaves it behind |

Either the whole sheet is reproduced or nothing is written. Conditional
formatting, data validation, tables, charts, images, pivot tables, comments,
hyperlinks, an autofilter, sheet protection, a print area and print titles all
raise before the destination workbook is touched, rather than being dropped
without a word.

So does a formula naming anything outside its own sheet, and that one is the
reason the default refuses rather than warns. `=SUM(Lookup!A1:A3)` copied into a
workbook with its own `Lookup` reads that sheet's numbers; `=A1*TaxRate` copied
into a workbook with its own `TaxRate` is the same failure under the spelling
people more often type. Either way the file opens with no complaint and the
wrong numbers. `unsupported='skip'` drops the rest but copies such a formula as
it stands, there being no way to leave the reference out and keep the cell.

A filename in place of the worksheet is opened here rather than by the caller,
which is what lets `formulas='values'` be checked. openpyxl writes an empty cache
for every formula it saves, so a file a script last wrote has no numbers to copy;
given the filename that is caught, given a worksheet there is no way back to the
file to catch it.

```python
copy_sheet("from-client.xlsx", into=report, sheet="FX rates")
copy_sheet("model.xlsx", into=report, formulas="values")
```

Theme and palette colors are left as the slot numbers they are, so a copied sheet
takes the destination workbook's theme rather than the one it came from. Copying
the source theme over would repaint the destination's own cells, since openpyxl's
default font names a theme slot too.

A link from a cell to a named style, such as the Percent and Comma that Excel's
ribbon applies, is not rebuilt. The cell arrives looking the same and stops
following later edits to that style.

## Cell selection

On every method that formats cells, there are 2 methods of selecting which cells
the action should be applied to:
1) `cells`
2) `rows` and `columns`

```python
>>> toolkit.set_fill(cells="A1:C3", fill_type="solid", start_color="#f4f6f8")
>>> toolkit.set_fill(cells="A:C", fill_type="solid", start_color="#f4f6f8")
>>> toolkit.set_fill(rows=[1, 2], columns=[1, 2], intersections_only=True,
...                  fill_type="solid", start_color="#ffff00")
```

`cells` takes a block (`"A1:C3"`), whole columns (`"B:D"`), whole rows (`"2:5"`)
or one cell (`"C3"`). Case does not matter, a reversed range such as `"C3:A1"`
is normalized, and an unbounded side is filled in from the used range, so
`"B:B"` means column B as far as the sheet goes (rather than all 1,048,576
rows).

`rows` and `columns` take lists. Leaving `rows` out (i.e., leaving it at the
default of `None`) means every row is included. Leaving `columns` out means
every column is included. An empty list for either means no cells will be
selected.

Given both rows and columns, what they mean depends on `intersections_only`:

| | Cells formatted |
| --- | --- |
| `intersections_only=True` (default) | where the rows and the columns cross — a block |
| `intersections_only=False` | every cell in those rows **and** every cell in those columns — a cross |

Giving both `cells` and `rows`/`columns` raises.

### Column letters and numbers

Because column letters can be hard to work with, we have provided a pair of
functions for conversion. openpyxl has its own versions in `openpyxl.utils`, but
under names that are more difficult to remember.

```python
>>> from openpyxl_toolkit import column_letter, column_index

>>> column_letter(3)    # 'C'
>>> column_index("C")   # 3
>>> toolkit.set_column_width(width=18, columns=[column_index("D")])
```

## Type hints

The package ships `py.typed`. Alignment names, border styles, fill patterns and
underline styles are `Literal` types, so an editor completes them and a checker
catches a typo before the code runs:

```
error: Argument "horizontal" to "set_alignment" has incompatible type "Literal['centre']"
```

openpyxl rejects the same typo, but only once the call runs; the `Literal` types
move it into the editor. Elsewhere the annotations really are stricter than
openpyxl is at runtime, which matters more than it sounds: openpyxl accepts
`bold="no"` and stores `True`, and `name=42` and stores `"42"`.

## License

MIT.
