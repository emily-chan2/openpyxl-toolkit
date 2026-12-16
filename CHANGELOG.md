# Changelog

All notable changes to this project are documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

### Added

- `copy_sheet`, which copies a worksheet into another workbook. openpyxl refuses to:
  `Workbook.copy_worksheet` is documented as working inside one workbook, and the
  `WorksheetCopy` behind it raises on two sheets from different ones. The reason is
  this package's own subject. A cell does not store its styling; `cell._style` is a
  row of index numbers into the workbook's tables of fonts, fills, borders and number
  formats, and the same numbers name something else in another workbook. Copying them
  either raises `IndexError` or, when the destination's tables are long enough,
  resolves to a different style and says nothing: a cell set to 20pt bold red,
  measured into a workbook with three fonts of its own, came out 8pt Courier New.
- Each style is read as its resolved objects and assigned to the new cell, which is
  what registers it in the destination's own tables. A cache keyed on the source
  cell's index row rebuilds each distinct style once rather than once per cell: on a
  sheet of 20,000 cells that is 0.02 seconds against 1.63.
- Row heights, column widths, merged ranges, and the sheet's own view settings --
  frozen panes, gridlines, zoom, tab color, hidden state -- come with the cells. A
  column entry's `min` and `max` are copied with its width, without which an entry
  written over F to I is read back as F alone and the other three revert.
- A style set on a whole row or column is a second index into the same tables and
  fails the same way, so those are rebuilt through the same path as a cell's.
- Either the whole sheet is reproduced or nothing is written. Conditional formatting,
  data validation, tables, charts, images, pivot tables, comments, hyperlinks, data
  table formulas, an autofilter, sheet protection, a print area and print titles all
  raise before the destination workbook is touched, naming what was found, rather
  than being left behind without a word. `unsupported='skip'` takes the cells and
  their formatting and leaves the rest.
- `formulas='keep'` copies the formula text and `formulas='values'` the number Excel
  last calculated for it. 'keep' refuses a formula naming anything outside its own
  sheet: copied as it stands it means whatever the destination has under that name,
  and the file opens cleanly with the wrong numbers. That covers another sheet, a
  defined name, a table and another workbook -- a defined name is workbook-scoped
  exactly as a sheet name is, and `=A1*TaxRate` is the spelling people more often
  type. The scan reads the formula's tokens rather than searching its text, so
  `=IF(A1>0,"Yes!","No")` names nothing and `=SUM(A:A)` names nothing, and it reads an
  array formula through its text, the value of one being an object rather than a
  string. A data table formula has no text to read and is refused outright.
  `unsupported='skip'` copies such a formula as it stands, there being no way to
  leave the reference out of a cell and keep the cell.
- 'values' needs a file Excel saved. openpyxl writes an empty cache for every formula
  it writes, so a file last saved by a script has no numbers to copy and every formula
  cell would arrive blank. Given a filename the file is opened both ways and the two
  compared, which catches it; given a worksheet there is no way back to the file, as
  `Workbook.path` names a part inside the archive rather than a path on disk. A file
  where only some formulas have a result is taken as it stands, since a formula that
  came out blank left a blank result rather than none, which `=IF(A1>100,A1,"")` does
  on every row where the test fails.
- The source is read and not written. The style objects are copied rather than shared,
  and the cache hands out a copy of each style row: cells sharing one row are every
  one of them restyled when any one is changed later.
- A title the destination already uses raises, rather than being suffixed in silence
  the way `create_sheet` does, as anything naming it would then mean the older sheet.
  Compared case-blind, because that is how `create_sheet` de-duplicates and how Excel
  reads two names: a title differing only in case would otherwise pass the guard and
  be renamed anyway. A title past Excel's 31 characters raises too, where openpyxl
  warns and keeps the whole of it and the workbook then fails to open.
- The source is left as it was found in every direction checked: the style objects are
  copied, the tab color is copied, and a value that is an object rather than plain data
  -- an array formula, rich text -- is copied, so that an edit to the copy cannot reach
  back into the workbook it came from.
- A row or column sized past the edge of Excel's grid raises alongside a cell past it.
  openpyxl bounds neither: `row_dimensions[1048577]` is accepted and written out, while
  `cell(row=1048577)` raises, so the two edges behave differently without this.
- Theme and palette colors are left as the slot numbers they are, so a copied sheet
  takes the destination's theme. Carried over, the source theme would repaint the
  destination's own cells, since openpyxl's default font names a theme slot too.

## [0.6.0] - 2026-10-29

### Added

- `set_row_best_fit`, the counterpart of `set_column_best_fit`: each row is raised to
  fit the tallest cell in it. A wrapped cell is broken against the width its column
  already has, at a space where there is one and inside the word where there is not,
  and a line break in the value starts a line of its own. An unwrapped cell is the one
  line Excel draws it on, line breaks included. Either way the height of a line comes
  from the cell's own font size, so a 16 point title asks for a taller row than the 11
  point cells under it.
- Column widths are read rather than set, so the two are ordered: `set_row_best_fit`
  goes after the widths are settled. It takes `rows`, `padding`, `ignore_columns`,
  `ignore_formulas`, `ignore_merged`, `min_height` and `max_height`, mirroring
  `set_column_best_fit` argument for argument, and bounds the result at Excel's own
  maximum of 409 points.
- A cell merged down more than one row is left unmeasured by default. The height it
  needs is shared by every row it covers and belongs to no one of them, so growing any
  single row for it is a guess; `ignore_merged=False` puts the whole of it on the row
  holding the value. A merge running across columns within one row is measured either
  way, and wraps at the width of the whole merge rather than of the column the value
  sits in.
- A row is as tall as the lines it holds, and the cell adds nothing of its own: four
  lines come to exactly twice two. How tall a line is was measured from Excel's own
  best fit at two sizes, 16.0 points at 11 point and 26.0 at 20, and interpolated
  between and beyond them. A line is not proportional to its size -- most of it is, and
  the rest is fixed and does not shrink with the type -- so one measurement cannot give
  both parts, and 11 point scaled up overshoots 20 point by three points.
- Deriving any of this from Excel's default row height is the trap. That default, 15.0
  at 11 point, is a row holding ONE line, and one line is the single case that says
  nothing about what each further line costs. Scaling it gives 13.5 a line, which leaves
  a five line cell eleven points short of what Excel draws, and short clips. The
  character tables hold advance widths and nothing vertical, so there is no per-face
  line height to read and one set of measurements stands in for every face.
- A wrapped cell has the full width of its column to wrap into. The five pixels of
  padding in the column width formula are not room taken away from the text:
  deducting them breaks a line a word early, and a cell whose text only just fits
  comes out a line taller than Excel draws it.
- A column nobody has sized is measured at Excel's default width of 8.43 rather than at
  the 13.0 openpyxl reports for it. That 13.0 is openpyxl's own placeholder: the column
  carries no width in the file, which is why nothing is written for it, and a wrapped
  cell sized against it would be given room no reader has.

## [0.5.0] - 2026-10-01

### Changed

- **Breaking:** an empty `rows=[]` or `columns=[]` now selects no cells. It used to mean
  every row or column in use, the same as `None`, because the two were collapsed into
  one value before the test that distinguished them. The two arrive from different
  places: `None` is an axis the caller is not filtering on, and is usually a default
  nobody typed, while an empty list is almost always a computed selection that found
  nothing. Reading the second as the first means a filter that matched nothing formats
  the whole sheet, which is the worst way to be wrong, and it is silent. Eight methods
  shared it, every one that takes `rows=` or `columns=` through `iter_cells`;
  `set_column_width` and `set_column_best_fit` already had it right.
- Under the cross reading, `intersections_only=False`, an axis given an empty list now
  contributes nothing to the union while the other axis still contributes everything it
  names. An axis left as `None` still forces the block reading, since every row crossed
  with the named columns is the whole sheet.
- A color that is not a hex color is turned down by the name of the argument it was
  passed to: `start_color must be a hex color such as '#f4d2d3', got 'red'.` openpyxl's
  own refusal is `Colors must be aRGB hex values`, which names neither the argument nor
  the value, and which describes the eight-digit form it stores rather than the
  six-digit one nearly everyone writes. A value made only of hex digits is told how many
  there should be, which is what the CSS three-digit shorthand needs to hear.
- Colors are checked once, before any cell is touched, rather than on the first cell the
  range happens to reach. A color that is not one is a fault in the call, not in a cell,
  so it is now reported whether or not the range picks any cells out.
- Surrounding whitespace on a color is ignored, as case already was.

### Fixed

- `set_fill(fill_type='solid', start_color='')` reported that the cell had no fill color
  and would be painted black. An empty string reads as an absent color, so the check for
  a missing one answered first and named the wrong problem. It is now turned down as the
  non-color it is.

## [0.4.0] - 2026-09-24

### Added

- Four sheet-level methods (the part of a worksheet that is not a cell):
  `set_tab_color`, `set_gridline_visibility`, `set_autofilter` and
  `set_sheet_visibility`.
- `set_tab_color` takes a hex color through the same normalizer as every other color in
  the package, so it is stored fully opaque. Assigning a six digit hex to openpyxl
  directly stores it with an alpha of 00, which is transparent. `None` clears the color.
- `set_autofilter` puts Excel's filter controls on a range, named as `cells` or as the
  four coordinates, the way `merge_cells` takes a range. `cells=None` removes them.
  Naming a range is required, and it can be a block, `'A1:C10'`, or whole columns,
  `'A:C'`. Whole columns are the sturdier choice while rows are still being written:
  Excel works out the extent on opening, so the filter covers the data however much of
  it there turns out to be. Whole rows, `'1:5'`, are not a form Excel has, and say so
  rather than surfacing openpyxl's raw pattern. A range outside Excel's grid is rejected.
- `set_sheet_visibility` takes `'visible'`, `'hidden'` or `'very_hidden'`. The last is
  Excel's `veryHidden` and it omits the sheet under right-click->Unhide.
  The sheet is hidden Excel's interface and nothing else; the sheet stays in the file in
  plain text and anything that opens the workbook still reads it.

### Changed

- **Breaking:** `column_letter` and `column_index` have no upper limit. Excel's limit is
  now checked where cells are created.
- Both are now their own base-26 conversion rather than a wrapper around openpyxl's,
  which was the only way past its own `ZZZ` ceiling. Checked against openpyxl across all
  18,278 values it supports, in both directions, with no disagreement.
- **Breaking:** `merge_cells` and `unmerge_cells` reject a range outside Excel's grid.
  They were the two methods that did not, and the failure was silent rather than late: a
  merge with `end_column=17000` produced `A1:YCV1` and saved without complaint, a file
  claiming a merge over columns that do not exist. Rows happened to be caught, but by
  openpyxl, as `Max value is 1048576`, naming neither the argument nor the method.
- **Breaking:** `freeze_panes` rejects anything that is not a one cell reference. An
  empty string used to be accepted and was worse than useless: openpyxl cleared the pane
  and left three split selections behind, where a sheet that was never frozen has one, and
  those are what make some versions of Excel offer to repair the file. `'A1'` had the
  same fault and is a reference someone would reasonably write, since it names a
  scrolling area starting at the corner. Both now go through the same unfreezing code as
  `None`, and the three produce byte-identical files.
- **Breaking:** `freeze_panes` has no default. Unfreezing is spelled `freeze_panes(None)`
  rather than `freeze_panes()`.
- **Breaking:** `set_zoom_scale` has no default. A sheet is already at some zoom, so
  omitting the value has nothing to mean.
- `freeze_panes` accepts a lower case reference and stores it upper case, as the range
  arguments already did, and rejects a cell outside Excel's grid rather than writing it.
  A bad reference now names itself instead of surfacing openpyxl's `invalid literal for
  int() with base 10`.

## [0.3.0] - 2026-09-24

### Changed

- **Breaking:** `set_column_best_fit` skips a cell whose text does not determine the
  width of the column holding it. Two kinds were being measured and should not have
  been. A wrapped cell was sized to its unwrapped line, which guaranteed it never
  wrapped: a 105 character note took a column 89 units wide. And a cell merged across
  columns was sized as if its text sat in the top-left cell alone, so a banner merged
  over seven columns widened the first one to hold all of it. Both are now left out,
  and `ignore_wrapped=False` and `ignore_merged=False` put either back. A merge that
  stays within one column is measured as before, its text being in that column.
- A column whose every cell was skipped keeps the width it had, rather than being cut
  to the padding. Skipped is not the same as empty, and the existing rule for an empty
  column now covers both.
- `ignore_rows` is no longer the answer to a merged banner, which was the reason the
  README gave for it. The argument is unchanged and still takes a row out for any
  reason of your own; it simply is not needed for this one. The example that used it
  for exactly that no longer does, and produces identical widths without it.
- `set_zoom_scale` takes its value positionally again, so `set_zoom_scale(85)` works
  alongside `set_zoom_scale(zoom_scale=85)`. 0.1.0 made it keyword-only for uniformity
  with the setters, but the name already says what the number is. Nothing breaks:
  allowing a positional only widens what is accepted. `freeze_panes` was always
  positional for the same reason, and the two are now consistent with each other.

### Removed

- **Breaking:** `set_column_best_fit` no longer takes a `measure` argument. It was a
  hook for supplying your own text measurement, meant for a font with no built-in
  table, and it did not earn its place. The callable was invoked for every cell rather
  than only the unmeasured ones, so overriding one face meant handling all sixteen, and
  the built-in measurement it would have delegated to was private, so there was no way
  to hand the rest back. A face with no table has three better answers: open an issue to
  have it added, set that column with `set_column_width`, or bound the result with
  `min_width` and `max_width`.
- The trade that removal makes: a licensed or in-house face that cannot be contributed
  upstream loses its one exact option, and falls back to setting widths directly. That
  is judged the right trade at sixteen faces and rising, but it is a trade rather than a
  free removal. Measurement itself is unchanged, and widths are identical for anyone who
  was not passing `measure`.

## [0.2.0] - 2026-09-23

### Added

- `column_letter` and `column_index`, exported from the package root, convert between a
  column's number and its letter: `column_letter(3)` is `'C'`, `column_index('C')` is 3.
  openpyxl has a pair of these in `openpyxl.utils`, but both run past the end of the
  grid -- `get_column_letter(16385)` returns `'XFE'` and
  `column_index_from_string('XFE')` returns 16385. Workbooks built on columns that far
  out will not open. These new methods stop at XFD, and report an index outside the grid
  the same way every other method does. A letter is read in either case and with
  surrounding whitespace, since neither can mean anything else; a cell reference such as
  `'C1'` raises rather than being read as its column.
- Six more faces in the built-in metrics for `set_column_best_fit`: Garamond, Inter,
  Open Sans, Palatino, Roboto and Segoe UI. Book Antiqua and Selawik are recognized as
  well, sharing the table of the face each matches. Sixteen faces are now measured
  exactly and twenty-seven names resolve to one of them; anything else still falls back
  to Verdana.
- Segoe UI is measured through Selawik, Microsoft's own openly licensed substitute for
  it, rather than from the proprietary file. The match was checked rather than taken on
  trust: all 188 characters Selawik carries have the advance Segoe UI gives them. Book
  Antiqua was checked the same way against Palatino, and shares every advance.

### Changed

- **Breaking:** `set_column_best_fit` measures a face it has no metrics for with Verdana's
  character widths rather than Calibri's. Calibri is the narrowest table there is and
  under-measured every other one, which made an unknown face the case most likely to be cut
  off; Verdana is the widest. The two errors are not equally bad -- a column measured too
  narrow hides what it holds, while one measured too wide only looks untidy -- so an
  unmeasurable face now errs wide. A column of such text comes out about a quarter wider
  than before. Faces with metrics are unaffected, as are `min_width` and `measure`.
- The face defining the width unit stays Calibri, and is now a separate constant from the
  one an unknown face falls back to. Excel's unit is one widest-digit of the workbook's
  normal font, so widening it divides by more and hands back a narrower column. A workbook
  whose normal font has no metrics would otherwise have been measured about a fifth
  narrower by the change above, rather than wider.

## [0.1.0] - 2026-09-22

The first release. Until now the project was one file, `worksheet_toolkit.py`, sitting
at the root of this repository to be copied into a project. The entries below are
written against that file, since it is the only version anyone has had.

### Added

- Packaged for distribution: `src/` layout, `pyproject.toml` (hatchling), and
  `openpyxl_toolkit` as the import name. `WorksheetToolkit` is re-exported from the
  package root, so `from openpyxl_toolkit import WorksheetToolkit` works. Python 3.10 or
  newer and openpyxl 3.1 or newer are required; the loose file had no floor of its own,
  so anyone on 3.9 stays on the copied version.
- Type hints across the public surface, with a `py.typed` marker, without which a
  checker ignores the annotations in an installed copy. Alignment names, border styles,
  fill patterns and underline styles are `Literal` types, so an editor completes them
  and reports a typo such as `horizontal='centre'` where openpyxl would have raised at
  the call. The rest are stricter than openpyxl is at runtime, which takes `bold='no'`
  and stores `True`, and `name=42` and stores `'42'`.
- `set_number_format` sets the code Excel uses to display a value: `'0.00'`,
  `'"$"#,##0.00'`, `'0.00%'`, `'yyyy-mm-dd'`, `';;;'` to show nothing. It takes the same
  `cells`, `rows` and `columns` arguments as the other setters. A format that is not a
  string raises `TypeError`: openpyxl accepts the assignment and the workbook then
  cannot be saved, with the failure surfacing from the stylesheet writer with no mention
  of the cell that caused it.
- `unmerge_cells`, taking the same arguments as `merge_cells`. Calling it on a range
  that is not merged does nothing; a range that cannot be parsed still raises.
- `min_width` and `max_width` on `set_column_best_fit`, for what the measurement cannot
  see: a currency column is measured from the stored value and comes out too narrow,
  while one long cell makes a column too wide to sit beside the others. A `measure` hook
  takes metrics for a face with no built-in table.
- `WorksheetToolkit` has a `__repr__`, so a chained call at a prompt echoes
  `<WorksheetToolkit 'Sheet1'>` rather than a memory address. The "leave this alone"
  default every styling parameter carries prints as `<unchanged>` for the same reason:
  `help()` and an editor's hover panel showed `<object object at 0x100d64a70>`, a
  different address each run.
- Test suite covering the save/reload round trip, and continuous integration across
  Python 3.10-3.14. The round trip is what the suite is built around, because several of
  the bugs below are invisible until the file is written out and read back.

### Changed

- **Breaking:** `set_column_best_fit` measures text with the real per-character advances
  of the font instead of treating every character as the same width, and uses Excel's own
  formula to convert that to a column width. A column of narrow letters is no longer as
  wide as one of capitals: ten `i`s and ten `W`s used to be given identical widths. Every
  existing call produces different widths. Built-in metrics cover Aptos, Calibri, Arial,
  Helvetica, Times New Roman, Courier New, Cambria, Verdana, Georgia, Tahoma and Futura;
  anything else falls back to Calibri or can be handled with the new `measure` argument.
- **Breaking:** `set_column_best_fit`'s `padding` defaults to 0. The old default of 2 was
  making up for the formula not counting Excel's own 5 pixels of cell padding, which it
  now does. Between this and the per-character measurement, a column of ordinary text
  sized with the defaults comes out 10-25% narrower than before. A column of wide
  capitals goes the other way, since its characters were the ones being under-measured.
- **Breaking:** `rows` and `columns` take a list. `rows=3` was accepted as a shorthand
  for `rows=[3]`, on the style setters and the dimension setters alike, and now raises
  `TypeError` naming the list form. A count and a single index are close enough to each
  other that accepting both hid the typo. Tuples, ranges, sets and generators still work.
- **Breaking:** an empty `rows` or `columns` selects every row or column on the style
  setters, whichever form the argument takes. An empty list already did; an empty
  iterator selected nothing, so a generator that filtered everything out formatted
  nothing and now formats every row. The dimension setters are unaffected: an empty
  selection there still does nothing.
- **Breaking:** `width`, `height` and `set_outside_border`'s `style` are required.
  Omitting a width or a height did nothing at all and said nothing about it. Omitting
  the style drew no border, but a `color` passed alongside it was still written, which
  repainted a border already there.
- **Breaking:** `set_zoom_scale` is keyword-only, like every other setter. It was the
  last one taking its value positionally, so `set_zoom_scale(85)` becomes
  `set_zoom_scale(zoom_scale=85)`. `freeze_panes(cell)` is not a setter and stays
  positional.
- **Breaking:** a foreground color with nothing to show it on is rejected rather than
  recorded. `set_fill(start_color=...)` on a cell with no pattern used to store a color
  that never appeared, while the identical call on an already-filled cell worked, so one
  line behaved differently depending on what was in the cell. `set_border(color=...)`
  with no style gets the same rule. The mirror case raises too: `fill_type='solid'` with
  no color painted the cell black, an unset foreground being ARGB `00000000`.
  `fill_type=None` still removes a fill and trips neither check.
- **Breaking:** an unknown border side is rejected. `sides=('lft',)` drew nothing and
  raised nothing.
- **Breaking:** a negative width or height raises instead of being written to the file,
  and a width or height of 0 hides the column or row. openpyxl's writer drops a falsy
  dimension, so hiding is the only way to honour what was asked for, and it survives a
  round trip.
- **Breaking:** row and column indexes outside Excel's grid are rejected, in the
  dimension setters as well as the style setters, against Excel's maximums of 1,048,576
  rows and 16,384 columns. openpyxl enforces only the row maximum, and only when creating
  a cell: an out-of-grid column, or an out-of-grid row reached through `set_row_height`,
  went into the file without complaint. A non-integer index raises `TypeError`: a float
  wrote a cell reference such as `A1.5`, and openpyxl could not read that workbook back.
- **Breaking:** `merge_cells` with missing coordinates says which ones instead of letting
  openpyxl report `expected <class 'int'>`, and raises `ValueError` where openpyxl raised
  `TypeError`. Code catching `TypeError` around a merge stops catching it; a stray
  `range_string` is still a `TypeError`, since Python raises that one.
- `cells` accepts a range string on every method that names a range: `set_font`,
  `set_fill`, `set_border`, `set_alignment`, `merge_cells`, `unmerge_cells` and
  `set_outside_border`. On the style setters and `set_outside_border` it takes a block
  (`"A1:C3"`), whole columns (`"B:D"`), whole rows (`"2:5"`) or a single cell (`"C3"`),
  and an unbounded side is filled in from the used range. `merge_cells` and
  `unmerge_cells` take a block or a single cell; an unbounded range reaches openpyxl and
  raises there. Mixing `cells` with `rows`, `columns` or the four coordinates raises,
  naming the arguments that would have been ignored.
- `set_alignment(indent=None)` and `set_alignment(reading_order=None)` set the value
  back to 0 instead of raising `TypeError` from inside openpyxl. Neither has a null
  state to be put back to, so None is translated rather than refused: the rest of the
  class treats None as clearing the thing it names, and these two were the exception.
- `WorksheetToolkit` raises `TypeError` if given anything other than a worksheet.
  Passing the workbook was accepted, then surfaced on the first method call as an
  `AttributeError` about a missing `cell` or `sheet_view` -- except `freeze_panes`, which
  raised nothing and set the attribute on the workbook, where nothing reads it.
- `set_column_width`, `set_row_height` and `set_outside_border` take their required
  argument first. All three are keyword-only, so this changes no call.

### Removed

- **Breaking:** `range_string` is gone from `merge_cells`. Use `cells` instead; it is the
  same string. A call still passing `range_string` raises `TypeError` rather than having
  the argument quietly ignored.

### Fixed

- `set_font` and `set_alignment` no longer reset the attributes they do not expose.
  They built a new `Font` or `Alignment` from their own arguments, which cleared
  `vertAlign`, `scheme`, `family`, `charset`, `outline`, `shadow`, `condense` and
  `extend` on a font, and `justifyLastLine` and `relativeIndent` on an alignment -- the
  opposite of the merging the library exists to do. Every call was affected, not only
  one on an unusual font: Excel's default carries `family` and `scheme`, so
  `set_font(bold=True)` on an untouched cell stripped both. Both methods copy the
  existing object and set only what they were given.
- `freeze_panes(None)` removes the split selections openpyxl leaves behind when a frozen
  pane goes away -- three of them after a freeze at a cell such as `B2`. A sheet left
  with those was what made Excel offer to repair the workbook. The pane itself was
  already being cleared: the old code passed `"A1"`, which openpyxl reads as unfreeze.
- `set_border` writes the color through the shared normalizer. It stripped the `#`
  itself instead, so a six-digit `'#ff0000'` reached openpyxl with no alpha byte and was
  stored as ARGB `00ff0000`, where the same input through `set_font` stored `FFff0000`:
  one color, two values in the same file. `set_outside_border` goes through `set_border`
  and was fixed with it. Every color the toolkit writes is now upper-cased as well, so
  the same input gives the same bytes whichever setter wrote it.
- `set_border` no longer rewrites both diagonal flags on a call touching either, so
  adding `diagonal_down` leaves an existing `diagonal_up` on, and `style=None` on a
  named diagonal takes that direction away as it does on a straight side. A cell holds
  one diagonal line and a flag per direction, so taking one direction away leaves the
  other still drawing that line, and the line goes only once neither is drawn. Naming a
  diagonal with no style no longer raises the flag on a cell that draws nothing.
- `set_fill` no longer raises `TypeError` on a cell whose existing fill uses a theme,
  indexed or automatic color. Reading `.rgb` off such a color returns openpyxl's
  descriptor rather than a string, so the `Color` itself is used instead -- copied, not
  shared, since a `Color` is stored by reference and sharing one lets a later mutation
  repaint every cell that inherited it.
- `set_fill` no longer raises `AttributeError` on a cell carrying a `GradientFill`. A
  call that asks for no change leaves the gradient alone, one naming both a `fill_type`
  and a color replaces it, and `fill_type=None` clears it. A color or a pattern on its
  own raises `ValueError`, a gradient having neither to supply the half left out.
- `set_fill` and `set_border` build every style object before assigning any of them, so
  a failure part-way through a range no longer leaves the worksheet half-formatted.
- `set_column_width` and `set_column_best_fit` no longer raise `AttributeError` when
  row 1 of a target column belongs to a merged range. They looked the column letter up
  through a cell, and a non-anchor `MergedCell` has no `column_letter`.
- `set_column_width` no longer extends the sheet's used range. Looking the letter up
  through `ws.cell()` created that cell, so widening an empty column pushed `max_column`
  out to it, and every later call defaulting to "everything in use" then covered the
  columns in between.
- `set_column_best_fit` no longer raises `TypeError` on a cell whose font has no explicit
  size, which `Font(bold=True)` alone is enough to produce. It falls back to the
  workbook's own default font size rather than assuming 11pt.
- `set_column_best_fit` sizes a date or time from what Excel displays rather than from
  the stored value, so a cell holding `2026-09-05 14:07:03` under `yyyy-mm-dd` is sized
  for ten characters rather than nineteen. Other number formats, including the ones
  `set_number_format` writes, are still measured as stored, so a currency column can come
  out narrower than it needs to be.
- `set_column_best_fit` skips a column it measured nothing in -- one that is empty, one
  holding only formulas under the default `ignore_formulas=True`, and one whose every row
  is in `ignore_rows`. All three measured zero and were written down to the bare padding,
  wiping a width set deliberately beforehand.
- Widths and heights are held to Excel's own maximums of 255 and 409. A long enough
  value sized a column past what Excel accepts.
- `set_font(color=None)` clears the font color instead of raising `AttributeError`.
  Omitting an argument is how to leave a value alone; `None` is a value in its own right
  and clears the thing it names. `set_fill` rejects a `None` color with `ValueError`,
  because a pattern fill has no colorless state -- pass `fill_type=None` to remove the
  fill instead.
- Naming rows and columns with `intersections_only=False` no longer formats rows nobody
  asked for. The sheet bounds are read once before the sweep; `ws.cell()` creates a cell
  that does not exist, so a named row past the end of the sheet grew `max_row` during
  the row pass and the column pass then swept down to it.

[0.6.0]: https://github.com/emily-chan2/openpyxl-toolkit/compare/v0.5.0...v0.6.0
[0.5.0]: https://github.com/emily-chan2/openpyxl-toolkit/compare/v0.4.0...v0.5.0
[0.4.0]: https://github.com/emily-chan2/openpyxl-toolkit/compare/v0.3.0...v0.4.0
[0.3.0]: https://github.com/emily-chan2/openpyxl-toolkit/compare/v0.2.0...v0.3.0
[0.2.0]: https://github.com/emily-chan2/openpyxl-toolkit/compare/v0.1.0...v0.2.0
[0.1.0]: https://github.com/emily-chan2/openpyxl-toolkit/releases/tag/v0.1.0
