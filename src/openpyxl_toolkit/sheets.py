"""Copying a worksheet into another workbook.

openpyxl will not do this. ``Workbook.copy_worksheet`` is documented as working
inside one workbook, and the ``WorksheetCopy`` behind it raises rather than cross
a workbook boundary.

The reason is the one this package exists for. A cell does not store its own
styling. ``cell._style`` is a row of index numbers into the workbook's own tables
of fonts, fills, borders and number formats, so the same numbers name something
else in another workbook: either there are fewer entries and reading the style
raises IndexError, or there are enough and the cell is quietly dressed in a
different font. The second is the dangerous one, because nothing reports it.

What follows reads each cell's resolved style objects and assigns them to the new
cell. Assigning is what registers them in the destination workbook's own tables,
so the index numbers are rebuilt there rather than copied over. A cache keyed on
the source cell's index row means each distinct style is rebuilt once, which on a
sheet of twenty thousand cells is the difference between 1.6 seconds and 0.02.
"""

from __future__ import annotations

import os
from copy import copy
from typing import TYPE_CHECKING, Any, get_args

from openpyxl import load_workbook
from openpyxl.cell.rich_text import CellRichText
from openpyxl.formula.tokenizer import Token, Tokenizer
from openpyxl.workbook.child import INVALID_TITLE_REGEX
from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula
from openpyxl.worksheet.worksheet import Worksheet

from ._limits import MAX_COLUMN, MAX_ROW, MAX_TITLE_LENGTH
from ._types import FormulaHandling, UnsupportedHandling
from .columns import column_index

if TYPE_CHECKING:
    from openpyxl.worksheet.dimensions import ColumnDimension, RowDimension

__all__ = ["copy_sheet"]

# One list, so the runtime check and the type a caller sees cannot drift apart.
_FORMULA_HANDLING: tuple[FormulaHandling, ...] = get_args(FormulaHandling)
_UNSUPPORTED_HANDLING: tuple[UnsupportedHandling, ...] = get_args(UnsupportedHandling)

# number_format is set alongside these but is a plain string, so it is not copied.
_STYLE_PROPERTIES = ("font", "fill", "border", "alignment", "protection")

# An array formula's value is this rather than a string, and its text is where
# the references are. A DataTableFormula has no text at all to read, which is why
# it is refused outright rather than scanned.
_FORMULA_OBJECTS = ArrayFormula

# Values that are objects rather than plain data. Assigning one puts the same
# object in both workbooks, where an edit to either shows up in the other.
_MUTABLE_VALUES = (ArrayFormula, DataTableFormula, CellRichText)


def copy_sheet(
    source: Worksheet | str | os.PathLike[str],
    *,
    into: Workbook,
    sheet: str | None = None,
    title: str | None = None,
    index: int | None = None,
    formulas: FormulaHandling = "keep",
    unsupported: UnsupportedHandling = "raise",
) -> Worksheet:
    """Copy a worksheet into another workbook, values and formatting together.

    Cells keep their coordinates, their values and the way they are formatted.
    Row heights, column widths, merged ranges and the sheet's own view settings
    come across with them.

    Either the whole sheet is reproduced or nothing is written. A sheet with
    something that cannot be reproduced exactly raises before the destination
    workbook is touched, naming what it found, rather than writing a file that
    opens cleanly and says something different from the original.

    Theme and palette colors are left as the slot numbers they are, so a copied
    sheet takes the destination workbook's theme rather than the one it came
    from. A cell colored from theme slot 4 arrives in whatever slot 4 means in
    the destination. This is the only treatment that leaves the destination's own
    cells alone: copying the source theme in would repaint them, since openpyxl's
    default font names a theme slot too.

    Parameters
    ----------
    source : openpyxl.worksheet.worksheet.Worksheet or str or os.PathLike
        The sheet to copy, or the name of the file to read it from.

        A filename is the better of the two. ``formulas='values'`` can then be
        checked properly, because the file is opened both ways and the two are
        compared; given a worksheet there is no way back to the file it was read
        from, so the same mistake goes unreported. ``openpyxl.Workbook.path``
        names a part inside the archive, not a path on disk.
    into : openpyxl.Workbook
        The workbook to copy into. May be the source's own workbook.
    sheet : str, optional
        Which sheet to take, when ``source`` is a filename. Defaults to the
        file's active sheet. Raises if passed alongside a worksheet, where there
        is nothing for it to choose between.
    title : str, optional
        The name for the new sheet. Defaults to the source's name. A name the
        destination already uses raises, rather than being silently suffixed,
        which is what ``Workbook.create_sheet`` does.
    index : int, optional
        Where to put the new sheet, counting from 0. Defaults to the end. The
        destination's active sheet is unchanged either way.
    formulas : {'keep', 'values'}, optional
        What to do with a cell containing a formula.

        'keep', the default, copies the formula text as it stands. 'values'
        copies the number Excel last calculated and no formula.

        A formula naming anything outside its own sheet -- another sheet, a
        defined name, a table, another workbook -- means whatever the destination
        has under that name, so 'keep' raises on one rather than copy it. An
        array formula is read the same way, through its text.

        'values' needs a file Excel saved. openpyxl writes an empty cache for
        every formula it writes, so a file last saved by a script has no numbers
        to copy and every formula cell would arrive blank. Given a filename that
        is detected, because the file is opened both ways and the two compared;
        given a worksheet it cannot be. A file in which only some formulas have a
        result is taken as it is: a formula that came out blank, as
        ``=IF(A1>100,A1,"")`` does whenever the test fails, left a blank result
        rather than none.
    unsupported : {'raise', 'skip'}, optional
        What to do about anything on the sheet that cannot be reproduced:
        conditional formatting, data validation, tables, charts, images, pivot
        tables, comments, hyperlinks, data table formulas, an autofilter, sheet
        protection, a print area, print titles, and under ``formulas='keep'`` a
        formula naming anything outside its own sheet.

        'raise', the default, refuses and names what it found. 'skip' copies the
        cells and their formatting and leaves the rest behind -- except such a
        formula, which is copied as it stands, there being no way to leave the
        reference out of a cell and keep the cell.

    Returns
    -------
    openpyxl.worksheet.worksheet.Worksheet
        The new sheet, named exactly ``title``. Pass it to
        :class:`~openpyxl_toolkit.WorksheetToolkit` to go on formatting it.

    Raises
    ------
    TypeError
        If ``into`` is not a workbook or is a write-only one, if ``source`` is
        neither a worksheet nor a filename, if ``sheet`` is passed alongside a
        worksheet, or if ``title`` is not a string.
    ValueError
        If ``title`` is one the destination already uses, differing in case
        included, is longer than 31 characters, or contains a character Excel
        forbids; if ``formulas`` does not match how the source workbook was
        loaded; if ``formulas='values'`` and the file has no calculated numbers
        to copy; if the source reaches outside Excel's grid; or if the sheet
        has something that cannot be reproduced and ``unsupported`` is 'raise'.

    Notes
    -----
    Not copied, whatever ``unsupported`` is set to: a link from a cell to a named
    style, such as the Percent and Comma that Excel's ribbon applies. The cell
    arrives looking the same and stops following later edits to that style.

    Text that mixes fonts inside one cell is kept when ``source`` is a worksheet
    and flattened to one font when it is a filename, since the file is opened
    here without ``rich_text=True``. Pass the worksheet to keep the runs.

    Examples
    --------
    >>> from openpyxl import Workbook
    >>> from openpyxl_toolkit import WorksheetToolkit, copy_sheet

    >>> client = Workbook()
    >>> client.active.title = "FX rates"
    >>> report = Workbook()
    >>> rates = copy_sheet(client["FX rates"], into=report)
    >>> WorksheetToolkit(rates).set_tab_color("#1d3557")

    >>> copy_sheet(client["FX rates"], into=report, title="Rates as sent", index=0)

    A filename in place of the worksheet opens the file here rather than leaving
    it to the caller, which is what lets ``formulas='values'`` be checked::

        copy_sheet("from-client.xlsx", into=report, sheet="FX rates")
        copy_sheet("model.xlsx", into=report, formulas="values")
    """
    if not isinstance(into, Workbook):
        raise TypeError(
            f"into expects a Workbook, got {type(into).__name__}. "
            f"It is the workbook to copy into, not a sheet of it."
        )
    # A write-only workbook has sheets that can be appended to and not written to,
    # so the copy would fail partway and leave the new sheet behind empty.
    if getattr(into, "write_only", False):
        raise TypeError(
            "into cannot be a write-only workbook: its sheets are written one row at "
            "a time and never revisited, so a sheet cannot be copied into one."
        )
    if formulas not in _FORMULA_HANDLING:
        raise ValueError(f"formulas must be 'keep' or 'values', got {formulas!r}")
    if unsupported not in _UNSUPPORTED_HANDLING:
        raise ValueError(f"unsupported must be 'raise' or 'skip', got {unsupported!r}")

    worksheet = _source_worksheet(source, sheet, formulas)
    _check_fits(worksheet)

    name = worksheet.title if title is None else title
    _check_title(name, into)

    if unsupported == "raise":
        _check_reproducible(worksheet, formulas)

    # create_sheet(index=0) makes the new sheet the one the file opens on, because
    # the active sheet is remembered as a position rather than as a sheet.
    was_active = into.active
    destination: Worksheet = into.create_sheet(title=name, index=index)
    if was_active is not None and was_active is not destination:
        into.active = was_active

    _copy_cells(worksheet, destination)
    _copy_dimensions(worksheet, destination)
    _copy_settings(worksheet, destination)
    return destination


def _source_worksheet(
    source: Worksheet | str | os.PathLike[str],
    sheet: str | None,
    formulas: FormulaHandling,
) -> Worksheet:
    """The sheet to read, with the source opened first if it was named as a file."""
    if isinstance(source, Worksheet):
        if sheet is not None:
            raise TypeError(
                f"sheet chooses between the sheets of a file, so it means nothing "
                f"beside a worksheet that is already one. Either drop sheet={sheet!r} "
                f"or pass the filename in place of the worksheet."
            )
        _check_load_matches(source, formulas)
        return source

    if not isinstance(source, (str, os.PathLike)):
        raise TypeError(f"source expects a Worksheet or a filename, got {type(source).__name__}.")

    path = os.fspath(source)
    written = _named_sheet(load_workbook(path), sheet, path)
    if formulas == "keep":
        return written

    # Opened a second time because one load gives the formulas and the other the
    # numbers, never both. Comparing the two is the only way to tell a formula
    # whose number is missing from a cell that was always empty.
    calculated = _named_sheet(load_workbook(path, data_only=True), sheet, path)
    results = [
        (cell.coordinate, calculated.cell(row=row, column=column).value)
        for (row, column), cell in written._cells.items()
        if cell.data_type == "f"
    ]
    # Every one of them empty is what a file openpyxl wrote looks like. Some of them
    # empty is an ordinary Excel file in which a formula last came out blank, which
    # =IF(A1>100,A1,"") does on every row where the test fails, so that is left alone.
    if results and all(value is None for _, value in results):
        shown = ", ".join(sorted(coordinate for coordinate, _ in results)[:5])
        more = f" and {len(results) - 5} more" if len(results) > 5 else ""
        raise ValueError(
            f"{path!r} has no calculated numbers to copy: {shown}{more} "
            f"{'are' if len(results) > 1 else 'is'} a formula whose last result was "
            f"not saved with it. Excel writes those numbers; openpyxl writes an empty "
            f"space for every formula, so a file a script last saved has none. Open "
            f"and save it in Excel, or copy with formulas='keep'."
        )
    return calculated


def _named_sheet(workbook: Workbook, sheet: str | None, path: str) -> Worksheet:
    """One sheet of a freshly opened workbook, by name or the one it opens on."""
    if sheet is None:
        active = workbook.active
        if active is None:
            raise ValueError(f"{path!r} has no sheets to copy.")
        return active
    if sheet not in workbook.sheetnames:
        listed = ", ".join(repr(name) for name in workbook.sheetnames)
        raise ValueError(f"{path!r} has no sheet named {sheet!r}. Its sheets are: {listed}.")
    chosen: Worksheet = workbook[sheet]
    return chosen


def _check_load_matches(worksheet: Worksheet, formulas: FormulaHandling) -> None:
    """Refuse a worksheet opened the way round that discards what was asked for."""
    # A workbook built in memory rather than opened has no such attribute, and
    # nothing has been discarded from it either way.
    data_only = bool(getattr(worksheet.parent, "data_only", False))
    if formulas == "keep" and data_only:
        raise ValueError(
            "formulas='keep' needs the formulas, and this workbook was opened with "
            "data_only=True, which reads the last calculated numbers in their place. "
            "Open it again without data_only, or copy with formulas='values'."
        )
    if formulas == "values" and not data_only:
        raise ValueError(
            "formulas='values' needs the calculated numbers, and this workbook was "
            "opened without data_only=True, so its formula cells read as formula text. "
            "Open it again with data_only=True, or pass the filename instead and let "
            "copy_sheet open it both ways."
        )


def _check_title(title: str, into: Workbook) -> None:
    """Refuse a title Excel or the destination workbook will not take as given."""
    if not isinstance(title, str):
        raise TypeError(f"title expects a string, got {type(title).__name__}.")
    if not title:
        raise ValueError("title cannot be empty: openpyxl replaces an empty name.")
    if len(title) > MAX_TITLE_LENGTH:
        raise ValueError(
            f"a sheet name is at most {MAX_TITLE_LENGTH} characters and {title!r} is "
            f"{len(title)}. openpyxl warns and keeps the whole of it, which Excel "
            f"then refuses to open."
        )
    forbidden = INVALID_TITLE_REGEX.findall(title)
    if forbidden:
        listed = " ".join(sorted(set(forbidden)))
        raise ValueError(f"a sheet name cannot contain {listed} and {title!r} does.")
    # Case-folded, because create_sheet de-duplicates that way: a title differing
    # from an existing one only in case is renamed rather than refused, and Excel
    # will not keep two sheets whose names differ only in case either.
    clash = next((name for name in into.sheetnames if name.casefold() == title.casefold()), None)
    if clash is not None:
        raise ValueError(
            f"the destination workbook already has a sheet named {clash!r}. "
            f"create_sheet would rename the new one and say nothing, and anything "
            f"naming {title!r} would then mean the old sheet. Pass a title that is free."
        )


def _check_fits(worksheet: Worksheet) -> None:
    """Refuse a source reaching past the edge of Excel's grid."""
    # openpyxl checks neither edge on the way in: a cell at column XFE is created,
    # written and read back without complaint, and only Excel refuses the file.
    for row, column in worksheet._cells:
        _check_inside(worksheet, row, column)
    # A row or column can be sized without being filled, and openpyxl creates those
    # without a bound of any kind: row_dimensions[1048577] is accepted and written.
    for row in worksheet.row_dimensions:
        _check_inside(worksheet, row, 1)
    for letter in worksheet.column_dimensions:
        _check_inside(worksheet, 1, column_index(letter))


def _check_inside(worksheet: Worksheet, row: int, column: int) -> None:
    """Refuse one coordinate outside the grid, naming where it was found."""
    if row > MAX_ROW or column > MAX_COLUMN:
        raise ValueError(
            f"{worksheet.title!r} reaches row {row}, column {column}, which is outside "
            f"Excel's grid of {MAX_ROW} rows by {MAX_COLUMN} columns."
        )


def _check_reproducible(worksheet: Worksheet, formulas: FormulaHandling) -> None:
    """Refuse a sheet containing anything that would not arrive as it stands."""
    found = []
    counted: list[tuple[str, Any]] = [
        ("conditional formatting", list(worksheet.conditional_formatting)),
        ("data validation", worksheet.data_validations.dataValidation),
        ("tables", list(worksheet.tables)),
        # getattr: openpyxl describes none of these three, so reading them this way
        # keeps a renamed attribute from raising on a sheet that has none of them.
        ("charts", getattr(worksheet, "_charts", [])),
        ("images", getattr(worksheet, "_images", [])),
        ("pivot tables", getattr(worksheet, "_pivots", [])),
    ]
    for label, contents in counted:
        if contents:
            found.append(f"{len(contents)} {label}")
    if worksheet.auto_filter.ref:
        found.append(f"an autofilter over {worksheet.auto_filter.ref}")

    commented, linked, tabled, named = _scan_cells(worksheet, formulas)
    if commented:
        found.append(f"{len(commented)} comments (first at {commented[0]})")
    if linked:
        found.append(f"{len(linked)} hyperlinks (first at {linked[0]})")
    if tabled:
        found.append(f"{len(tabled)} data table formulas (first at {tabled[0]})")
    if worksheet.protection.sheet:
        found.append("sheet protection")
    if worksheet.print_area:
        found.append(f"a print area of {worksheet.print_area}")
    if worksheet.print_title_rows or worksheet.print_title_cols:
        found.append("print titles")
    for reached, coordinate in sorted(named.items()):
        found.append(f"a formula naming {reached!r} (first at {coordinate})")

    if not found:
        return
    listed = "; ".join(found)
    raise ValueError(
        f"{worksheet.title!r} has {listed}. A copy reproduces none of it. A formula "
        f"naming anything outside its own sheet -- another sheet, a defined name, a "
        f"table, another workbook -- would mean whatever the destination has "
        f"under that name, and everything else would be left behind without a word. "
        f"Copy with formulas='values' to write the calculated numbers in place of the "
        f"formulas, or with unsupported='skip' to take the cells and their formatting "
        f"and leave the rest, which copies such a formula as it stands rather than "
        f"dropping it."
    )


def _scan_cells(
    worksheet: Worksheet, formulas: FormulaHandling
) -> tuple[list[str], list[str], list[str], dict[str, str]]:
    """Commented cells, linked cells, data tables, and what the formulas reach.

    One pass over the cells for all three, since the sheet may have a great many.
    Comments and hyperlinks are read off the cells rather than off
    ``worksheet._comments``, which openpyxl 3.1 leaves empty whether the sheet was
    built or opened.
    """
    defined = _defined_names(worksheet)
    commented: list[tuple[int, int, str]] = []
    linked: list[tuple[int, int, str]] = []
    tabled: list[tuple[int, int, str]] = []
    named: dict[str, str] = {}
    for (row, column), cell in worksheet._cells.items():
        if cell.comment is not None:
            commented.append((row, column, cell.coordinate))
        if cell.hyperlink is not None:
            linked.append((row, column, cell.coordinate))
        formula = cell.value
        if isinstance(formula, DataTableFormula):
            # Excel's what-if data table. There is no formula text on one of these
            # to read, so what it reaches cannot be checked the way the rest can.
            tabled.append((row, column, cell.coordinate))
            continue
        if formulas != "keep":
            continue
        if isinstance(formula, _FORMULA_OBJECTS):
            # An array formula's value is an object, and the references are in its
            # text. Without this the whole of it is passed over as not a string.
            formula = formula.text
        if not isinstance(formula, str) or not formula.startswith("="):
            continue
        for reached in _names_reached(formula, defined):
            named.setdefault(reached, cell.coordinate)
    return _in_order(commented), _in_order(linked), _in_order(tabled), named


def _in_order(found: list[tuple[int, int, str]]) -> list[str]:
    """The coordinates in reading order, so that "first at" is the first one."""
    return [coordinate for _, _, coordinate in sorted(found)]


def _defined_names(worksheet: Worksheet) -> set[str]:
    """Every name the sheet's formulas could be using, folded for comparison."""
    names = {str(name).casefold() for name in getattr(worksheet, "defined_names", ())}
    parent = worksheet.parent
    if parent is not None:
        names |= {str(name).casefold() for name in parent.defined_names}
    return names


def _names_reached(formula: str, defined: set[str]) -> list[str]:
    """What a formula names beyond its own sheet, by any of the three spellings."""
    reached = []
    for token in Tokenizer(formula).items:
        # A range operand is the only token that can name any of these. Text is its
        # own kind, so a formula reading '=IF(A1>0,"Yes!","No")' names nothing, and
        # TRUE is a logical operand rather than a range.
        if token.type != Token.OPERAND or token.subtype != Token.RANGE:
            continue
        value = token.value
        if "!" in value:
            reached.append(value.split("!", 1)[0].strip("'"))
        elif "[" in value:
            # Another workbook, or a table. Both are named workbook-wide.
            reached.append(value)
        elif value.casefold() in defined:
            # A defined name, which is workbook-scoped exactly as a sheet name is,
            # and is the spelling a reader of the formula is likelier to have typed.
            reached.append(value)
    return reached


def _apply_style(source: Any, destination: Any) -> None:
    """Rebuild one cell's or one dimension's styling in the destination workbook."""
    for name in _STYLE_PROPERTIES:
        # copy(): reading one of these gives a StyleProxy, which cannot be assigned
        # as it stands, and assigning the object itself would share it between the
        # two workbooks.
        setattr(destination, name, copy(getattr(source, name)))
    destination.number_format = source.number_format


def _copy_cells(source: Worksheet, destination: Worksheet) -> None:
    """Every cell the source has, at the coordinates it has them."""
    styles: dict[tuple[int, ...], Any] = {}
    for (row, column), source_cell in source._cells.items():
        # Any on both: a cell's style row is ``_style``, which openpyxl's own type
        # information does not describe, and MergedCell does not declare data_type.
        origin: Any = source_cell
        destination_cell: Any = destination.cell(row=row, column=column)

        # Value first. Assigning a date overwrites whatever number format is on the
        # cell, so a style set before it would be undone.
        value = origin.value
        if isinstance(value, _MUTABLE_VALUES):
            # copy(): assigning one of these puts the same object in both workbooks.
            value = copy(value)
        destination_cell.value = value
        # Type second, because assigning re-reads it from the Python value: a cell
        # whose text happens to read '=B1+C1' becomes a live formula without this,
        # and one reading '#N/A' becomes an error.
        source_type = getattr(origin, "data_type", None)
        if source_type is not None:
            destination_cell.data_type = source_type

        if not origin.has_style:
            continue
        key = tuple(origin._style)
        known = styles.get(key)
        if known is None:
            _apply_style(origin, destination_cell)
            styles[key] = copy(destination_cell._style)
        else:
            # copy(): cells sharing one of these are every one of them restyled when
            # any one of them is changed later.
            destination_cell._style = copy(known)
        # Part of the style row rather than one of the five objects, so neither
        # branch above reproduces it: text typed with a leading apostrophe keeps
        # the mark that says Excel should leave it as text.
        destination_cell.quotePrefix = origin.quotePrefix

    # After the values: merging blanks what it covers, and a cell already merged
    # cannot be written to.
    for merged in source.merged_cells.ranges:
        destination.merge_cells(str(merged))


def _copy_dimensions(source: Worksheet, destination: Worksheet) -> None:
    """Row heights and column widths, with the styling set on the rows and columns."""
    for key, source_row in source.row_dimensions.items():
        row: RowDimension = destination.row_dimensions[key]
        row.height = source_row.height
        row.hidden = source_row.hidden
        row.outlineLevel = source_row.outlineLevel
        if source_row.has_style:
            _apply_style(source_row, row)

    for letter, source_column in source.column_dimensions.items():
        column: ColumnDimension = destination.column_dimensions[letter]
        column.width = source_column.width
        column.hidden = source_column.hidden
        column.outlineLevel = source_column.outlineLevel
        column.bestFit = source_column.bestFit
        # min and max name the span the entry covers. Without them an entry written
        # over F to I is read back as F alone, and G, H and I revert to the default.
        column.min = source_column.min
        column.max = source_column.max
        if source_column.has_style:
            _apply_style(source_column, column)

    source_format = source.sheet_format
    destination.sheet_format.defaultRowHeight = source_format.defaultRowHeight
    destination.sheet_format.defaultColWidth = source_format.defaultColWidth
    destination.sheet_format.outlineLevelRow = source_format.outlineLevelRow
    destination.sheet_format.outlineLevelCol = source_format.outlineLevelCol


def _copy_settings(source: Worksheet, destination: Worksheet) -> None:
    """What the sheet looks like when it is opened, and whether it is shown at all."""
    # Named one at a time rather than by copying sheet_view, which also says which
    # of the workbook's views the sheet belongs to and whether its tab is the
    # selected one. Both mean something else in another workbook, and a second
    # selected tab is read by Excel as a group where one edit changes every sheet.
    destination.freeze_panes = source.freeze_panes
    destination.sheet_view.showGridLines = source.sheet_view.showGridLines
    destination.sheet_view.showRowColHeaders = source.sheet_view.showRowColHeaders
    destination.sheet_view.zoomScale = source.sheet_view.zoomScale
    destination.sheet_view.rightToLeft = source.sheet_view.rightToLeft
    destination.sheet_state = source.sheet_state
    # Left as the slot number it may be, so the color comes from the destination's
    # theme; copied rather than assigned, so the two workbooks do not share one
    # object that a later edit to either would change on both. copy(None) is None.
    destination.sheet_properties.tabColor = copy(source.sheet_properties.tabColor)
