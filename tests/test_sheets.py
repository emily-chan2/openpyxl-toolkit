"""Copying a worksheet into another workbook.

Nearly every test here goes through ``roundtrip``, because the failure this
module exists to prevent is a style that looks right in memory and is written to
the file as a different one.

Several tests give the destination workbook styles of its own first. That is not
decoration: a style index copied into an empty workbook raises IndexError and is
caught at once, while the same index copied into a workbook with tables long
enough resolves to the wrong style and says nothing. The second is the one worth
testing for.
"""

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Color, Font, PatternFill, Side
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula
from openpyxl.worksheet.table import Table

from openpyxl_toolkit import WorksheetToolkit, copy_sheet


@pytest.fixture
def source():
    """A sheet named 'Rates' in a workbook of its own."""
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Rates"
    return worksheet


@pytest.fixture
def crowded():
    """A destination workbook whose style tables are longer than an empty one's.

    A copied style index resolves against these, so a cell copied in without its
    style being rebuilt comes out wearing one of them rather than raising.
    """
    workbook = Workbook()
    decoy = workbook.active
    decoy.title = "Decoy"
    for row, font in enumerate(
        (
            Font(name="Courier New", size=8, italic=True),
            Font(name="Wingdings", size=72),
            Font(name="Comic Sans MS", size=6),
        ),
        start=1,
    ):
        decoy.cell(row=row, column=1, value="x").font = font
        decoy.cell(row=row, column=1).fill = PatternFill("solid", start_color="FF00FFFF")
    return workbook


def _parts(workbook, path):
    """The workbook's sheets and styles as written, without the clock.

    A saved .xlsx records the time of the save in its zip entries and in
    docProps/core.xml, so comparing whole files reports a difference whenever two
    saves straddle a tick. These are the parts a copy would change.
    """
    import zipfile

    workbook.save(path)
    with zipfile.ZipFile(path) as archive:
        return {
            name: archive.read(name)
            for name in archive.namelist()
            if name.startswith("xl/worksheets/") or name == "xl/styles.xml"
        }


def _saved(workbook, tmp_path, name="book.xlsx"):
    """Write the workbook out and read it back, as a reader of the file would."""
    path = tmp_path / name
    workbook.save(path)
    return load_workbook(path)


# --- the style tables, which is the whole reason this exists -----------------


def test_a_font_survives_the_copy_into_a_workbook_with_style_tables_of_its_own(
    source, crowded, tmp_path
):
    """The headline failure: the index resolves, to the wrong font, in silence."""
    source["A1"] = "styled"
    source["A1"].font = Font(name="Georgia", size=18, bold=True, color="FFCC0000")

    copy_sheet(source, into=crowded, title="Rates")

    copied = _saved(crowded, tmp_path)["Rates"]["A1"]
    assert copied.font.name == "Georgia"
    assert copied.font.sz == 18
    assert copied.font.b is True
    assert copied.font.color.rgb == "FFCC0000"


def test_a_fill_survives_the_copy(source, crowded, tmp_path):
    source["A1"] = "filled"
    source["A1"].fill = PatternFill("solid", start_color="FFCDE5BE")

    copy_sheet(source, into=crowded, title="Rates")

    assert _saved(crowded, tmp_path)["Rates"]["A1"].fill.fgColor.rgb == "FFCDE5BE"


def test_a_border_survives_the_copy(source, crowded, tmp_path):
    source["A1"] = "edged"
    source["A1"].border = Border(bottom=Side(style="medium", color="FF1D3557"))

    copy_sheet(source, into=crowded, title="Rates")

    copied = _saved(crowded, tmp_path)["Rates"]["A1"]
    assert copied.border.bottom.style == "medium"
    assert copied.border.bottom.color.rgb == "FF1D3557"


def test_an_alignment_survives_the_copy(source, crowded, tmp_path):
    source["A1"] = "placed"
    source["A1"].alignment = Alignment(horizontal="center", indent=2, wrap_text=True)

    copy_sheet(source, into=crowded, title="Rates")

    copied = _saved(crowded, tmp_path)["Rates"]["A1"]
    assert copied.alignment.horizontal == "center"
    assert copied.alignment.indent == 2
    assert copied.alignment.wrap_text is True


def test_a_number_format_survives_the_copy(source, crowded, tmp_path):
    source["A1"] = 1234.5678
    source["A1"].number_format = "#,##0.0000"

    copy_sheet(source, into=crowded, title="Rates")

    assert _saved(crowded, tmp_path)["Rates"]["A1"].number_format == "#,##0.0000"


def test_cells_sharing_a_style_are_not_restyled_by_a_later_change_to_one_of_them(
    source, crowded, tmp_path
):
    """The cache hands out a copy. Sharing one style row would link the cells."""
    shared = Font(name="Georgia", size=14)
    for row in range(1, 6):
        source.cell(row=row, column=1, value=f"row {row}").font = shared

    copied = copy_sheet(source, into=crowded, title="Rates")
    copied["A3"].font = Font(name="Arial", size=9)

    written = _saved(crowded, tmp_path)["Rates"]
    assert written["A3"].font.name == "Arial"
    assert [written.cell(row=row, column=1).font.name for row in (1, 2, 4, 5)] == ["Georgia"] * 4


def test_every_distinct_style_is_rebuilt_even_when_many_cells_share_each(source, crowded):
    """Keyed on the source's style row, so distinct styles stay distinct."""
    for row in range(1, 31):
        source.cell(row=row, column=1, value=row).font = Font(size=8 + (row % 3))

    copied = copy_sheet(source, into=crowded, title="Rates")

    assert [copied.cell(row=row, column=1).font.sz for row in range(1, 31)] == [
        8 + (row % 3) for row in range(1, 31)
    ]


# --- values, and the way a value decides what kind of cell it is -------------


def test_a_value_arrives_at_the_same_coordinate(source, crowded, tmp_path):
    source["C7"] = "down here"

    copy_sheet(source, into=crowded, title="Rates")

    assert _saved(crowded, tmp_path)["Rates"]["C7"].value == "down here"


@pytest.mark.parametrize(
    "value",
    ["plain text", 42, 3.5, True],
)
def test_values_of_each_kind_survive_the_copy(source, crowded, tmp_path, value):
    source["A1"] = value

    copy_sheet(source, into=crowded, title="Rates")

    assert _saved(crowded, tmp_path)["Rates"]["A1"].value == value


def test_text_that_reads_like_a_formula_is_still_text_after_the_copy(crowded, tmp_path):
    """Assigning the value re-reads its kind, so '=B1+C1' becomes a live formula."""
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Rates"
    worksheet["A1"] = "=B1+C1"
    worksheet["A1"].data_type = "s"

    copy_sheet(worksheet, into=crowded, title="Rates")

    copied = _saved(crowded, tmp_path)["Rates"]["A1"]
    assert copied.value == "=B1+C1"
    assert copied.data_type == "s"


def test_a_date_shown_as_a_plain_number_is_still_shown_that_way(source, crowded, tmp_path):
    """Assigning a date replaces any format that is not already a date format.

    So the value has to be written before the styling, not after it. A date
    formatted as a plain number is the only case that tells the two orders apart:
    given a format that is already a date format, openpyxl keeps it either way.
    """
    import datetime

    source["A1"] = datetime.datetime(2026, 3, 1, 9, 30)
    source["A1"].number_format = "0.00"

    copy_sheet(source, into=crowded, title="Rates")

    assert _saved(crowded, tmp_path)["Rates"]["A1"].number_format == "0.00"


def test_a_date_keeps_the_number_format_it_was_given(source, crowded, tmp_path):
    """Assigning a date sets a format of its own, so the order inside matters."""
    import datetime

    source["A1"] = datetime.datetime(2026, 3, 1, 9, 30)
    source["A1"].number_format = "yyyy-mm-dd"

    copy_sheet(source, into=crowded, title="Rates")

    assert _saved(crowded, tmp_path)["Rates"]["A1"].number_format == "yyyy-mm-dd"


# --- formulas ----------------------------------------------------------------


def test_a_formula_is_copied_as_written(source, crowded, tmp_path):
    source["A1"] = 2
    source["B1"] = "=A1*3"

    copy_sheet(source, into=crowded, title="Rates")

    assert _saved(crowded, tmp_path)["Rates"]["B1"].value == "=A1*3"


def test_a_formula_naming_another_sheet_is_refused(source, crowded):
    source["B2"] = "=SUM(Lookup!A1:A3)"

    with pytest.raises(ValueError, match=r"naming 'Lookup' \(first at B2\)"):
        copy_sheet(source, into=crowded, title="Rates")


def test_a_formula_naming_a_sheet_with_a_space_is_refused_under_that_name(source, crowded):
    source["B2"] = "='My Sheet'!A1"

    with pytest.raises(ValueError, match="naming 'My Sheet'"):
        copy_sheet(source, into=crowded, title="Rates")


def test_text_holding_an_exclamation_mark_is_not_read_as_a_sheet_name(source, crowded, tmp_path):
    """The scan reads the formula's tokens, so a string inside one names nothing."""
    source["A1"] = 1
    source["B1"] = '=IF(A1>0,"Yes!","No")'

    copy_sheet(source, into=crowded, title="Rates")

    assert _saved(crowded, tmp_path)["Rates"]["B1"].value == '=IF(A1>0,"Yes!","No")'


def test_a_formula_naming_another_sheet_is_copied_when_unsupported_is_skipped(
    source, crowded, tmp_path
):
    source["B2"] = "=SUM(Lookup!A1:A3)"

    copy_sheet(source, into=crowded, title="Rates", unsupported="skip")

    assert _saved(crowded, tmp_path)["Rates"]["B2"].value == "=SUM(Lookup!A1:A3)"


def test_values_mode_writes_the_calculated_number_and_no_formula(crowded, tmp_path):
    path = tmp_path / "excel.xlsx"
    _write_with_cached_values(path)

    copy_sheet(path, into=crowded, sheet="Rates", formulas="values", title="Rates")

    copied = _saved(crowded, tmp_path, "out.xlsx")["Rates"]
    assert copied["B1"].value == 60
    assert copied["B2"].value == 20


def test_values_mode_refuses_a_file_whose_formulas_were_never_calculated(source, crowded, tmp_path):
    """openpyxl writes an empty space for every formula, so a file it saved has none."""
    source["A1"] = 10
    source["B1"] = "=A1*2"
    path = tmp_path / "script-written.xlsx"
    source.parent.save(path)

    with pytest.raises(ValueError, match="no calculated numbers to copy: B1"):
        copy_sheet(path, into=crowded, formulas="values", title="Rates")


def test_values_mode_refuses_a_worksheet_opened_without_data_only(source, crowded):
    with pytest.raises(ValueError, match="needs the calculated numbers"):
        copy_sheet(source, into=crowded, formulas="values", title="Rates")


def test_keep_mode_refuses_a_worksheet_opened_with_data_only(source, crowded, tmp_path):
    source["A1"] = 1
    path = tmp_path / "book.xlsx"
    source.parent.save(path)
    calculated = load_workbook(path, data_only=True)["Rates"]

    with pytest.raises(ValueError, match="needs the formulas"):
        copy_sheet(calculated, into=crowded, title="Rates")


def _write_with_cached_values(path, results=None):
    """A file shaped the way Excel leaves one: every formula beside its last result.

    openpyxl writes an empty space in place of every result, so a file it saved
    cannot stand in for one Excel saved. ``results`` maps a formula to the text
    Excel would have left under it; an empty string is what a formula that came
    out blank leaves, and is not the same as nothing at all.
    """
    import re
    import zipfile

    results = {"SUM(A1:A3)": "60", "A1*2": "20"} if results is None else results
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Rates"
    worksheet["A1"], worksheet["A2"], worksheet["A3"] = 10, 20, 30
    for offset, formula in enumerate(results, start=1):
        worksheet.cell(row=offset, column=2, value=f"={formula}")
    workbook.save(path)

    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    sheet = parts["xl/worksheets/sheet1.xml"].decode()
    for formula, result in results.items():
        pattern = f"(<f>{re.escape(formula)}</f>)(<v></v>)?"
        sheet = re.sub(pattern, rf"\g<1><v>{result}</v>", sheet)
    parts["xl/worksheets/sheet1.xml"] = sheet.encode()
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, content in parts.items():
            archive.writestr(name, content)
    return path


# --- what the sheet cannot bring with it -------------------------------------


def test_conditional_formatting_is_refused(source, crowded):
    source.conditional_formatting.add("A1:A5", CellIsRule(operator="greaterThan", formula=["3"]))

    with pytest.raises(ValueError, match="conditional formatting"):
        copy_sheet(source, into=crowded, title="Rates")


def test_data_validation_is_refused(source, crowded):
    source.add_data_validation(DataValidation(type="list", formula1='"a,b,c"'))

    with pytest.raises(ValueError, match="data validation"):
        copy_sheet(source, into=crowded, title="Rates")


def test_a_table_is_refused(source, crowded):
    source["A1"], source["B1"] = "Month", "Sales"
    source["A2"], source["B2"] = "Jan", 1
    source.add_table(Table(displayName="Sales", ref="A1:B2"))

    with pytest.raises(ValueError, match="tables"):
        copy_sheet(source, into=crowded, title="Rates")


def test_an_autofilter_is_refused(source, crowded):
    source["A1"] = "Month"
    source.auto_filter.ref = "A1:B9"

    with pytest.raises(ValueError, match="autofilter over A1:B9"):
        copy_sheet(source, into=crowded, title="Rates")


def test_a_comment_is_refused(source, crowded):
    source["A1"] = "noted"
    source["A1"].comment = Comment("look here", "Emily")

    with pytest.raises(ValueError, match="comments"):
        copy_sheet(source, into=crowded, title="Rates")


def test_everything_refused_is_named_in_one_message(source, crowded):
    source["A1"] = "Month"
    source.auto_filter.ref = "A1:B9"
    source.conditional_formatting.add("A1:A5", CellIsRule(operator="greaterThan", formula=["3"]))

    with pytest.raises(ValueError) as refusal:
        copy_sheet(source, into=crowded, title="Rates")

    assert "conditional formatting" in str(refusal.value)
    assert "autofilter" in str(refusal.value)


def test_skipping_copies_the_cells_and_leaves_the_rest(source, crowded, tmp_path):
    source["A1"] = "kept"
    source["A1"].font = Font(bold=True)
    source.auto_filter.ref = "A1:B9"

    copy_sheet(source, into=crowded, title="Rates", unsupported="skip")

    copied = _saved(crowded, tmp_path)["Rates"]
    assert copied["A1"].value == "kept"
    assert copied["A1"].font.b is True
    assert copied.auto_filter.ref is None


# --- naming and placing the new sheet ----------------------------------------


def test_the_new_sheet_takes_the_source_name_when_no_title_is_given(source, crowded):
    source["A1"] = 1

    assert copy_sheet(source, into=crowded).title == "Rates"


def test_a_title_the_destination_already_uses_is_refused(source, crowded):
    source["A1"] = 1

    with pytest.raises(ValueError, match="already has a sheet named 'Decoy'"):
        copy_sheet(source, into=crowded, title="Decoy")


def test_a_title_past_thirty_one_characters_is_refused(source, crowded):
    with pytest.raises(ValueError, match="at most 31 characters"):
        copy_sheet(source, into=crowded, title="x" * 32)


@pytest.mark.parametrize("character", ["[", "]", ":", "*", "?", "/", "\\"])
def test_a_title_holding_a_character_excel_forbids_is_refused(source, crowded, character):
    with pytest.raises(ValueError, match="cannot hold"):
        copy_sheet(source, into=crowded, title=f"Rates{character}2026")


def test_an_empty_title_is_refused(source, crowded):
    with pytest.raises(ValueError, match="cannot be empty"):
        copy_sheet(source, into=crowded, title="")


def test_the_sheet_goes_where_the_index_says(source, crowded):
    source["A1"] = 1

    copy_sheet(source, into=crowded, title="Rates", index=0)

    assert crowded.sheetnames == ["Rates", "Decoy"]


def test_inserting_at_the_front_leaves_the_destination_opening_where_it_did(
    source, crowded, tmp_path
):
    """The active sheet is remembered as a position, so inserting before it moves it."""
    source["A1"] = 1

    copy_sheet(source, into=crowded, title="Rates", index=0)

    assert _saved(crowded, tmp_path).active.title == "Decoy"


# --- rows, columns and merges ------------------------------------------------


def test_a_row_height_survives_the_copy(source, crowded, tmp_path):
    source["A1"] = 1
    source.row_dimensions[1].height = 33

    copy_sheet(source, into=crowded, title="Rates")

    assert _saved(crowded, tmp_path)["Rates"].row_dimensions[1].height == 33


def test_a_column_width_survives_the_copy(source, crowded, tmp_path):
    source["A1"] = 1
    source.column_dimensions["B"].width = 22

    copy_sheet(source, into=crowded, title="Rates")

    assert _saved(crowded, tmp_path)["Rates"].column_dimensions["B"].width == 22


def test_a_width_set_over_several_columns_still_covers_them_all(source, crowded, tmp_path):
    """An entry written over F to I is read back as F alone without its span."""
    source["A1"] = 1
    column = source.column_dimensions["F"]
    column.min, column.max, column.width = 6, 9, 12.75

    copy_sheet(source, into=crowded, title="Rates")

    copied = _saved(crowded, tmp_path)["Rates"].column_dimensions["F"]
    assert (copied.min, copied.max, copied.width) == (6, 9, 12.75)


def test_a_hidden_row_and_a_hidden_column_stay_hidden(source, crowded, tmp_path):
    source["A1"] = 1
    source.row_dimensions[2].hidden = True
    source.column_dimensions["C"].hidden = True

    copy_sheet(source, into=crowded, title="Rates")

    copied = _saved(crowded, tmp_path)["Rates"]
    assert copied.row_dimensions[2].hidden is True
    assert copied.column_dimensions["C"].hidden is True


def test_a_style_set_on_a_whole_row_is_rebuilt_rather_than_indexed(source, crowded, tmp_path):
    """A row's style is a second index into the same tables, and fails the same way."""
    source["A1"] = 1
    source.row_dimensions[5].font = Font(name="Rockwell", size=20, bold=True)

    copy_sheet(source, into=crowded, title="Rates")

    copied = _saved(crowded, tmp_path)["Rates"].row_dimensions[5]
    assert copied.font.name == "Rockwell"
    assert copied.font.sz == 20


def test_a_style_set_on_a_whole_column_is_rebuilt_rather_than_indexed(source, crowded, tmp_path):
    source["A1"] = 1
    source.column_dimensions["D"].fill = PatternFill("solid", start_color="FFCDE5BE")

    copy_sheet(source, into=crowded, title="Rates")

    copied = _saved(crowded, tmp_path)["Rates"].column_dimensions["D"]
    assert copied.fill.fgColor.rgb == "FFCDE5BE"


def test_the_default_row_height_survives_the_copy(source, crowded, tmp_path):
    source["A1"] = 1
    source.sheet_format.defaultRowHeight = 18.5

    copy_sheet(source, into=crowded, title="Rates")

    assert _saved(crowded, tmp_path)["Rates"].sheet_format.defaultRowHeight == 18.5


def test_a_merged_range_arrives_merged_and_keeps_its_value(source, crowded, tmp_path):
    source.merge_cells("A4:C4")
    source["A4"] = "merged"

    copy_sheet(source, into=crowded, title="Rates")

    copied = _saved(crowded, tmp_path)["Rates"]
    assert [str(cells) for cells in copied.merged_cells.ranges] == ["A4:C4"]
    assert copied["A4"].value == "merged"


# --- how the sheet opens -----------------------------------------------------


def test_frozen_panes_survive_the_copy(source, crowded, tmp_path):
    source["A1"] = 1
    source.freeze_panes = "B2"

    copy_sheet(source, into=crowded, title="Rates")

    assert _saved(crowded, tmp_path)["Rates"].freeze_panes == "B2"


def test_hidden_gridlines_survive_the_copy(source, crowded, tmp_path):
    source["A1"] = 1
    source.sheet_view.showGridLines = False

    copy_sheet(source, into=crowded, title="Rates")

    assert _saved(crowded, tmp_path)["Rates"].sheet_view.showGridLines is False


def test_the_zoom_level_survives_the_copy(source, crowded, tmp_path):
    source["A1"] = 1
    source.sheet_view.zoomScale = 85

    copy_sheet(source, into=crowded, title="Rates")

    assert _saved(crowded, tmp_path)["Rates"].sheet_view.zoomScale == 85


def test_a_tab_color_survives_the_copy(source, crowded, tmp_path):
    source["A1"] = 1
    source.sheet_properties.tabColor = "FF1D3557"

    copy_sheet(source, into=crowded, title="Rates")

    assert _saved(crowded, tmp_path)["Rates"].sheet_properties.tabColor.rgb == "FF1D3557"


def test_a_hidden_sheet_arrives_hidden(source, crowded, tmp_path):
    source["A1"] = 1
    source.sheet_state = "hidden"

    copy_sheet(source, into=crowded, title="Rates")

    assert _saved(crowded, tmp_path)["Rates"].sheet_state == "hidden"


def test_the_copy_does_not_claim_the_selected_tab(source, crowded, tmp_path):
    """Two selected tabs are read by Excel as a group, where one edit changes both."""
    source["A1"] = 1
    source.sheet_view.tabSelected = True
    crowded["Decoy"].sheet_view.tabSelected = True

    copy_sheet(source, into=crowded, title="Rates")

    written = _saved(crowded, tmp_path)
    selected = [name for name in written.sheetnames if written[name].sheet_view.tabSelected]
    assert selected == ["Decoy"]


# --- the theme belongs to the destination ------------------------------------


def test_a_theme_color_is_left_as_a_theme_color(source, crowded, tmp_path):
    """Kept as the slot number, so the destination's theme decides what it shows."""
    source["A1"] = "themed"
    source["A1"].font = Font(color=Color(theme=4, tint=0.0))

    copy_sheet(source, into=crowded, title="Rates")

    copied = _saved(crowded, tmp_path)["Rates"]["A1"]
    assert copied.font.color.type == "theme"
    assert copied.font.color.theme == 4


def test_the_destination_keeps_its_own_theme(source, crowded, tmp_path):
    """The source's theme is what would repaint the destination's own cells.

    Asserted on the theme rather than on a cell, because a cell only moves if the
    theme does, and the theme is the thing the decision is about. The source is
    read back from a file so that it has a theme of its own to bring over.
    """
    source["A1"] = "themed"
    source["A1"].font = Font(color=Color(theme=4))
    path = tmp_path / "themed.xlsx"
    source.parent.save(path)
    opened = load_workbook(path)["Rates"]
    assert opened.parent.loaded_theme, "the source should have a theme to bring over"

    copy_sheet(opened, into=crowded, title="Rates")

    assert crowded.loaded_theme is None


# --- the source is read, not written -----------------------------------------


def test_the_source_workbook_is_unchanged_by_the_copy(source, crowded, tmp_path):
    source["A1"] = "styled"
    source["A1"].font = Font(name="Georgia", size=18, bold=True)
    source.merge_cells("A4:C4")
    source.row_dimensions[1].height = 33
    before = _parts(source.parent, tmp_path / "before.xlsx")

    copy_sheet(source, into=crowded, title="Rates")

    assert _parts(source.parent, tmp_path / "after.xlsx") == before


def test_the_source_sheet_keeps_its_own_name(source, crowded):
    source["A1"] = 1

    copy_sheet(source, into=crowded, title="Renamed")

    assert source.title == "Rates"


# --- reading the source from a file ------------------------------------------


def test_a_filename_is_read_without_the_caller_opening_it(crowded, tmp_path):
    workbook = Workbook()
    workbook.active.title = "Rates"
    workbook.active["A1"] = "from a file"
    workbook.active["A1"].font = Font(name="Georgia", size=18)
    path = tmp_path / "client.xlsx"
    workbook.save(path)

    copy_sheet(path, into=crowded, title="Rates")

    copied = _saved(crowded, tmp_path, "out.xlsx")["Rates"]["A1"]
    assert copied.value == "from a file"
    assert copied.font.name == "Georgia"


def test_a_named_sheet_is_taken_from_a_file_of_several(crowded, tmp_path):
    workbook = Workbook()
    workbook.active.title = "First"
    workbook.create_sheet("Second")["A1"] = "wanted"
    path = tmp_path / "client.xlsx"
    workbook.save(path)

    copy_sheet(path, into=crowded, sheet="Second", title="Rates")

    assert _saved(crowded, tmp_path, "out.xlsx")["Rates"]["A1"].value == "wanted"


def test_a_sheet_the_file_does_not_have_is_refused_with_the_ones_it_does(crowded, tmp_path):
    workbook = Workbook()
    workbook.active.title = "First"
    path = tmp_path / "client.xlsx"
    workbook.save(path)

    with pytest.raises(ValueError, match="has no sheet named 'Missing'.*'First'"):
        copy_sheet(path, into=crowded, sheet="Missing", title="Rates")


def test_naming_a_sheet_beside_a_worksheet_is_refused(source, crowded):
    with pytest.raises(TypeError, match="means nothing beside a worksheet"):
        copy_sheet(source, into=crowded, sheet="Rates", title="Rates")


# --- the arguments themselves ------------------------------------------------


def test_a_workbook_is_required_as_the_destination(source):
    with pytest.raises(TypeError, match="into expects a Workbook"):
        copy_sheet(source, into=Workbook().active)


def test_a_worksheet_or_a_filename_is_required_as_the_source(crowded):
    with pytest.raises(TypeError, match="source expects a Worksheet or a filename"):
        copy_sheet(Workbook(), into=crowded)


@pytest.mark.parametrize("given", ["Keep", "formula", "", None])
def test_an_unknown_formulas_choice_is_refused(source, crowded, given):
    with pytest.raises(ValueError, match="formulas must be"):
        copy_sheet(source, into=crowded, formulas=given)


@pytest.mark.parametrize("given", ["warn", "ignore", ""])
def test_an_unknown_unsupported_choice_is_refused(source, crowded, given):
    with pytest.raises(ValueError, match="unsupported must be"):
        copy_sheet(source, into=crowded, unsupported=given)


# --- fitting in with the rest of the package ---------------------------------


def test_the_new_sheet_can_be_formatted_by_the_toolkit(source, crowded, tmp_path):
    source["A1"] = "styled"

    WorksheetToolkit(copy_sheet(source, into=crowded, title="Rates")).set_font(
        cells="A1", bold=True
    )

    assert _saved(crowded, tmp_path)["Rates"]["A1"].font.b is True


def test_a_sheet_can_be_copied_inside_one_workbook(source, tmp_path):
    source["A1"] = "styled"
    source["A1"].font = Font(name="Georgia", size=18)

    copy_sheet(source, into=source.parent, title="Rates copy")

    written = _saved(source.parent, tmp_path)
    assert written.sheetnames == ["Rates", "Rates copy"]
    assert written["Rates copy"]["A1"].font.name == "Georgia"


# --- what a formula names beyond its own sheet -------------------------------


def test_a_formula_using_a_defined_name_is_refused(source, crowded):
    """A defined name is workbook-scoped exactly as a sheet name is."""
    source.parent.defined_names.add(DefinedName("TaxRate", attr_text="Rates!$A$1"))
    source["A1"] = 0.2
    source["B2"] = "=A1*TaxRate"

    with pytest.raises(ValueError, match=r"naming 'TaxRate' \(first at B2\)"):
        copy_sheet(source, into=crowded, title="Rates")


def test_a_formula_naming_a_table_is_refused(source, crowded):
    """A table is named workbook-wide too, and the name goes with the table."""
    source["B2"] = "=SUM(Sales[Amount])"

    with pytest.raises(ValueError, match="naming 'Sales"):
        copy_sheet(source, into=crowded, title="Rates")


def test_a_formula_naming_another_workbook_is_refused(source, crowded):
    source["B2"] = "=[1]Sheet1!A1"

    with pytest.raises(ValueError, match="naming"):
        copy_sheet(source, into=crowded, title="Rates")


def test_an_array_formula_naming_another_sheet_is_refused(source, crowded):
    """Its value is an object rather than a string, so it is easily passed over."""
    source["B2"] = ArrayFormula(ref="B2", text="=SUM(Lookup!A1:A3)")

    with pytest.raises(ValueError, match=r"naming 'Lookup' \(first at B2\)"):
        copy_sheet(source, into=crowded, title="Rates")


@pytest.mark.parametrize(
    "formula",
    ["=A1*2", "=SUM($A$1:$B$9)", "=IF(A1,TRUE,FALSE)", "=SUM(A:A)", "=SUM(1:1)"],
)
def test_a_formula_naming_only_its_own_sheet_is_copied(source, crowded, tmp_path, formula):
    """The scan must not read an ordinary reference as a name from somewhere else."""
    source["A1"] = 1
    source["B2"] = formula

    copy_sheet(source, into=crowded, title="Rates")

    assert _saved(crowded, tmp_path)["Rates"]["B2"].value == formula


def test_an_array_formula_is_not_shared_with_the_source(source, crowded):
    """Assigning the object itself would put one formula in two workbooks."""
    source["B2"] = ArrayFormula(ref="B2", text="=SUM(A1:A3)")

    copied = copy_sheet(source, into=crowded, title="Rates", unsupported="skip")
    copied["B2"].value.text = "=SUM(Z1:Z9)"

    assert source["B2"].value.text == "=SUM(A1:A3)"


# --- more that the sheet cannot bring with it --------------------------------


def test_a_data_table_formula_is_refused(source, crowded):
    """There is no formula text on one of these, so what it reaches cannot be read."""
    source["B2"] = DataTableFormula(ref="B2", r1="A1")

    with pytest.raises(ValueError, match=r"data table formulas \(first at B2\)"):
        copy_sheet(source, into=crowded, title="Rates")


def test_a_hyperlink_is_refused(source, crowded):
    source["A1"] = "openpyxl docs"
    source["A1"].hyperlink = "https://openpyxl.readthedocs.io"

    with pytest.raises(ValueError, match=r"hyperlinks \(first at A1\)"):
        copy_sheet(source, into=crowded, title="Rates")


def test_sheet_protection_is_refused(source, crowded):
    source["A1"] = 1
    source.protection.sheet = True

    with pytest.raises(ValueError, match="sheet protection"):
        copy_sheet(source, into=crowded, title="Rates")


def test_a_print_area_is_refused(source, crowded):
    source["A1"] = 1
    source.print_area = "A1:D10"

    with pytest.raises(ValueError, match="print area"):
        copy_sheet(source, into=crowded, title="Rates")


def test_print_titles_are_refused(source, crowded):
    source["A1"] = 1
    source.print_title_rows = "1:1"

    with pytest.raises(ValueError, match="print titles"):
        copy_sheet(source, into=crowded, title="Rates")


def test_a_chart_is_refused(source, crowded):
    source["A1"], source["A2"] = 1, 2
    chart = BarChart()
    chart.add_data(Reference(source, min_col=1, min_row=1, max_row=2))
    source.add_chart(chart, "C1")

    with pytest.raises(ValueError, match="charts"):
        copy_sheet(source, into=crowded, title="Rates")


def test_an_image_is_refused(source, crowded):
    """Stood in for rather than built: openpyxl needs Pillow to make a real one.

    What this pins is that the sheet's pictures are counted at all. Without
    Pillow installed the list is empty on every sheet read from a file, so a
    refusal written against it would otherwise never be exercised anywhere.
    """
    source["A1"] = 1
    source._images.append(object())

    with pytest.raises(ValueError, match="images"):
        copy_sheet(source, into=crowded, title="Rates")


def test_a_pivot_table_is_refused(source, crowded):
    """Stood in for as the picture above is: a real one needs a cache and a source."""
    source["A1"] = 1
    source._pivots.append(object())

    with pytest.raises(ValueError, match="pivot tables"):
        copy_sheet(source, into=crowded, title="Rates")


def test_skipping_leaves_a_formula_naming_another_sheet_as_it_stands(source, crowded, tmp_path):
    """Said plainly in the message, because skip drops the rest and not this."""
    source["B2"] = "=SUM(Lookup!A1:A3)"

    with pytest.raises(ValueError) as refusal:
        copy_sheet(source, into=crowded, title="Rates")
    copy_sheet(source, into=crowded, title="Rates", unsupported="skip")

    assert "copies such a formula as it stands" in str(refusal.value)
    assert _saved(crowded, tmp_path)["Rates"]["B2"].value == "=SUM(Lookup!A1:A3)"


# --- the edges of the grid and of a name -------------------------------------


def test_a_cell_past_the_last_column_is_refused(source, crowded):
    """openpyxl creates and writes one; only Excel refuses the file."""
    source.cell(row=1, column=16385, value="too far")

    with pytest.raises(ValueError, match="outside Excel's grid"):
        copy_sheet(source, into=crowded, title="Rates")


def test_a_row_sized_past_the_last_row_is_refused(source, crowded):
    """A row can be given a height without being given a cell, and is written out."""
    source["A1"] = 1
    source.row_dimensions[1048577].height = 20

    with pytest.raises(ValueError, match="outside Excel's grid"):
        copy_sheet(source, into=crowded, title="Rates")


def test_a_title_clashing_only_in_case_is_refused(source, crowded):
    """create_sheet de-duplicates case-blind, so this would be renamed in silence."""
    source["A1"] = 1

    with pytest.raises(ValueError, match="already has a sheet named 'Decoy'"):
        copy_sheet(source, into=crowded, title="decoy")


def test_a_title_of_exactly_thirty_one_characters_is_taken(source, crowded):
    """The other side of the limit, so that an off-by-one is caught either way."""
    source["A1"] = 1

    assert copy_sheet(source, into=crowded, title="x" * 31).title == "x" * 31


def test_a_title_that_is_not_a_string_is_refused(source, crowded):
    with pytest.raises(TypeError, match="title expects a string"):
        copy_sheet(source, into=crowded, title=7)


def test_a_write_only_workbook_is_refused_as_the_destination(source):
    """Its sheets are appended to and never revisited, so a copy cannot be written."""
    source["A1"] = 1

    with pytest.raises(TypeError, match="cannot be a write-only workbook"):
        copy_sheet(source, into=Workbook(write_only=True), title="Rates")


# --- more of what comes across ------------------------------------------------


def test_text_marked_as_text_keeps_that_mark(source, crowded, tmp_path):
    """The leading apostrophe is part of the style row, not of the five objects."""
    source["A1"] = "00123"
    source["A1"].quotePrefix = True

    copy_sheet(source, into=crowded, title="Rates")

    assert _saved(crowded, tmp_path)["Rates"]["A1"].quotePrefix is True


def test_the_tab_color_is_not_shared_with_the_source(source, crowded):
    source["A1"] = 1
    source.sheet_properties.tabColor = "FF1D3557"

    copied = copy_sheet(source, into=crowded, title="Rates")
    # Changed through the object rather than replaced, which is what one shared
    # between the two workbooks would show and a reassignment would not.
    source.sheet_properties.tabColor.rgb = "00FF0000"

    assert copied.sheet_properties.tabColor.rgb == "FF1D3557"


def test_an_outline_level_survives_the_copy(source, crowded, tmp_path):
    source["A1"] = 1
    source.row_dimensions[2].outlineLevel = 2
    source.column_dimensions["B"].outlineLevel = 1

    copy_sheet(source, into=crowded, title="Rates")

    copied = _saved(crowded, tmp_path)["Rates"]
    assert copied.row_dimensions[2].outlineLevel == 2
    assert copied.column_dimensions["B"].outlineLevel == 1


def test_a_column_marked_for_best_fit_stays_marked(source, crowded, tmp_path):
    source["A1"] = 1
    source.column_dimensions["C"].bestFit = True
    source.column_dimensions["C"].width = 14

    copy_sheet(source, into=crowded, title="Rates")

    assert _saved(crowded, tmp_path)["Rates"].column_dimensions["C"].bestFit is True


def test_the_default_column_width_survives_the_copy(source, crowded, tmp_path):
    source["A1"] = 1
    source.sheet_format.defaultColWidth = 11.25

    copy_sheet(source, into=crowded, title="Rates")

    assert _saved(crowded, tmp_path)["Rates"].sheet_format.defaultColWidth == 11.25


def test_a_right_to_left_sheet_arrives_right_to_left(source, crowded, tmp_path):
    source["A1"] = 1
    source.sheet_view.rightToLeft = True

    copy_sheet(source, into=crowded, title="Rates")

    assert _saved(crowded, tmp_path)["Rates"].sheet_view.rightToLeft is True


def test_hidden_row_and_column_headers_stay_hidden(source, crowded, tmp_path):
    source["A1"] = 1
    source.sheet_view.showRowColHeaders = False

    copy_sheet(source, into=crowded, title="Rates")

    assert _saved(crowded, tmp_path)["Rates"].sheet_view.showRowColHeaders is False


# --- the calculated numbers, and when there are none -------------------------


def test_values_mode_takes_a_file_where_one_formula_came_out_blank(crowded, tmp_path):
    """A blank result is a result. Only a file with none at all is the broken case."""
    path = tmp_path / "excel.xlsx"
    _write_with_cached_values(path, {"SUM(A1:A3)": "60", 'IF(A1>100,A1,"")': ""})

    copy_sheet(path, into=crowded, sheet="Rates", formulas="values", title="Rates")

    copied = _saved(crowded, tmp_path, "out.xlsx")["Rates"]
    assert copied["B1"].value == 60
    assert copied["B2"].value is None
