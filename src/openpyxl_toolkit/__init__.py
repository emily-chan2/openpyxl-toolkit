"""Chainable formatting helpers for openpyxl worksheets.

The public surface is :class:`WorksheetToolkit`, which wraps a single
``openpyxl`` worksheet and merges style changes into whatever formatting the
cell already carries, rather than replacing it wholesale. :func:`column_letter`
and :func:`column_index` convert between the two ways of naming a column.
:func:`copy_sheet` copies a worksheet into another workbook, which openpyxl
itself refuses to do.
"""

from .columns import column_index, column_letter
from .sheets import copy_sheet
from .worksheet_toolkit import WorksheetToolkit

__all__ = ["WorksheetToolkit", "column_index", "column_letter", "copy_sheet"]
__version__ = "0.6.0"
