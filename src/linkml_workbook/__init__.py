"""Generate fill-in Excel workbooks from a LinkML model and convert them back to data."""

from linkml_workbook.converter import read_rows
from linkml_workbook.generator import build_workbook

__all__ = ["build_workbook", "read_rows"]
