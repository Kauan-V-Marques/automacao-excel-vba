"""Excel monthly sales report automation.

The VBA modules in ``vba/`` run inside Excel. This package contains:

* :mod:`excel_report.synthetic` - deterministic synthetic sales data;
* :mod:`excel_report.workbook_builder` - builds the sample workbook with openpyxl;
* :mod:`excel_report.consolidate` - a Python port of the VBA consolidation,
  validation and summary logic, so the behaviour can be tested in CI.
"""

__version__ = "1.0.0"
