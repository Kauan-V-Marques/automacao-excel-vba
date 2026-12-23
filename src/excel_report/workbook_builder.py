"""Build the sample workbook with openpyxl.

Sheets created (in order):

* ``README``       - how to use the workbook and import the VBA modules
* ``Config``       - settings exposed as named ranges (``cfgMaxDiscount``, ``ValidRegions``...)
* ``2026-01`` ...  - one raw sheet per month, with formulas, data validation and
  conditional formatting that highlights rule violations as you type
* ``Consolidated`` / ``Issues`` / ``Summary`` - the same output the VBA macro
  ``RunMonthlyReport`` produces, pre-filled here by the Python port
* ``Dashboard``    - a named Excel table (``tblRegionMonth``) driven by
  SUMPRODUCT formulas over ``Consolidated``, KPI cells and two charts

openpyxl cannot write VBA, so the file is saved as ``.xlsx``. Import the
``vba/`` modules and save as ``.xlsm`` to get the macro-enabled version.
"""

from __future__ import annotations

from collections.abc import Mapping, Sequence
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import ColorScaleRule, DataBarRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.worksheet import Worksheet

from .consolidate import (
    CONSOLIDATED_HEADERS,
    ISSUE_HEADERS,
    RAW_HEADERS,
    ConsolidationResult,
    ReportConfig,
    Summary,
    consolidate,
    summarize,
)
from .synthetic import MAX_DISCOUNT, REGIONS, SaleRow

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(bold=True, color="FFFFFF")
TITLE_FONT = Font(bold=True, size=14, color="1F4E78")
THIN = Side(style="thin", color="BFBFBF")
RED_FILL = PatternFill("solid", fgColor="F8CBAD")
ORANGE_FILL = PatternFill("solid", fgColor="FCE4D6")
YELLOW_FILL = PatternFill("solid", fgColor="FFF2CC")
MONEY = "#,##0.00"
MAX_ROWS = 10000  # range size used by the dashboard formulas

DEFAULT_CONFIG = ReportConfig(
    valid_regions=REGIONS,
    max_discount=MAX_DISCOUNT,
    recipients="sales-managers@example.com; finance@example.com",
    report_title="Monthly Sales Report - H1 2026",
)

README_LINES = (
    "Monthly sales report - sample workbook (synthetic data)",
    "",
    "1. Each month has its own sheet named YYYY-MM. Paste new lines below the header.",
    "2. Cells that break a rule are highlighted while you type (conditional formatting).",
    "3. Alt+F11 > File > Import File... and import every .bas/.cls file from the vba/ folder.",
    "4. Save as .xlsm, then run the macro RunMonthlyReport (Alt+F8).",
    "5. The macro rebuilds Consolidated, Issues and Summary, exports Summary to PDF",
    "   and prepares the e-mail (stub: logs to the Immediate window by default).",
    "",
    "Settings live on the Config sheet as named ranges. All names and values are fictional.",
)


def _style_header(ws: Worksheet, n_cols: int, row: int = 1) -> None:
    for col in range(1, n_cols + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = Border(bottom=THIN)


def _set_widths(ws: Worksheet, widths: Sequence[int]) -> None:
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def _add_name(wb: Workbook, name: str, ref: str) -> None:
    wb.defined_names[name] = DefinedName(name, attr_text=ref)


def _write_readme(wb: Workbook) -> None:
    ws = wb.active
    ws.title = "README"
    for i, line in enumerate(README_LINES, start=1):
        ws.cell(row=i, column=1, value=line)
    ws["A1"].font = TITLE_FONT
    ws.column_dimensions["A"].width = 95


def _write_config(wb: Workbook, config: ReportConfig) -> None:
    ws = wb.create_sheet("Config")
    ws.append(["Setting", "Value", "", "ValidRegions"])
    settings = [
        ("MaxDiscount", config.max_discount, "cfgMaxDiscount"),
        ("ReportRecipients", config.recipients, "cfgRecipients"),
        ("OutputFolder", "", "cfgOutputFolder"),
        ("ReportTitle", config.report_title, "cfgReportTitle"),
    ]
    for i, (label, value, name) in enumerate(settings, start=2):
        ws.cell(row=i, column=1, value=label)
        ws.cell(row=i, column=2, value=value)
        _add_name(wb, name, f"Config!$B${i}")
    ws["B2"].number_format = "0%"
    for i, region in enumerate(config.valid_regions, start=2):
        ws.cell(row=i, column=4, value=region)
    last = 1 + len(config.valid_regions)
    _add_name(wb, "ValidRegions", f"Config!$D$2:$D${last}")
    _style_header(ws, 4)
    ws["C1"].fill = PatternFill(fill_type=None)
    ws.cell(row=7, column=1, value="OutputFolder blank = same folder as the workbook.")
    ws["A7"].font = Font(italic=True, color="808080")
    _set_widths(ws, [20, 48, 4, 16])


def _write_month_sheet(wb: Workbook, month: str, rows: Sequence[SaleRow]) -> None:
    ws = wb.create_sheet(month)
    ws.append(list(RAW_HEADERS))
    for r, row in enumerate(rows, start=2):
        ws.append(
            [
                row.sale_date,
                row.invoice_id,
                row.region,
                row.sales_rep,
                row.product,
                row.category,
                row.quantity,
                row.unit_price,
                row.discount,
                f"=IF(AND(ISNUMBER(G{r}),ISNUMBER(H{r}),ISNUMBER(I{r})),"
                f'ROUND(G{r}*H{r}*(1-I{r}),2),"")',
            ]
        )
        ws.cell(row=r, column=1).number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=8).number_format = MONEY
        ws.cell(row=r, column=9).number_format = "0%"
        ws.cell(row=r, column=10).number_format = MONEY
    _style_header(ws, len(RAW_HEADERS))
    _set_widths(ws, [12, 17, 12, 16, 24, 13, 10, 11, 10, 12])
    ws.freeze_panes = "A2"
    last = max(len(rows) + 1, 2)
    ws.auto_filter.ref = f"A1:J{last}"

    # Input validation for new lines (rows 2..500).
    dv_region = DataValidation(type="list", formula1="=ValidRegions", allow_blank=False)
    dv_region.error = "Choose a region from the Config sheet list."
    dv_region.errorTitle = "Invalid region"
    dv_qty = DataValidation(type="whole", operator="greaterThan", formula1="0")
    dv_qty.error = "Quantity must be a positive whole number."
    dv_disc = DataValidation(type="decimal", operator="between", formula1="0", formula2="1")
    dv_disc.error = "Discount must be between 0% and 100%."
    for dv, col in ((dv_region, "C"), (dv_qty, "G"), (dv_disc, "I")):
        dv.showErrorMessage = True
        ws.add_data_validation(dv)
        dv.add(f"{col}2:{col}500")

    # Highlight existing violations (data validation does not flag pasted values).
    rng = "A2:J500"
    ws.conditional_formatting.add(
        rng, FormulaRule(formula=['AND($B2<>"",$I2>cfgMaxDiscount)'], fill=RED_FILL)
    )
    ws.conditional_formatting.add(
        rng, FormulaRule(formula=['AND($B2<>"",OR($G2<=0,$H2<=0))'], fill=ORANGE_FILL)
    )
    ws.conditional_formatting.add(
        rng,
        FormulaRule(formula=['AND($B2<>"",ISERROR(MATCH($C2,ValidRegions,0)))'], fill=YELLOW_FILL),
    )


def write_output_sheets(wb: Workbook, result: ConsolidationResult, summary: Summary) -> None:
    """Write Consolidated / Issues / Summary exactly like the VBA macro does.

    Existing sheets are cleared (not deleted) so formulas that point at them,
    such as the Dashboard table, keep working - the VBA does the same.
    """

    def fresh(name: str) -> Worksheet:
        if name in wb.sheetnames:
            ws = wb[name]
            ws.delete_rows(1, ws.max_row)
            return ws
        return wb.create_sheet(name)

    ws = fresh("Consolidated")
    ws.append(list(CONSOLIDATED_HEADERS))
    for rec in result.records:
        ws.append(
            [
                rec.source_sheet,
                rec.source_row,
                rec.sale_date,
                rec.invoice_id,
                rec.region,
                rec.sales_rep,
                rec.product,
                rec.category,
                rec.quantity,
                rec.unit_price,
                rec.discount,
                rec.net_total,
            ]
        )
    for row in ws.iter_rows(min_row=2, min_col=3, max_col=3):
        row[0].number_format = "yyyy-mm-dd"
    _style_header(ws, len(CONSOLIDATED_HEADERS))
    _set_widths(ws, [12, 10, 12, 17, 12, 16, 24, 13, 10, 11, 10, 12])
    ws.freeze_panes = "A2"

    ws = fresh("Issues")
    ws.append(list(ISSUE_HEADERS))
    for issue in result.issues:
        ws.append(
            [issue.sheet, issue.row, issue.invoice_id, issue.field, issue.severity, issue.message]
        )
    _style_header(ws, len(ISSUE_HEADERS))
    _set_widths(ws, [10, 6, 17, 11, 10, 60])
    if result.issues:
        ref = f"A2:F{len(result.issues) + 1}"
        ws.conditional_formatting.add(ref, FormulaRule(formula=['$E2="ERROR"'], fill=RED_FILL))
        ws.conditional_formatting.add(ref, FormulaRule(formula=['$E2="WARNING"'], fill=YELLOW_FILL))

    ws = fresh("Summary")
    ws["A1"] = "Net sales by region and month (validated rows only)"
    ws["A1"].font = TITLE_FONT
    header_row = 3
    ws.cell(row=header_row, column=1, value="Region")
    for j, m in enumerate(summary.months, start=2):
        ws.cell(row=header_row, column=j, value=m)
    total_col = len(summary.months) + 2
    ws.cell(row=header_row, column=total_col, value="Total")
    _style_header(ws, total_col, row=header_row)
    for i, region in enumerate(summary.regions, start=header_row + 1):
        ws.cell(row=i, column=1, value=region)
        for j, m in enumerate(summary.months, start=2):
            ws.cell(row=i, column=j, value=summary.matrix[region][m]).number_format = MONEY
        ws.cell(row=i, column=total_col, value=summary.region_total(region)).number_format = MONEY
    total_row = header_row + len(summary.regions) + 1
    ws.cell(row=total_row, column=1, value="Total").font = Font(bold=True)
    for j, m in enumerate(summary.months, start=2):
        c = ws.cell(row=total_row, column=j, value=summary.month_total(m))
        c.number_format, c.font = MONEY, Font(bold=True)
    c = ws.cell(row=total_row, column=total_col, value=summary.grand_total)
    c.number_format, c.font = MONEY, Font(bold=True)

    top_row = total_row + 2
    ws.cell(row=top_row, column=1, value="Top products").font = Font(bold=True)
    ws.cell(row=top_row + 1, column=1, value="Product")
    ws.cell(row=top_row + 1, column=2, value="Net sales")
    _style_header(ws, 2, row=top_row + 1)
    for k, (product, value) in enumerate(summary.top_products, start=top_row + 2):
        ws.cell(row=k, column=1, value=product)
        ws.cell(row=k, column=2, value=value).number_format = MONEY
    _set_widths(ws, [24] + [13] * (len(summary.months) + 1))


def _write_dashboard(wb: Workbook, months: Sequence[str], config: ReportConfig) -> None:
    ws = wb.create_sheet("Dashboard")
    ws["A1"] = config.report_title
    ws["A1"].font = TITLE_FONT
    ws["A2"] = "Formulas read the Consolidated sheet, so they refresh after RunMonthlyReport."
    ws["A2"].font = Font(italic=True, color="808080")

    hdr = 4
    headers = ["Region", *months, "Total"]
    for j, h in enumerate(headers, start=1):
        ws.cell(row=hdr, column=j, value=h)
    n = MAX_ROWS
    for i, region in enumerate(config.valid_regions, start=hdr + 1):
        ws.cell(row=i, column=1, value=region)
        for j in range(2, len(months) + 2):
            col = get_column_letter(j)
            ws.cell(
                row=i,
                column=j,
                value=(
                    f"=SUMPRODUCT((Consolidated!$A$2:$A${n}={col}${hdr})"
                    f"*(Consolidated!$E$2:$E${n}=$A{i})*Consolidated!$L$2:$L${n})"
                ),
            ).number_format = MONEY
        last_month_col = get_column_letter(len(months) + 1)
        ws.cell(
            row=i, column=len(months) + 2, value=f"=SUM(B{i}:{last_month_col}{i})"
        ).number_format = MONEY
    last_row = hdr + len(config.valid_regions)
    last_col = get_column_letter(len(headers))
    table = Table(displayName="tblRegionMonth", ref=f"A{hdr}:{last_col}{last_row}")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(table)

    tot = last_row + 1
    ws.cell(row=tot, column=1, value="Monthly total").font = Font(bold=True)
    for j in range(2, len(headers) + 1):
        col = get_column_letter(j)
        c = ws.cell(row=tot, column=j, value=f"=SUM({col}{hdr + 1}:{col}{last_row})")
        c.number_format, c.font = MONEY, Font(bold=True)

    month_range = f"B{hdr + 1}:{get_column_letter(len(months) + 1)}{last_row}"
    ws.conditional_formatting.add(
        month_range,
        ColorScaleRule(
            start_type="min",
            start_color="F8696B",
            mid_type="percentile",
            mid_value=50,
            mid_color="FFEB84",
            end_type="max",
            end_color="63BE7B",
        ),
    )
    ws.conditional_formatting.add(
        f"{last_col}{hdr + 1}:{last_col}{last_row}",
        DataBarRule(start_type="min", end_type="max", color="5B9BD5"),
    )

    # KPI block
    k = tot + 2
    kpis = [
        ("Net sales (validated)", f"=SUM(Consolidated!$L$2:$L${n})", MONEY),
        ("Valid invoice lines", "=MAX(COUNTA(Consolidated!$D:$D)-1,0)", "0"),
        ("Average ticket", f"=IFERROR(B{k}/B{k + 1},0)", MONEY),
        ("Errors found", '=COUNTIF(Issues!$E:$E,"ERROR")', "0"),
        ("Warnings found", '=COUNTIF(Issues!$E:$E,"WARNING")', "0"),
    ]
    for offset, (label, formula, fmt) in enumerate(kpis):
        ws.cell(row=k + offset, column=1, value=label).font = Font(bold=True)
        ws.cell(row=k + offset, column=2, value=formula).number_format = fmt
    ws.conditional_formatting.add(f"B{k + 3}", FormulaRule(formula=[f"B{k + 3}>0"], fill=RED_FILL))

    bar = BarChart()
    bar.type = "bar"
    bar.title = "Net sales by region"
    bar.y_axis.title = "BRL"
    bar.add_data(
        Reference(ws, min_col=len(headers), min_row=hdr, max_row=last_row), titles_from_data=True
    )
    bar.set_categories(Reference(ws, min_col=1, min_row=hdr + 1, max_row=last_row))
    bar.legend = None
    bar.y_axis.number_format = "#,##0"
    bar.height, bar.width = 7.5, 14
    ws.add_chart(bar, "J4")

    line = LineChart()
    line.title = "Net sales by month"
    line.y_axis.title = "BRL"
    line.add_data(Reference(ws, min_col=2, max_col=len(months) + 1, min_row=tot), from_rows=True)
    line.set_categories(Reference(ws, min_col=2, max_col=len(months) + 1, min_row=hdr))
    line.legend = None
    line.y_axis.number_format = "#,##0"
    for series in line.series:
        series.smooth = False
    line.height, line.width = 7.5, 14
    ws.add_chart(line, "J20")
    _set_widths(ws, [24] + [13] * (len(headers) - 1))


def build_workbook(
    data: Mapping[str, Sequence[SaleRow]],
    path: str | Path,
    config: ReportConfig = DEFAULT_CONFIG,
) -> tuple[ConsolidationResult, Summary]:
    """Create the sample workbook at ``path`` and return the port's results."""
    wb = Workbook()
    _write_readme(wb)
    _write_config(wb, config)
    for month, rows in data.items():
        _write_month_sheet(wb, month, rows)
    result = consolidate(data, config)
    summary = summarize(result.records, list(data), config.valid_regions)
    write_output_sheets(wb, result, summary)
    _write_dashboard(wb, list(data), config)
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return result, summary
