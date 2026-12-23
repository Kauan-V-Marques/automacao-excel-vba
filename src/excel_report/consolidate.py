"""Python port of the VBA consolidation, validation and summary logic.

The functions mirror the VBA modules one to one so the business rules can be
unit-tested in CI (VBA itself cannot run without Excel):

=========================  ==========================================
VBA                        Python
=========================  ==========================================
``modConfig``              :class:`ReportConfig`, :func:`read_config`
``modValidate``            :func:`validate_row`
``modConsolidate``         :func:`consolidate`
``modSummary``             :func:`summarize`
=========================  ==========================================

If a rule changes in one place it must change in the other; the README lists
the rules in a single table that both implementations follow.
"""

from __future__ import annotations

import re
from collections.abc import Mapping, Sequence
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.worksheet import Worksheet

from .synthetic import SaleRow

MONTH_SHEET_RE = re.compile(r"^\d{4}-\d{2}$")
HEADER_ROW = 1
FIRST_DATA_ROW = 2
RAW_HEADERS = (
    "Date",
    "InvoiceID",
    "Region",
    "SalesRep",
    "Product",
    "Category",
    "Quantity",
    "UnitPrice",
    "Discount",
    "NetTotal",
)
CONSOLIDATED_HEADERS = ("SourceSheet", "SourceRow", *RAW_HEADERS)
ISSUE_HEADERS = ("Sheet", "Row", "InvoiceID", "Field", "Severity", "Message")

ERROR = "ERROR"
WARNING = "WARNING"


@dataclass(frozen=True)
class ReportConfig:
    """Settings stored on the ``Config`` sheet (named ranges in Excel)."""

    valid_regions: tuple[str, ...]
    max_discount: float
    recipients: str = ""
    report_title: str = "Monthly Sales Report"


@dataclass(frozen=True)
class Issue:
    sheet: str
    row: int
    invoice_id: str
    field: str
    severity: str
    message: str


@dataclass(frozen=True)
class Record:
    """A validated line, ready for the Consolidated sheet."""

    source_sheet: str
    source_row: int
    sale_date: date
    invoice_id: str
    region: str
    sales_rep: str
    product: str
    category: str
    quantity: float
    unit_price: float
    discount: float

    @property
    def net_total(self) -> float:
        return net_total(self.quantity, self.unit_price, self.discount)


@dataclass
class ConsolidationResult:
    records: list[Record] = field(default_factory=list)
    issues: list[Issue] = field(default_factory=list)
    rows_read: int = 0

    @property
    def error_count(self) -> int:
        return sum(i.severity == ERROR for i in self.issues)

    @property
    def warning_count(self) -> int:
        return sum(i.severity == WARNING for i in self.issues)


@dataclass(frozen=True)
class Summary:
    months: tuple[str, ...]
    regions: tuple[str, ...]
    matrix: dict[str, dict[str, float]]
    top_products: list[tuple[str, float]]
    record_count: int

    def region_total(self, region: str) -> float:
        return round(sum(self.matrix[region].values()), 2)

    def month_total(self, month: str) -> float:
        return round(sum(self.matrix[r][month] for r in self.regions), 2)

    @property
    def grand_total(self) -> float:
        return round(sum(self.region_total(r) for r in self.regions), 2)

    @property
    def average_ticket(self) -> float:
        return round(self.grand_total / self.record_count, 2) if self.record_count else 0.0


def net_total(quantity: float, unit_price: float, discount: float) -> float:
    """Same formula as the sheet (``ROUND(G*H*(1-I),2)``) and ``clsSaleRecord.NetTotal``.

    Excel's ROUND rounds half away from zero, while Python's ``round`` uses the
    exact binary value (``round(2.675, 2) == 2.67``). The value is first cleaned
    to 9 decimals (Excel works with ~15 significant digits) and then rounded
    half-up, so 2.675 -> 2.68 exactly like the worksheet.
    """
    raw = Decimal(repr(round(quantity * unit_price * (1 - discount), 9)))
    return float(raw.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def is_month_sheet(name: str) -> bool:
    """VBA: ``ws.Name Like "####-##"``."""
    return bool(MONTH_SHEET_RE.match(name))


def _is_number(value: object) -> bool:
    return isinstance(value, int | float) and not isinstance(value, bool)


def _is_blank(value: object) -> bool:
    return value is None or (isinstance(value, str) and value.strip() == "")


def validate_row(
    row: SaleRow,
    sheet: str,
    excel_row: int,
    config: ReportConfig,
    seen_invoices: dict[str, str],
) -> list[Issue]:
    """Apply every rule to one row. Mirrors ``modValidate.ValidateRecord``.

    ``seen_invoices`` maps invoice id -> "sheet!row" of its first occurrence and
    is updated in place (the first occurrence wins, later ones are duplicates).
    """
    issues: list[Issue] = []
    inv = "" if _is_blank(row.invoice_id) else str(row.invoice_id).strip()

    def add(field_name: str, severity: str, message: str) -> None:
        issues.append(Issue(sheet, excel_row, inv, field_name, severity, message))

    # 1. Date
    if not isinstance(row.sale_date, date):
        add("Date", ERROR, "Date is missing or not a valid date")
    elif row.sale_date.strftime("%Y-%m") != sheet:
        add("Date", ERROR, f"Date {row.sale_date:%Y-%m-%d} is outside the sheet month {sheet}")

    # 2. Invoice id (blank or duplicate)
    if inv == "":
        add("InvoiceID", ERROR, "InvoiceID is blank")
    elif inv in seen_invoices:
        add("InvoiceID", ERROR, f"Duplicate InvoiceID (first seen at {seen_invoices[inv]})")
    else:
        seen_invoices[inv] = f"{sheet}!{excel_row}"

    # 3. Region
    region = "" if _is_blank(row.region) else str(row.region).strip()
    if region not in config.valid_regions:
        shown = region or "(blank)"
        add("Region", ERROR, f"Region '{shown}' is not in the ValidRegions list")

    # 4. Quantity: positive whole number
    q = row.quantity
    if not _is_number(q) or q <= 0 or float(q) != int(q):
        add("Quantity", ERROR, "Quantity must be a positive whole number")

    # 5. Unit price
    if not _is_number(row.unit_price) or row.unit_price <= 0:
        add("UnitPrice", ERROR, "UnitPrice must be greater than zero")

    # 6. Discount: 0..1 is valid, above the policy maximum is only a warning
    d = row.discount
    if not _is_number(d) or d < 0 or d > 1:
        add("Discount", ERROR, "Discount must be between 0% and 100%")
    elif d > config.max_discount + 1e-9:
        add(
            "Discount",
            WARNING,
            f"Discount {d:.0%} is above the policy maximum of {config.max_discount:.0%}",
        )
    return issues


def _row_is_empty(row: SaleRow) -> bool:
    return all(
        _is_blank(v) for v in (row.sale_date, row.invoice_id, row.region, row.product, row.quantity)
    )


def consolidate(
    sheets: Mapping[str, Sequence[SaleRow]], config: ReportConfig
) -> ConsolidationResult:
    """Validate every monthly sheet (in workbook order) and keep rows without errors.

    Mirrors ``modConsolidate.ConsolidateMonthlySheets``: rows with at least one
    ERROR are left out of the consolidated data; WARNING rows are kept.
    """
    result = ConsolidationResult()
    seen: dict[str, str] = {}
    for sheet, rows in sheets.items():
        if not is_month_sheet(sheet):
            continue
        for offset, row in enumerate(rows):
            if _row_is_empty(row):
                continue
            excel_row = FIRST_DATA_ROW + offset
            result.rows_read += 1
            issues = validate_row(row, sheet, excel_row, config, seen)
            result.issues.extend(issues)
            if any(i.severity == ERROR for i in issues):
                continue
            result.records.append(
                Record(
                    source_sheet=sheet,
                    source_row=excel_row,
                    sale_date=row.sale_date,  # type: ignore[arg-type]
                    invoice_id=str(row.invoice_id).strip(),
                    region=str(row.region).strip(),
                    sales_rep=str(row.sales_rep or ""),
                    product=str(row.product or ""),
                    category=str(row.category or ""),
                    quantity=float(row.quantity),  # type: ignore[arg-type]
                    unit_price=float(row.unit_price),  # type: ignore[arg-type]
                    discount=float(row.discount),  # type: ignore[arg-type]
                )
            )
    return result


def summarize(
    records: Sequence[Record], months: Sequence[str], regions: Sequence[str], top_n: int = 5
) -> Summary:
    """Region x month matrix plus top products. Mirrors ``modSummary.BuildSummary``."""
    matrix = {r: {m: 0.0 for m in months} for r in regions}
    by_product: dict[str, float] = {}
    for rec in records:
        matrix[rec.region][rec.source_sheet] += rec.net_total
        by_product[rec.product] = by_product.get(rec.product, 0.0) + rec.net_total
    matrix = {r: {m: round(v, 2) for m, v in row.items()} for r, row in matrix.items()}
    top = sorted(((p, round(v, 2)) for p, v in by_product.items()), key=lambda x: (-x[1], x[0]))
    return Summary(tuple(months), tuple(regions), matrix, top[:top_n], len(records))


# ---------------------------------------------------------------- workbook I/O


def read_config(wb: Workbook) -> ReportConfig:
    """Read the named ranges written by the workbook builder."""

    def named(name: str) -> object:
        dn = wb.defined_names[name]
        values = []
        for sheet, ref in dn.destinations:
            cells = wb[sheet][ref.replace("$", "")]
            if isinstance(cells, tuple):
                for line in cells:
                    values.extend(c.value for c in (line if isinstance(line, tuple) else (line,)))
            else:
                values.append(cells.value)
        return values

    regions = tuple(str(v).strip() for v in named("ValidRegions") if not _is_blank(v))
    max_discount = float(named("cfgMaxDiscount")[0])  # type: ignore[arg-type]
    recipients = str(named("cfgRecipients")[0] or "")
    title = str(named("cfgReportTitle")[0] or "Monthly Sales Report")
    return ReportConfig(regions, max_discount, recipients, title)


def _cell_date(value: object) -> date | None:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    return None


def read_monthly_sheet(ws: Worksheet) -> list[SaleRow]:
    rows: list[SaleRow] = []
    for values in ws.iter_rows(min_row=FIRST_DATA_ROW, max_col=9, values_only=True):
        d, inv, region, rep, product, category, qty, price, disc = values
        rows.append(
            SaleRow(
                _cell_date(d) if d is not None else None,
                inv,
                region,
                rep,
                product,
                category,
                qty,
                price,
                disc,
            )
        )
    while rows and _row_is_empty(rows[-1]):
        rows.pop()
    return rows


def read_workbook(path: str | Path) -> tuple[dict[str, list[SaleRow]], ReportConfig]:
    wb = load_workbook(path)
    sheets = {ws.title: read_monthly_sheet(ws) for ws in wb.worksheets if is_month_sheet(ws.title)}
    return sheets, read_config(wb)
