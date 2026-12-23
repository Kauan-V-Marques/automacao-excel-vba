from collections import Counter

import pytest

from excel_report.consolidate import (
    ERROR,
    WARNING,
    consolidate,
    is_month_sheet,
    net_total,
    read_workbook,
    summarize,
)
from excel_report.synthetic import ANOMALIES, MONTHS, REGIONS, SaleRow

EXPECTED_ERRORS = sum(kind != "discount_above_policy" for _, _, kind in ANOMALIES)
EXPECTED_WARNINGS = sum(kind == "discount_above_policy" for _, _, kind in ANOMALIES)


def test_net_total_matches_sheet_formula():
    assert net_total(3, 10.0, 0.1) == 27.0
    assert net_total(7, 12.345, 0.0) == 86.42
    assert net_total(1, 2.675, 0.0) == 2.68  # Excel ROUND, not Python's round()
    assert round(2.675, 2) == 2.67
    assert net_total(1, 899.0, 0.25) == 674.25


@pytest.mark.parametrize(
    ("name", "expected"),
    [("2026-01", True), ("2026-1", False), ("Config", False), ("2026-01 ", False)],
)
def test_month_sheet_pattern(name, expected):
    assert is_month_sheet(name) is expected


def test_error_rows_are_excluded_and_warnings_kept(sales, config):
    result = consolidate(sales, config)
    total_rows = sum(len(r) for r in sales.values())
    assert result.rows_read == total_rows
    assert result.error_count == EXPECTED_ERRORS
    assert result.warning_count == EXPECTED_WARNINGS
    assert len(result.records) == total_rows - EXPECTED_ERRORS
    kept = {(r.source_sheet, r.source_row) for r in result.records}
    for month, idx, kind in ANOMALIES:
        assert ((month, idx + 2) in kept) == (kind == "discount_above_policy")


def test_issue_fields_match_injected_anomalies(sales, config):
    result = consolidate(sales, config)
    by_field = Counter(i.field for i in result.issues)
    assert by_field == Counter(
        {"Region": 2, "Discount": 3, "Quantity": 1, "InvoiceID": 1, "Date": 2, "UnitPrice": 1}
    )
    assert all(i.severity in (ERROR, WARNING) for i in result.issues)


def test_sheets_not_matching_pattern_are_ignored(sales, config):
    with_extra = {"Notes": [sales["2026-01"][0]], **sales}
    assert consolidate(with_extra, config).rows_read == consolidate(sales, config).rows_read


def test_empty_rows_are_skipped(config, sales):
    blank = SaleRow(None, None, None, None, None, None, None, None, None)
    data = {"2026-01": [*sales["2026-01"][:3], blank, *sales["2026-01"][3:5]]}
    result = consolidate(data, config)
    assert result.rows_read == 5
    # the blank row still occupies its sheet row, so the next row keeps its number
    assert result.records[-1].source_row == 7


def test_summary_totals_are_consistent(sales, config):
    result = consolidate(sales, config)
    summary = summarize(result.records, MONTHS, REGIONS)
    expected_grand = round(sum(r.net_total for r in result.records), 2)
    assert summary.grand_total == pytest.approx(expected_grand, abs=0.05)
    assert summary.grand_total == pytest.approx(
        sum(summary.month_total(m) for m in MONTHS), abs=0.01
    )
    assert summary.record_count == len(result.records)
    assert summary.average_ticket == round(summary.grand_total / len(result.records), 2)


def test_summary_region_month_cell(sales, config):
    result = consolidate(sales, config)
    summary = summarize(result.records, MONTHS, REGIONS)
    manual = round(
        sum(
            r.net_total
            for r in result.records
            if r.region == "Southeast" and r.source_sheet == "2026-03"
        ),
        2,
    )
    assert summary.matrix["Southeast"]["2026-03"] == manual


def test_top_products_sorted_desc(sales, config):
    result = consolidate(sales, config)
    top = summarize(result.records, MONTHS, REGIONS, top_n=5).top_products
    assert len(top) == 5
    assert [v for _, v in top] == sorted((v for _, v in top), reverse=True)


def test_reading_the_workbook_gives_the_same_result(workbook_path, sales, config):
    sheets, cfg = read_workbook(workbook_path)
    assert cfg.valid_regions == config.valid_regions
    assert cfg.max_discount == pytest.approx(config.max_discount)
    from_file = consolidate(sheets, cfg)
    in_memory = consolidate(sales, config)
    assert from_file.issues == in_memory.issues
    assert from_file.records == in_memory.records
