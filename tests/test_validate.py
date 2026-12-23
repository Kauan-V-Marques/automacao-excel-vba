from datetime import date

import pytest

from excel_report.consolidate import ERROR, WARNING, ReportConfig, validate_row
from excel_report.synthetic import SaleRow

CFG = ReportConfig(valid_regions=("North", "South"), max_discount=0.30)


def row(**overrides) -> SaleRow:
    base = dict(
        sale_date=date(2026, 3, 10),
        invoice_id="INV-1",
        region="North",
        sales_rep="Rep",
        product="Widget",
        category="Tools",
        quantity=3.0,
        unit_price=10.0,
        discount=0.1,
    )
    base.update(overrides)
    return SaleRow(**base)


def check(r: SaleRow, seen=None):
    return validate_row(r, "2026-03", 5, CFG, {} if seen is None else seen)


def test_valid_row_has_no_issues():
    assert check(row()) == []


@pytest.mark.parametrize(
    ("overrides", "field"),
    [
        ({"sale_date": None}, "Date"),
        ({"sale_date": "2026-03-10"}, "Date"),  # text is not a date
        ({"sale_date": date(2026, 4, 1)}, "Date"),  # outside the sheet month
        ({"invoice_id": None}, "InvoiceID"),
        ({"invoice_id": "   "}, "InvoiceID"),
        ({"region": None}, "Region"),
        ({"region": "north"}, "Region"),  # case-sensitive, like the VBA dictionary
        ({"quantity": 0}, "Quantity"),
        ({"quantity": -2}, "Quantity"),
        ({"quantity": 1.5}, "Quantity"),
        ({"quantity": "3"}, "Quantity"),  # number stored as text
        ({"unit_price": 0}, "UnitPrice"),
        ({"unit_price": None}, "UnitPrice"),
        ({"discount": -0.1}, "Discount"),
        ({"discount": 1.2}, "Discount"),
        ({"discount": None}, "Discount"),
    ],
)
def test_each_rule_raises_one_error(overrides, field):
    issues = check(row(**overrides))
    assert [(i.field, i.severity) for i in issues] == [(field, ERROR)]


def test_discount_above_policy_is_only_a_warning():
    issues = check(row(discount=0.45))
    assert [(i.field, i.severity) for i in issues] == [("Discount", WARNING)]
    assert "45%" in issues[0].message and "30%" in issues[0].message


def test_discount_exactly_at_policy_is_fine():
    assert check(row(discount=0.30)) == []


def test_duplicate_invoice_points_to_first_occurrence():
    seen: dict[str, str] = {}
    assert check(row(), seen) == []
    issues = validate_row(row(), "2026-03", 9, CFG, seen)
    assert len(issues) == 1 and "2026-03!5" in issues[0].message


def test_several_problems_are_all_reported():
    issues = check(row(region=None, quantity=-1, discount=0.5))
    assert {(i.field, i.severity) for i in issues} == {
        ("Region", ERROR),
        ("Quantity", ERROR),
        ("Discount", WARNING),
    }


def test_bool_is_not_a_number():
    assert check(row(quantity=True))[0].field == "Quantity"
