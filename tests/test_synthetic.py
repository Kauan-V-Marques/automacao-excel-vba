from excel_report.synthetic import ANOMALIES, MONTHS, REGIONS, generate_sales


def test_same_seed_same_data():
    assert generate_sales(seed=7) == generate_sales(seed=7)


def test_different_seed_different_data():
    assert generate_sales(seed=1) != generate_sales(seed=2)


def test_one_sheet_per_month_with_rows(sales):
    assert list(sales) == list(MONTHS)
    assert all(50 <= len(rows) <= 100 for rows in sales.values())


def test_clean_data_has_no_invalid_values():
    clean = generate_sales(seed=42, inject_anomalies=False)
    for month, rows in clean.items():
        ids = [r.invoice_id for r in rows]
        assert len(ids) == len(set(ids))
        for r in rows:
            assert r.region in REGIONS
            assert r.sale_date.strftime("%Y-%m") == month
            assert r.quantity > 0 and r.unit_price > 0 and 0 <= r.discount <= 0.25


def test_anomalies_are_injected(sales):
    clean = generate_sales(seed=42, inject_anomalies=False)
    for month, idx, _kind in ANOMALIES:
        assert sales[month][idx] != clean[month][idx]
