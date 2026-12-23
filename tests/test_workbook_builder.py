from openpyxl import load_workbook

from excel_report.consolidate import CONSOLIDATED_HEADERS, ISSUE_HEADERS, RAW_HEADERS
from excel_report.synthetic import MONTHS


def test_sheet_order(workbook_path):
    wb = load_workbook(workbook_path)
    assert wb.sheetnames == [
        "README",
        "Config",
        *MONTHS,
        "Consolidated",
        "Issues",
        "Summary",
        "Dashboard",
    ]


def test_named_ranges_point_to_config(workbook_path):
    wb = load_workbook(workbook_path)
    names = set(wb.defined_names)
    assert {"cfgMaxDiscount", "cfgRecipients", "cfgOutputFolder", "cfgReportTitle"} <= names
    assert wb.defined_names["ValidRegions"].attr_text == "Config!$D$2:$D$6"


def test_month_sheet_layout_and_formula(workbook_path):
    ws = load_workbook(workbook_path)["2026-02"]
    assert tuple(c.value for c in ws[1]) == RAW_HEADERS
    assert ws["J2"].value.startswith("=IF(AND(ISNUMBER(G2)")
    assert "ROUND(G2*H2*(1-I2),2)" in ws["J2"].value
    assert ws.freeze_panes == "A2"
    assert ws.auto_filter.ref.startswith("A1:J")


def test_month_sheet_validation_and_conditional_formatting(workbook_path):
    ws = load_workbook(workbook_path)["2026-01"]
    kinds = sorted(dv.type for dv in ws.data_validations.dataValidation)
    assert kinds == ["decimal", "list", "whole"]
    region_dv = next(dv for dv in ws.data_validations.dataValidation if dv.type == "list")
    assert region_dv.formula1 == "=ValidRegions"
    formulas = [r.formula[0] for rng in ws.conditional_formatting for r in rng.rules]
    assert any("cfgMaxDiscount" in f for f in formulas)
    assert any("ValidRegions" in f for f in formulas)


def test_output_sheets(workbook_path):
    wb = load_workbook(workbook_path)
    assert tuple(c.value for c in wb["Consolidated"][1]) == CONSOLIDATED_HEADERS
    assert tuple(c.value for c in wb["Issues"][1]) == ISSUE_HEADERS
    issues = list(wb["Issues"].iter_rows(min_row=2, values_only=True))
    assert len(issues) == 10
    assert wb["Summary"]["A4"].value == "North"


def test_dashboard_table_formulas_and_charts(workbook_path):
    ws = load_workbook(workbook_path)["Dashboard"]
    assert "tblRegionMonth" in ws.tables
    assert ws.tables["tblRegionMonth"].ref == "A4:H9"
    assert ws["B5"].value.startswith("=SUMPRODUCT((Consolidated!$A$2")
    assert ws["H5"].value == "=SUM(B5:G5)"
    assert len(ws._charts) == 2
    assert len(list(ws.conditional_formatting)) >= 2


def test_dashboard_formula_logic_matches_python_summary(workbook_path):
    """Evaluate the SUMPRODUCT criteria in Python over the Consolidated sheet."""
    wb = load_workbook(workbook_path)
    rows = list(wb["Consolidated"].iter_rows(min_row=2, values_only=True))
    summary = wb["Summary"]
    months = [c.value for c in summary[3][1:7]]
    for r in range(4, 9):
        region = summary.cell(row=r, column=1).value
        for j, month in enumerate(months, start=2):
            expected = summary.cell(row=r, column=j).value
            got = round(sum(x[11] for x in rows if x[0] == month and x[4] == region), 2)
            assert abs(got - expected) < 0.01
