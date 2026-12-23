"""Recalculate the workbook with LibreOffice (if installed) and check the formulas.

openpyxl writes formulas but never evaluates them. When ``soffice`` is on the
PATH, the workbook is converted headlessly (which recalculates every formula)
and the cached values are compared with the Python port. Skipped otherwise.
"""

import shutil
import subprocess
import warnings

import pytest
from openpyxl import load_workbook

from excel_report.consolidate import net_total

SOFFICE = shutil.which("soffice")
pytestmark = pytest.mark.skipif(SOFFICE is None, reason="LibreOffice not installed")


@pytest.fixture(scope="module")
def recalculated(workbook_path, tmp_path_factory):
    out_dir = tmp_path_factory.mktemp("lo")
    subprocess.run(
        [
            SOFFICE,
            "--headless",
            "--calc",
            "--convert-to",
            "xlsx",
            "--outdir",
            str(out_dir),
            str(workbook_path),
        ],
        check=True,
        capture_output=True,
        timeout=180,
    )
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")  # LibreOffice adds extensions openpyxl does not read
        return load_workbook(out_dir / workbook_path.name, data_only=True)


def test_dashboard_matches_summary(recalculated):
    dash, summary = recalculated["Dashboard"], recalculated["Summary"]
    for r_dash, r_sum in zip(range(5, 11), range(4, 10), strict=True):
        for col in range(2, 9):
            assert dash.cell(r_dash, col).value == pytest.approx(
                summary.cell(r_sum, col).value, abs=0.01
            )


def test_kpis(recalculated):
    dash = recalculated["Dashboard"]
    labels = {dash.cell(r, 1).value: dash.cell(r, 2).value for r in range(12, 17)}
    assert labels["Errors found"] == 8
    assert labels["Warnings found"] == 2
    assert labels["Valid invoice lines"] == 445


def test_net_total_formula_matches_port(recalculated):
    ws = recalculated["2026-03"]
    for qty, price, disc, net in ws.iter_rows(min_row=2, min_col=7, max_col=10, values_only=True):
        if isinstance(qty, int | float) and isinstance(price, int | float):
            assert net == pytest.approx(net_total(qty, price, disc), abs=1e-9)
