from __future__ import annotations

from pathlib import Path

import pytest

from excel_report.synthetic import generate_sales
from excel_report.workbook_builder import DEFAULT_CONFIG, build_workbook


@pytest.fixture(scope="session")
def sales():
    return generate_sales(seed=42)


@pytest.fixture(scope="session")
def config():
    return DEFAULT_CONFIG


@pytest.fixture(scope="session")
def workbook_path(tmp_path_factory, sales) -> Path:
    path = tmp_path_factory.mktemp("wb") / "sample.xlsx"
    build_workbook(sales, path)
    return path
