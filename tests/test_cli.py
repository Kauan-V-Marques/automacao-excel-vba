from openpyxl import load_workbook

from excel_report.cli import main


def test_build_and_consolidate(tmp_path, capsys):
    wb_path = tmp_path / "book.xlsx"
    assert main(["build", "--out", str(wb_path), "--seed", "42"]) == 0
    assert wb_path.exists()

    out_path = tmp_path / "out" / "report.xlsx"
    assert main(["consolidate", str(wb_path), "--out", str(out_path), "--issues"]) == 0
    text = capsys.readouterr().out
    assert "errors: 8 | warnings: 2" in text
    assert "[WARNING] 2026-01!12" in text
    assert "Summary" in load_workbook(out_path).sheetnames


def test_strict_mode_fails_on_errors(tmp_path):
    wb_path = tmp_path / "book.xlsx"
    main(["build", "--out", str(wb_path)])
    assert main(["consolidate", str(wb_path), "--strict"]) == 1
