"""Static checks on the exported VBA modules.

VBA cannot run in CI (no Excel on Linux runners). These tests only guard the
files themselves: correct export headers, Option Explicit, balanced blocks,
and that every procedure the entry point calls actually exists.
"""

import re
from pathlib import Path

import pytest

VBA_DIR = Path(__file__).resolve().parents[1] / "vba"
FILES = sorted(VBA_DIR.glob("*.bas")) + sorted(VBA_DIR.glob("*.cls"))
PROC_RE = re.compile(
    r"^\s*(?:Public |Private )?(?:Sub|Function|Property Get|Property Let)\s+(\w+)", re.M
)


def code_lines(path: Path) -> list[str]:
    """Lines without comments and string literals (good enough for these checks)."""
    out = []
    for line in path.read_text(encoding="ascii").splitlines():
        line = re.sub(r'"[^"]*"', '""', line)
        line = line.split("'", 1)[0]
        out.append(line.rstrip())
    return out


def test_expected_modules_exist():
    names = {p.stem for p in FILES}
    assert names == {
        "modMain",
        "modConfig",
        "modConsolidate",
        "modValidate",
        "modSummary",
        "modExport",
        "modEmail",
        "clsSaleRecord",
    }


@pytest.mark.parametrize("path", FILES, ids=lambda p: p.name)
def test_header_and_option_explicit(path):
    raw = path.read_bytes()
    assert b"\r\n" in raw, "VBA files should use CRLF (see .gitattributes)"
    text = raw.decode("ascii")  # VBE import is not UTF-8 aware
    assert f'Attribute VB_Name = "{path.stem}"' in text
    assert re.search(r"^Option Explicit\s*$", text, re.M)
    if path.suffix == ".cls":
        assert text.startswith("VERSION 1.0 CLASS")


@pytest.mark.parametrize("path", FILES, ids=lambda p: p.name)
def test_blocks_are_balanced(path):
    lines = code_lines(path)
    joined = "\n".join(lines)
    for opener, closer in (
        ("Sub", "End Sub"),
        ("Function", "End Function"),
        ("Property", "End Property"),
        ("With", "End With"),
        ("Select Case", "End Select"),
    ):
        opens = len(re.findall(rf"^\s*(?:Public |Private )?{opener}\b", joined, re.M))
        closes = len(re.findall(rf"^\s*{closer}\b", joined, re.M))
        assert opens == closes, f"{opener}: {opens} vs {closer}: {closes}"
    # Block If (an If ... Then with nothing after Then) must have an End If.
    block_ifs = sum(
        bool(re.match(r"^\s*(?:Else)?If\b.*\bThen$", ln)) and not re.match(r"^\s*ElseIf", ln)
        for ln in lines
    )
    end_ifs = sum(bool(re.match(r"^\s*End If\b", ln)) for ln in lines)
    assert block_ifs == end_ifs
    fors = sum(bool(re.match(r"^\s*For\b", ln)) for ln in lines)
    nexts = sum(bool(re.match(r"^\s*Next\b", ln)) for ln in lines)
    assert fors == nexts


def test_procedures_called_by_entry_point_exist():
    defined = set()
    for path in FILES:
        defined |= set(PROC_RE.findall(path.read_text(encoding="ascii")))
    main = "\n".join(code_lines(VBA_DIR / "modMain.bas"))
    called = {
        "ConsolidateMonthlySheets",
        "WriteConsolidated",
        "WriteIssues",
        "BuildSummary",
        "ExportSummaryPdf",
        "SendReportByEmail",
    }
    for name in called:
        assert re.search(rf"\b{name}\b", main), f"{name} not called by modMain"
        assert name in defined, f"{name} is not defined in any module"


def test_email_stub_never_sends_automatically():
    text = (VBA_DIR / "modEmail.bas").read_text(encoding="ascii")
    assert 'EMAIL_MODE As String = "LOG"' in text
    assert ".Send" not in "\n".join(code_lines(VBA_DIR / "modEmail.bas"))
