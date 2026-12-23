# Excel report automation with VBA

[![CI](https://github.com/Kauan-V-Marques/automacao-excel-vba/actions/workflows/ci.yml/badge.svg)](https://github.com/Kauan-V-Marques/automacao-excel-vba/actions/workflows/ci.yml)
![Python](https://img.shields.io/badge/python-3.11%2B-blue)
![License](https://img.shields.io/badge/license-MIT-green)

A month-end sales report that builds itself inside Excel. One macro (`RunMonthlyReport`) reads
every monthly sheet, checks each line against business rules, consolidates the valid lines,
builds a region × month summary, exports it to PDF and prepares the e-mail to managers.

The repository has three parts:

1. **`vba/`**: the VBA code exported as `.bas`/`.cls` files (`Option Explicit`, commented,
   late-bound, no library references needed).
2. **A workbook generator** (Python + openpyxl) that creates the sample workbook: synthetic sales
   data, formulas, data validation, conditional formatting, a named Excel table and charts.
3. **A Python port** of the consolidation, validation and summary logic, with pytest tests.
   It exists so the business rules can be checked automatically on every push.

> **Honest note:** GitHub Actions runs on Linux without Excel, so **CI does not run the VBA.**
> CI tests the Python port of the same rules, the workbook generator, and static checks on the
> `.bas`/`.cls` files (export headers, `Option Explicit`, balanced blocks, procedures that exist).
> The VBA is written against the same layout and rules, but it has to be run in desktop Excel
> to be checked end to end. All data is synthetic.

## Skill demonstrated

**Excel (VBA)** from the résumé, used the way it is used in sales and operations teams:
consolidating sheets, validating typed-in data, summarizing without manual pivot refreshes and
sending a PDF report. Also shows: advanced Excel features (named ranges, SUMPRODUCT, Excel tables,
data validation, conditional formatting, charts), Python automation and testing.

## Architecture

```mermaid
flowchart LR
    subgraph Python["Python (runs in CI)"]
        G[synthetic.py<br/>seeded sales data<br/>+ 10 injected errors] --> B[workbook_builder.py<br/>openpyxl]
        P[consolidate.py<br/>Python port of the rules] --> B
        T[pytest<br/>71 tests] -.checks.-> P & B
    end
    B --> W[(vendas_h1_2026.xlsx<br/>Config, 2026-01 to 2026-06,<br/>Dashboard)]
    subgraph Excel["Excel desktop (VBA, not run in CI)"]
        W --> M[modMain.RunMonthlyReport]
        M --> C[modConsolidate<br/>read + validate] --> V[modValidate<br/>rules]
        M --> S[modSummary<br/>region x month]
        M --> E[modExport<br/>PDF]
        M --> R[modEmail<br/>stub: log / Outlook draft]
    end
    C --> CS[Consolidated + Issues sheets]
    S --> SS[Summary sheet] --> E
    CS --> D[Dashboard table<br/>SUMPRODUCT + charts]
```

## Stack

VBA (Excel 2016+ / Microsoft 365) · Python 3.11+ · openpyxl · pytest · ruff · GitHub Actions.
LibreOffice is used (optionally) by one test module to recalculate the formulas.

## Validation rules

Both implementations follow this table: `vba/modValidate.bas` and
`src/excel_report/consolidate.py::validate_row`.

| # | Field | Severity | Rule |
| - | ----- | -------- | ---- |
| 1 | Date | ERROR | missing, not a real date, or outside the month in the sheet name |
| 2 | InvoiceID | ERROR | blank, or already used on any monthly sheet (first one wins) |
| 3 | Region | ERROR | not in the `ValidRegions` named range (case-sensitive) |
| 4 | Quantity | ERROR | not a positive whole number (numbers typed as text are rejected) |
| 5 | UnitPrice | ERROR | not a number greater than zero |
| 6 | Discount | ERROR | not a number between 0% and 100% |
| 6 | Discount | WARNING | above `cfgMaxDiscount` (commercial policy, 30% in the sample) |

Rows with an ERROR are left out of the consolidation; WARNING rows are kept and listed.
The net total is recomputed as `ROUND(Qty × Price × (1 − Discount), 2)`, the same formula as
column J. The Python port rounds half away from zero like Excel (`round()` in Python would
not), and the VBA uses `WorksheetFunction.Round` instead of the banker's-rounding `Round`.

## VBA modules

| File | What it does |
| ---- | ------------ |
| `modMain.bas` | `RunMonthlyReport` (full run) and `ValidateOnly`; turns off screen updating, events and auto-calculation, and always restores them, even on error |
| `modConfig.bas` | sheet names, column positions, settings read from named ranges, shared helpers |
| `clsSaleRecord.cls` | one sales line; reads a row in one array call and recomputes the net total |
| `modValidate.bas` | the six rules, plus the colour-coded `Issues` sheet |
| `modConsolidate.bas` | loops over the sheets named `YYYY-MM` and writes `Consolidated` with one array write |
| `modSummary.bas` | pivot-like region × month matrix with totals, colour scale, top 5 products, print setup |
| `modExport.bas` | `ExportAsFixedFormat` to `Sales_Summary_<last month>.pdf` |
| `modEmail.bas` | **stub**: logs the message to the Immediate window; `EMAIL_MODE = "DISPLAY"` opens an Outlook draft. It never calls `.Send` |

### Importing the modules into Excel

1. Run `python -m excel_report build` (or download `samples/vendas_h1_2026.xlsx`).
2. Open the workbook in Excel and press **Alt+F11**.
3. **File → Import File…** and import each file in `vba/` (7 `.bas` + 1 `.cls`).
   On macOS, drag the files into the VBA project instead.
4. **File → Save As → Excel Macro-Enabled Workbook (`.xlsm`)**.
5. Back in Excel, **Alt+F8 → `RunMonthlyReport` → Run**. Optionally add a button
   (Developer → Insert → Button) and assign the macro to it.

No library references are needed: `Scripting.Dictionary` and Outlook are created with
`CreateObject`. The `.bas`/`.cls` files use CRLF line endings (`.gitattributes`), which the
VBA editor expects.

## Sample workbook

`samples/vendas_h1_2026.xlsx` is created by the generator (openpyxl cannot write macros, so it is
`.xlsx`). The output sheets are already filled in by the Python port, so the file is useful
before you import any VBA.

| Sheet | Contents |
| ----- | -------- |
| `README` | instructions inside the workbook |
| `Config` | `cfgMaxDiscount`, `cfgRecipients`, `cfgOutputFolder`, `cfgReportTitle`, `ValidRegions` (named ranges) |
| `2026-01` … `2026-06` | roughly 50–90 lines per month; column J formula; drop-down list for region; whole-number and 0–100% validation; conditional formatting that flags rule breaks in pasted data |
| `Consolidated`, `Issues`, `Summary` | the same output the macro produces |
| `Dashboard` | Excel table `tblRegionMonth` driven by `SUMPRODUCT` over `Consolidated`, KPI cells, colour scale, data bars, a bar chart and a line chart |

![Dashboard sheet rendered by LibreOffice](docs/dashboard.png)

## How to run

```bash
python -m venv .venv && source .venv/bin/activate     # Windows: .venv\Scripts\activate
pip install -e ".[dev]"

# 1. create the sample workbook (synthetic data, seed 42)
python -m excel_report build --out samples/vendas_h1_2026.xlsx

# 2. run the Python port of the VBA routine on any workbook with this layout
python -m excel_report consolidate samples/vendas_h1_2026.xlsx --out output/report.xlsx --issues
#    --strict makes the command exit with code 1 when errors are found
```

## Results

Output of `consolidate --issues` on the sample (full text in `docs/sample_output.txt`):

```text
Rows read: 453 | consolidated: 445 | errors: 8 | warnings: 2

Region           2026-01     2026-02     2026-03     2026-04     2026-05     2026-06         Total
North           5,251.21    8,525.04   23,199.47   24,465.39    4,810.39   22,359.84     88,611.34
Northeast      15,120.55   28,671.33   47,615.85  107,779.89   33,989.30   65,600.28    298,777.20
Midwest        35,449.73   43,546.06   77,738.73   83,312.34   15,948.98   46,981.05    302,976.89
Southeast     132,802.95   90,368.09  117,976.13   39,506.19  147,394.32  137,724.89    665,772.57
South          27,786.60   78,897.25   79,873.10   59,006.42   60,104.38   50,192.88    355,860.63
Total         216,411.04  250,007.77  346,403.28  314,070.23  262,247.37  322,858.94  1,711,998.63

Issues:
  [ERROR] 2026-01!5 INV-202601-0043 Region: Region '(blank)' is not in the ValidRegions list
  [WARNING] 2026-01!12 INV-202601-0039 Discount: Discount 45% is above the policy maximum of 30%
  [ERROR] 2026-03!4 INV-202603-0035 InvoiceID: Duplicate InvoiceID (first seen at 2026-03!2)
  ...
```

All 10 injected anomalies are found (8 errors, 2 warnings) and nothing else is flagged.

## Project structure

```text
automacao-excel-vba/
├── vba/                      # VBA modules exported from the VBE (.bas / .cls)
├── src/excel_report/
│   ├── synthetic.py          # seeded synthetic sales data + injected anomalies
│   ├── consolidate.py        # Python port: config, validation, consolidation, summary
│   ├── workbook_builder.py   # openpyxl: sheets, formulas, validation, formatting, table, charts
│   └── cli.py                # `build` and `consolidate` commands
├── tests/                    # pytest (port, builder, CLI, VBA static checks, LibreOffice recalc)
├── samples/vendas_h1_2026.xlsx
├── docs/                     # dashboard image, sample CLI output
└── .github/workflows/ci.yml
```

## Tests

```bash
ruff check . && ruff format --check .
pytest -rs
```

71 tests:

- **Validation rules**: each rule on its own, the warning-vs-error boundary, duplicates
  pointing to the first occurrence, several problems on one row, text-that-looks-like-a-number.
- **Consolidation and summary**: the exact anomalies are excluded/kept, totals add up,
  a matrix cell recomputed by hand, Excel-style rounding.
- **Workbook**: sheet order, named ranges, formulas, data validation, conditional formatting,
  the `tblRegionMonth` table, two charts, and reading the file back gives the same result as the
  in-memory data.
- **VBA sources (static)**: export headers, `Option Explicit`, CRLF, balanced
  `Sub`/`Function`/`If`/`For`/`With`/`Select`, every procedure called by `modMain` exists, and the
  e-mail stub never sends.
- **Formula recalculation**: when LibreOffice (`soffice`) is installed, the workbook is
  recalculated headlessly and the Dashboard formulas must equal the Python summary. These 3 tests
  are **skipped** where LibreOffice is missing (`pytest -rs` shows the reason). They ran locally.

## License

MIT, see [LICENSE](LICENSE).

---

**Resumo (PT-BR):** automação de relatório mensal de vendas no Excel com VBA (consolidação de
abas, validação de dados, resumo tipo tabela dinâmica, exportação em PDF e e-mail em modo stub).
Um gerador em Python (openpyxl) cria a planilha de exemplo com dados sintéticos, e uma versão em
Python das mesmas regras é testada com pytest no CI. O VBA em si não roda no CI (não há Excel no
Linux); ele deve ser testado no Excel desktop.
