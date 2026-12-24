# cgs_ai

**Version 1.0beta** — Claims intelligence toolkit for SAS, Python and PowerShell.

> **Full documentation is in [`cgs_ai_Reference_Manual.docx`](cgs_ai_Reference_Manual.docx)**,
> which covers the folder structure and why it matters in data engineering, a
> reference for every function (parameters and claims-processing uses), the
> `.env` configuration rules, a Visual Studio Code tutorial, and the
> version-control table. It is a superset of this page — everything here is in
> there too. `README.docx` is simply this page in Word form.
>
> **[`CGS_AI_Presentation.pptx`](docs/misc/CGS_AI_Presentation.pptx)** is the briefing deck
> ("From GUI to Code using CGS_AI"), regenerated with
> `python src/utils/build_presentation.py <template.pptx> docs/misc/CGS_AI_Presentation.pptx`.

## Quickstart

```bash
python -m venv .venv
.venv\Scripts\activate            # Linux/macOS: source .venv/bin/activate
pip install -r src\py\requirements.txt
copy .env.example .env             # then edit the paths
python src\py\Examples.py          # confirms the package imports
```

```python
import cgs_ai
cgs_ai.scanFileSystem(input_folder_root=[r"\\srv\logs"],
                      extract_keyword=["real time", "cpu time"],
                      output_file_path="data/scan.csv",
                      metric_profile="sas_log")   # -> Excel + Metrics sheet
```

## Functions

| Function | Purpose |
|---|---|
| `scanFileSystem` | Keyword scan of directory roots; **one row per match** with context lines and extracted tokens |
| `runSQLServerQuery` | SQL Server query via Windows Integrated Security (no password) |
| `formatData` | CSV **or Excel** to styled Excel with a SAS ODS look and feel |
| `formatCSV` | deprecated alias for `formatData` |
| `downloadBulkFiles` | Bulk HTTP download from a CSV link column |
| `sendEmail` | SMTP alert to one or many recipients |
| `convertSAS2Pandas` | sas7bdat to pandas DataFrame |
| `copyExcelSheet2CSV` | Excel worksheet to CSV, validated before writing |
| `collectSystemMetrics` | Host metrics to a CSV time series; fails gracefully |
| `zipFolder` | Folder plus extra files into one archive |
| `runFilescanPipeline` | scan → format → email, end to end |
| `get_comments` | Retrieve public comments from Regulations.gov |

Every function exists in **Python** (`src/py`), **PowerShell** (`src/ps`) and as a
**SAS wrapper macro** (`src/sas`), with identical function and parameter names.

## Lite build

For end users who just need a formatted report and a notification,
`src/py/lite/cgs_ai/__init__.py` is a **single self-contained file** carrying only
`formatCSV` and `sendEmail`. Nothing to install — load it straight off the
share:

```python
import runpy
SHARE = r"\\A70admed.com\r1\CGS\DEPTS\Nashville\GSIT\7_DataAnalytics\007_DataMart\DMW\UNIT\code\cgs_ai"
runpy.run_path(SHARE + r"\src\py\lite\cgs_ai\__init__.py", run_name="__init__")
from cgs_ai import formatCSV, sendEmail
```

Because the file sits in a folder named `cgs_ai`, it can also be imported as
an ordinary package -- no `runpy` at all:

```python
import sys
sys.path.insert(0, SHARE + r"\src\py\lite")
import cgs_ai
```

`run_path` executes the file; the file registers itself in `sys.modules` as
`cgs_ai`, which is what makes the import work. If the full package is already
imported, the lite build steps aside rather than shadowing it.

`src/pipelines/claims_report_pipeline.py` runs the four steps end to end
(import → load → format → notify) against
`data/synthetic_medicare_claims_202.csv`. The end-user instructions are in
[`docs/cgs_ai_Lite_Pipeline_OnePager.docx`](docs/cgs_ai_Lite_Pipeline_OnePager.docx).

## Dependencies

The package imports with **nothing beyond the Python standard library**. Optional
packages are imported lazily by the one function that needs them:
`openpyxl` (Excel), `pandas` (SAS conversion), `pyodbc` (SQL Server, Python only —
the PowerShell twin needs no module), `psutil` (richer host metrics).

## Tests

```bash
pytest -q
```
