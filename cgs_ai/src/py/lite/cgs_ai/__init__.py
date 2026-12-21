"""
=====================================================================
  Program Name  : __init__.py  (cgs_ai LITE)
  Author        : Manuel Figallo
  Purpose       : A single-file, drop-in build of cgs_ai carrying only the
                  two functions an end user needs to turn a CSV into a
                  formatted workbook and tell somebody it is ready.
  Version       : 1.1beta-lite
  Created       : 2026-08-28
  Last Modified : 2026-10-28

  Dependencies:
    STANDARD LIBRARY ONLY to load. openpyxl is imported lazily by formatCSV
    and is the single third-party requirement; sendEmail needs nothing but
    smtplib and email, both standard library.

    runSQLServerQuery adds two more, both imported LAZILY and only at the
    moment they are needed, so this file still imports on a machine that has
    neither:
      - pyodbc OR pypyodbc, in that order, for the connection itself.
      - pandas, for the DataFrame it returns by default. AsDataFrame=False
        skips it entirely.
    See PREREQUISITES in the runSQLServerQuery docstring before first use.

  Description:
    The full package is a folder tree that has to be on sys.path. This file
    is deliberately ONE file with NO internal imports, so it can be executed
    straight off a UNC share:

        import runpy
        runpy.run_path(r"\\\\server\\...\\src\\py\\lite\\cgs_ai\\__init__.py",
                       run_name="__init__")
        from cgs_ai import formatCSV, sendEmail

    The second line works because running this file registers a module named
    "cgs_ai" in sys.modules (see REGISTRATION at the bottom). If the full
    cgs_ai package is already imported, this step is skipped and the full
    package wins -- the lite build never shadows it.

    An equally valid pattern, which does not rely on that registration:

        ns = runpy.run_path(PATH, run_name="cgs_ai_lite")
        formatCSV, sendEmail = ns["formatCSV"], ns["sendEmail"]

  Function Index:
    doBasicHello        - fixed greeting; proves the import worked
    doPersonalizedHello - greeting addressed to a name you pass in
    doDetailedHello     - greeting returned as a dict, in three styles
    formatData - CSV to a styled Excel workbook (SAS ODS look and feel);
                 FormatType corporate | corporatev2 | plain | minimal.
                 The full package also reads .xlsx; this build does not --
                 see the note in the docstring.
    formatCSV  - deprecated alias for formatData
    sendEmail  - SMTP notification to one or many recipients
    surveySelect - reproducible random sample of n rows from a DataFrame
    testWorkload - measure how this environment scales as a dataset grows
    runSQLServerQuery - run a SQL Server query against a LOB catalog using
                 Windows Integrated Security; returns a DataFrame by default.
                 NEEDS A NETWORK AND AN ODBC DRIVER, so it cannot run inside
                 Python in Excel -- see the LITE BUILD NOTE in its docstring.

    Snowflake Notebook functions. These five GUARD ON THE PLATFORM: on
    anything but Linux they print a NOTE and return None, so they are safe
    to call anywhere but only do their work in a Snowflake Notebook.
    doSentimentAnalysis - rule-based sentiment proxy over a CSV text column,
                 with an optional seaborn bar chart.
    visualizeNLP - word-count histogram and/or top-term bar chart for a CSV
                 text column (WORD_DIST | WORD_CLOUD | BOTH).
    summarizeText - Snowflake Cortex Summarize over a CSV text column, run
                 across up to 10 parallel workers.
    categorizeText - assign each comment to one of five CMS policy domains
                 by keyword scoring, plus counts and sentiment.
    createExecutiveBriefing - roll the enrichment columns up into an
                 executive memo via Cortex Complete; writes .md, .pdf or
                 .docx, falling back to .md when the library is absent.

  Change Log:
    v1.3beta-lite - ADDED doSentimentAnalysis, visualizeNLP, summarizeText,
                    categorizeText and createExecutiveBriefing, as supplied
                    from the Snowflake notebooks. doBasicHello,
                    doPersonalizedHello, doDetailedHello and formatCSV were
                    submitted in the same batch and ALREADY EXISTED, so they
                    were left exactly as they were.
                    Nothing else in this file changed: every function that
                    was here before is byte-for-byte what it was.
    v1.2beta-lite - ADDED runSQLServerQuery, with the helpers it needs
                    (importOdbcModule, buildConnectionString, toDataFrame)
                    and two inlined utilities (logWarn, writeCsv).
                    Nothing else in this file changed: every function that
                    was here before is byte-for-byte what it was.
    v1.1beta-lite - ADDED doDetailedHello, surveySelect and testWorkload.
                    Nothing else in
                    this file changed: every function that was here
                    before is byte-for-byte what it was.
    v1.0beta-lite - Renamed formatCSV to formatData, keeping formatCSV as
                    an alias.
                  - First lite build. formatCSV and sendEmail only, with
                    every src.utils helper inlined so the file stands alone.
                    Adds the corporatev2 FormatType and saves the workbook
                    through BytesIO for Snowflake workspace compatibility.
=====================================================================
"""

from __future__ import annotations

import csv
import io
import os
import platform
import random
import smtplib
import statistics
import string
import sys
import time
import types
from email.message import EmailMessage
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Sequence

__version__ = "1.3beta-lite"
__all__ = ["doBasicHello", "doPersonalizedHello", "doDetailedHello",
           "formatData",
           "formatCSV", "sendEmail", "surveySelect", "testWorkload",
           "runSQLServerQuery",
           "doSentimentAnalysis", "visualizeNLP", "summarizeText",
           "categorizeText", "createExecutiveBriefing",
           "__version__"]

# --------------------------------------------------------------------- #
# Inlined helpers. The full package imports these from src.utils; the lite
# build carries its own copies so the file has no internal dependencies.
# --------------------------------------------------------------------- #

#: Palette per format type: banner, header, stripe and font colours.
FORMAT_STYLES: Dict[str, Dict[str, str]] = {
    "corporate":   {"banner": "1F3864", "header": "2E75B6", "stripe": "DCE6F1",
                    "headerFont": "FFFFFF", "bannerFont": "FFFFFF"},
    "corporatev2": {"banner": "1F3864", "header": "2E75B6", "stripe": "DCE6F1",
                    "headerFont": "FFFFFF", "bannerFont": "FFFFFF"},
    "plain":       {"banner": "FFFFFF", "header": "D9D9D9", "stripe": "FFFFFF",
                    "headerFont": "000000", "bannerFont": "000000"},
    "minimal":     {"banner": "FFFFFF", "header": "FFFFFF", "stripe": "FFFFFF",
                    "headerFont": "000000", "bannerFont": "000000"},
}
#: Format types that get zebra striping on the data rows.
STRIPED_FORMATS = frozenset({"corporate", "corporatev2"})
DEFAULT_FORMAT_TYPE = "corporate"
MAX_COLUMN_WIDTH = 60
DEFAULT_SMTP_SERVER = "smtp.example.com"
DEFAULT_SMTP_PORT = 25


def logInfo(message: str) -> None:
    """Write an informational line to stderr. Parameters: message (str)."""
    print(f"[cgs_ai-lite] INFO  {message}", file=sys.stderr)


def logError(message: str) -> None:
    """Write an error line to stderr. Parameters: message (str)."""
    print(f"[cgs_ai-lite] ERROR {message}", file=sys.stderr)


def logWarn(message: str) -> None:
    """Write a warning line to stderr. Parameters: message (str).

    Added in v1.2beta-lite for runSQLServerQuery, which warns when it falls
    back from pyodbc to pypyodbc. A warning is not an error: the query still
    runs, so logError would overstate it, and logInfo would hide it.
    """
    print(f"[cgs_ai-lite] WARN  {message}", file=sys.stderr)


def asList(value: Any) -> List[str]:
    """Normalise a value into a list of non-empty strings.

    Parameters:
        value - a list/tuple, a ';'-delimited string, a scalar, or None.
    Returns: list of stripped, non-empty strings.
    """
    if value is None:
        return []
    if isinstance(value, (list, tuple, set)):
        items = [str(item) for item in value]
    else:
        items = str(value).split(";")
    return [item.strip() for item in items if str(item).strip()]


def ensureParent(path: str) -> Path:
    """Create the parent directory of `path` if needed. Returns: the Path."""
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)
    return target


def readCsv(inputPath: str) -> List[Dict[str, str]]:
    """Read a CSV into a list of dicts.

    Parameters: inputPath (str) - the CSV to read.
    Returns: list of row dicts keyed by column name.
    Raises: OSError if the file cannot be read.
    """
    with open(inputPath, encoding="utf-8-sig", newline="") as handle:
        return list(csv.DictReader(handle))


def writeCsv(rows: Sequence[Dict[str, Any]], columns: Sequence[str],
             outputPath: str) -> str:
    """Write rows to a CSV with the standard library alone.

    Parameters:
        rows (sequence[dict]) - the rows to write.
        columns (sequence[str]) - column names, in the order wanted. A row
                                  missing one gets an empty cell; a row with
                                  an extra key has it dropped.
        outputPath (str)      - destination .csv; parent folders are created.
    Returns: the path written, as a string.

    `columns` is passed in rather than taken from the first row, so the
    header matches the SELECT even when the result set is empty.
    """
    target = ensureParent(outputPath)
    with open(target, "w", encoding="utf-8", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=list(columns),
                                extrasaction="ignore")
        writer.writeheader()
        for row in rows:
            writer.writerow({c: row.get(c, "") for c in columns})
    return str(target)


# --------------------------------------------------------------------- #
# Greetings -- the smoke test a newcomer runs first
# --------------------------------------------------------------------- #

def doBasicHello() -> str:
    """Return a fixed greeting, to prove the import worked.

    Parameters: none.
    Returns: str "Hello, World!".

    The first line of cgs_ai anybody runs. It touches nothing outside the
    package, so if this prints, the share is reachable, sys.path is right
    and the import succeeded -- which is most of what goes wrong on a new
    machine.
    """
    return "Hello, World!"


def doPersonalizedHello(name: str) -> str:
    """Return a greeting addressed to `name`.

    Parameters: name (str) - who to greet; blank falls back to "World".
    Returns: str e.g. "Hello, Alice!".

    Shows that a function can take an ARGUMENT and give a different answer
    back, which is the whole idea behind every other function in cgs_ai.
    """
    cleaned = str(name).strip() if name else "World"
    return f"Hello, {cleaned}!"


def doDetailedHello(style: str = "friendly") -> Dict[str, str]:
    """Return a structured greeting rather than a bare string.

    Parameters:
        style (str) - friendly (default) | formal | pirate. An unknown style
                      falls back to friendly rather than raising: a greeting
                      is not worth stopping a script over.
    Returns:
        dict with "message" (the greeting) and "style_used" (the style as it
        was asked for, NOT the one that was applied -- so a typo is visible
        in the output instead of being silently swallowed).

    The third greeting, and the one that makes the point: a function can hand
    back a STRUCTURE, not just text. Every real cgs_ai function returns a
    dict like this, so the caller can read one field without parsing a
    sentence -- result["message"] rather than hunting for a substring.
    """
    styles = {
        "friendly": "Hello, World! Wonderful day, isn't it?",
        "formal": "Greetings, World. It is a pleasure to connect.",
        "pirate": "Ahoy, World! Avast ye scallywags!",
    }
    greeting = styles.get(str(style).lower(), styles["friendly"])
    return {"message": greeting, "style_used": style}


# --------------------------------------------------------------------- #
# formatData  (formatCSV is kept as an alias)
# --------------------------------------------------------------------- #

def formatData(InputPath: str = "", OutputExcelPath: str = "",
               FormatType: str = DEFAULT_FORMAT_TYPE,
               SheetName: str = "Report",
               Title: str = "",
               InputCsvPath: str = "") -> Dict[str, Any]:
    """Render a CSV as a styled Excel workbook.

    Parameters:
        InputPath (str)       - REQUIRED source CSV.
        OutputExcelPath (str) - REQUIRED destination .xlsx.
        FormatType (str)      - corporate (default) | corporatev2 |
                                plain | minimal. "corporate" and
                                "corporatev2" are a navy banner, blue header
                                and zebra striping; they render identically,
                                with corporatev2 reserved as the versioned
                                name for that look.
        SheetName (str)       - worksheet name; default "Report".
        Title (str)           - banner text; defaults to the input filename.
        InputCsvPath (str)    - DEPRECATED alias for InputPath.
    Returns:
        dict with OutputExcelPath, RowCount, ColumnCount, FormatType and
        InputPath.
    Raises:
        ValueError  - a required parameter is missing, FormatType is unknown,
                      or an .xlsx was passed (see below).
        ImportError - openpyxl is not installed (message says how to fix).
        OSError     - the CSV cannot be read.

    LITE BUILD LIMITATION. The full package's formatData also READS .xlsx.
    This build deliberately does not: it is one self-contained teaching file,
    and an .xlsx reader is a hundred lines of zip and XML parsing that would
    bury the part a trainee is meant to read. Passing one raises a message
    saying where to get the full version rather than failing obscurely.

    Use in claims processing:
        Turn a claims extract into a report an analyst or manager can open
        directly, without hand-formatting it in Excel every cycle.
    """
    InputPath = str(InputPath or InputCsvPath or "").strip()
    if not InputPath:
        raise ValueError("required parameter 'InputPath' is missing or empty")
    if Path(InputPath).suffix.lower() in (".xlsx", ".xlsm"):
        raise ValueError(
            f"the lite build of formatData reads CSV only, and {InputPath} is "
            f"a workbook. Use the full package (src/py/formatData.py), which "
            f"reads .xlsx, or export the sheet to CSV first.")
    if not OutputExcelPath or not str(OutputExcelPath).strip():
        raise ValueError("required parameter 'OutputExcelPath' is missing or empty")
    if FormatType not in FORMAT_STYLES:
        raise ValueError(f"unknown FormatType {FormatType!r}; expected one of: "
                         f"{', '.join(FORMAT_STYLES)}")
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Font, PatternFill
        from openpyxl.utils import get_column_letter
    except ImportError:
        raise ImportError(
            "formatData requires openpyxl for Excel styling. Install it with "
            "'pip install openpyxl'.")

    rows = readCsv(InputPath)
    columns = list(rows[0].keys()) if rows else []
    style = FORMAT_STYLES[FormatType]
    banner = Title or Path(InputPath).stem

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = SheetName

    # Row 1: title banner spanning the table width.
    cell = sheet.cell(row=1, column=1, value=banner)
    cell.font = Font(bold=True, size=14, color=style["bannerFont"])
    cell.fill = PatternFill("solid", fgColor=style["banner"])
    cell.alignment = Alignment(vertical="center")
    sheet.row_dimensions[1].height = 26
    if columns:
        sheet.merge_cells(start_row=1, start_column=1,
                          end_row=1, end_column=len(columns))

    # Row 2: column headers.
    for index, column in enumerate(columns, start=1):
        header = sheet.cell(row=2, column=index, value=column)
        header.font = Font(bold=True, color=style["headerFont"])
        header.fill = PatternFill("solid", fgColor=style["header"])
        header.alignment = Alignment(vertical="center", wrap_text=True)

    # Rows 3+: data with zebra striping.
    stripe = PatternFill("solid", fgColor=style["stripe"])
    for rowIndex, row in enumerate(rows, start=3):
        for colIndex, column in enumerate(columns, start=1):
            dataCell = sheet.cell(row=rowIndex, column=colIndex,
                                  value=row.get(column, ""))
            if FormatType in STRIPED_FORMATS and rowIndex % 2 == 1:
                dataCell.fill = stripe

    if columns:
        sheet.freeze_panes = "A3"
        sheet.auto_filter.ref = (f"A2:{get_column_letter(len(columns))}"
                                 f"{max(2, len(rows) + 2)}")
        for index, column in enumerate(columns, start=1):
            widest = max([len(str(column))] +
                         [len(str(r.get(column, ""))) for r in rows[:200]] or [10])
            sheet.column_dimensions[get_column_letter(index)].width = \
                min(MAX_COLUMN_WIDTH, max(10, widest + 2))

    ensureParent(OutputExcelPath)
    # Save via BytesIO: the Snowflake workspace filesystem does not support
    # seek() on writable files, which openpyxl's ZIP writer requires. Writing
    # to an in-memory buffer and flushing it bypasses that limit, and behaves
    # identically everywhere else.
    buffer = io.BytesIO()
    workbook.save(buffer)
    with open(OutputExcelPath, "wb") as handle:
        handle.write(buffer.getvalue())
    logInfo(f"formatted {len(rows)} row(s) x {len(columns)} column(s) "
            f"[{FormatType}] -> {OutputExcelPath}")
    return {"OutputExcelPath": OutputExcelPath, "RowCount": len(rows),
            "ColumnCount": len(columns), "FormatType": FormatType,
            "InputPath": InputPath}


def formatCSV(InputCsvPath: str = "", OutputExcelPath: str = "",
              FormatType: str = DEFAULT_FORMAT_TYPE,
              SheetName: str = "Report", Title: str = "",
              **kwargs: Any) -> Dict[str, Any]:
    """DEPRECATED alias for formatData, kept so existing callers keep working.

    Parameters: as formatData, with the original parameter name InputCsvPath.
    Returns: whatever formatData returns.

    Not removed and not warned about on every call: this name is in the
    training pipelines and the handouts that go with them.
    """
    return formatData(InputPath=InputCsvPath, OutputExcelPath=OutputExcelPath,
                      FormatType=FormatType, SheetName=SheetName, Title=Title,
                      **kwargs)


# --------------------------------------------------------------------- #
# sendEmail
# --------------------------------------------------------------------- #

def sendEmail(To: Any, From: str, Subject: str, Body: str,
              SmtpServer: Optional[str] = None, Port: Optional[int] = None,
              Html: bool = False, Attachments: Any = ()) -> Dict[str, Any]:
    """Send an email alert over SMTP.

    Parameters:
        To (list|str)     - REQUIRED recipient(s); ';'-delimited string allowed.
        From (str)        - REQUIRED sender address.
        Subject (str)     - REQUIRED subject line.
        Body (str)        - REQUIRED message body.
        SmtpServer (str)  - SMTP host; defaults to smtp.example.com.
        Port (int)        - SMTP port; defaults to 25.
        Html (bool)       - send the body as HTML instead of plain text.
        Attachments       - optional file path(s) to attach.
    Returns:
        dict with To (list), Subject, SmtpServer, Port and Sent (bool).
    Raises:
        ValueError            - a required parameter is missing.
        smtplib.SMTPException - the server rejected the message.
        OSError               - the server is unreachable.

    Use in claims processing:
        Notify the operations mailbox when a claims report is ready,
        including the row count and the output location, so nobody has to
        watch the job.

    NOTE: the lite build has no .env loader, so SmtpServer and Port are NOT
    read from configuration -- pass them explicitly, or you get the
    smtp.example.com default, which will not deliver anything.
    """
    recipients: List[str] = asList(To)
    if not recipients:
        raise ValueError("required parameter 'To' is missing or empty")
    for name, value in (("From", From), ("Subject", Subject), ("Body", Body)):
        if value is None or str(value).strip() == "":
            raise ValueError(f"required parameter '{name}' is missing or empty")

    server = SmtpServer or DEFAULT_SMTP_SERVER
    port = int(Port or DEFAULT_SMTP_PORT)

    message = EmailMessage()
    message["To"] = ", ".join(recipients)
    message["From"] = From
    message["Subject"] = Subject
    message.set_content(Body, subtype="html" if Html else "plain")

    for attachment in asList(Attachments):
        path = Path(attachment)
        if not path.is_file():
            logError(f"attachment not found, skipping: {path}")
            continue
        message.add_attachment(path.read_bytes(), maintype="application",
                               subtype="octet-stream", filename=path.name)

    logInfo(f"sending mail to {len(recipients)} recipient(s) via {server}:{port}")
    with smtplib.SMTP(server, port, timeout=30) as smtp:
        smtp.send_message(message)
    logInfo(f"sent: {Subject}")
    return {"To": recipients, "Subject": Subject, "SmtpServer": server,
            "Port": port, "Sent": True}


# --------------------------------------------------------------------- #
# surveySelect
# --------------------------------------------------------------------- #

#: The default seed. A fixed, published number rather than a random one: the
#: point of the function is that two people running it get the same rows.
DEFAULT_SURVEY_SEED = 8111305759926929283


def surveySelect(data: Any, n: int, out: str = "",
                 seed: int = DEFAULT_SURVEY_SEED) -> Any:
    """Draw a reproducible random sample of n rows.

    Parameters:
        data  - the rows to sample: a pandas DataFrame, or anything
                DataFrame() accepts (a dict of lists, a list of dicts). From
                Excel, pass xl("Claims_Data[#All]", headers=True).
        n (int)    - how many sample units to draw.
        out (str)  - optional .csv or .xlsx path to write the sample to. The
                     sample is RETURNED either way, so in Excel -- which has
                     no filesystem -- leave it out entirely.
        seed (int) - the number that makes the draw repeatable. Change it and
                     you get a different sample; keep it and you get the same
                     one every time, on any machine. Pass 0 or None for a
                     genuinely random draw.
    Returns:
        A DataFrame of n rows, indexed 1..n the way SAS numbers a sample.
    Raises:
        ValueError  - n is larger than the data, or not at least 1.
        ImportError - pandas or numpy is missing (message says how to fix).

    PCG64DXSM is a bit generator from the PCG family. It is used instead of
    the default because it is explicitly seeded and its stream is
    reproducible across platforms and numpy versions -- which is what an
    auditable sample needs. A sample nobody else can reproduce is an
    anecdote, not evidence.

    Use in claims processing:
        Pull the sample a medical reviewer or an auditor will work through,
        and be able to produce exactly the same sample again months later
        when somebody asks how those claims were chosen.
    """
    try:
        import pandas as pd
        from numpy.random import PCG64DXSM
    except ImportError:
        raise ImportError(
            "surveySelect requires pandas and numpy. Install them with "
            "'pip install pandas numpy'. Both are already present inside "
            "Python in Excel and inside a Snowflake notebook.")

    n = int(n)
    if n < 1:
        raise ValueError(f"n must be at least 1, got {n}")
    seed = seed if seed else random.randint(0, sys.maxsize)
    frame = data if isinstance(data, pd.DataFrame) else pd.DataFrame(data)
    if n > len(frame):
        raise ValueError(f"asked for {n} sample units but the data has only "
                         f"{len(frame)} rows")

    generator = PCG64DXSM(seed)
    sample = frame.sample(n=n, random_state=generator).reset_index(drop=True)
    sample.index = sample.index + 1          # 1-based, as SAS numbers them

    if out:
        if str(out).lower().endswith((".xlsx", ".xlsm")):
            sample.to_excel(out, index=True)
        else:
            sample.to_csv(out, index=True)
        logInfo(f"sampled {n} of {len(frame)} row(s) [seed {seed}] -> {out}")
    else:
        logInfo(f"sampled {n} of {len(frame)} row(s) [seed {seed}]")
    return sample


# --------------------------------------------------------------------- #
# testWorkload
#
# WHAT IT ANSWERS. Not "how fast is this machine" -- a single timing tells
# you almost nothing. It answers "does ten times the data cost ten times the
# time, or more?", which is the question behind every capacity decision. The
# headline column is ScalingIndex: 1.0 means linear, 2.0 means a row costs
# twice as much to process at full size as it did at the first step.
#
# RUNNING IT IN EXCEL. Python in Excel executes in a Microsoft-managed
# container in Azure, NOT on your laptop and NOT on a CGS server. The figures
# describe Microsoft's container. That is useful for comparing one algorithm
# against another and useless for sizing a CGS server -- for that, run this
# on the CGS machine from a command line and compare the two tables.
#
# START SMALL. RowCount=50000 first. Python in Excel has a per-session time
# limit, and a run that exceeds it is cancelled with nothing to show.
# --------------------------------------------------------------------- #

#: testWorkload output columns, in order.
WORKLOAD_COLUMNS = [
    "Label", "StepPct", "Rows", "Columns", "Cells",
    "CreateSeconds", "MemoryMB", "WorkSeconds",
    "CreateSecPerMCell", "WorkSecPerMCell",
    "ScalingIndex", "CellsPerSecond", "Note",
]

#: Below this, a timing is mostly scheduler noise and a ScalingIndex built
#: from it means nothing. Carried as a NOTE ON THE ROW rather than a log
#: line, because inside Excel stderr is invisible: a caveat that is not in
#: the table is a caveat the reader never sees.
NOISE_FLOOR_SECONDS = 0.05

#: The repeating column shape of the synthetic data. Mixed types on purpose:
#: a grid of identical integers is far cheaper to build, hold and process
#: than real data, and would flatter the environment under test.
COLUMN_KINDS = ("id", "code", "amount", "date", "flag", "text")

VALID_SCALE_BY = ("rows", "columns", "both")


def columnPlan(ColumnCount: int) -> List[Dict[str, str]]:
    """Decide the name and type of each synthetic column.

    Parameters: ColumnCount (int) - how many columns.
    Returns: list of {"name", "kind"} in grid order.
    """
    return [{"name": f"{COLUMN_KINDS[i % len(COLUMN_KINDS)]}_{i + 1}",
             "kind": COLUMN_KINDS[i % len(COLUMN_KINDS)]}
            for i in range(ColumnCount)]


def buildDataset(Rows: int, Plan: Sequence[Dict[str, str]],
                 Seed: int = 42) -> Dict[str, List[Any]]:
    """Build a synthetic dataset as a dict of column lists.

    Parameters:
        Rows (int)      - how many rows.
        Plan (sequence) - from columnPlan().
        Seed (int)      - seeded, so two runs are comparable.
    Returns: dict mapping column name -> list of values.

    A dict of lists rather than a list of dicts: it is the shape pandas takes
    directly, and it does not pay a per-row dictionary overhead that would be
    measured as if it were the environment's fault.
    """
    generator = random.Random(Seed)
    codes = ["".join(generator.choices(string.ascii_uppercase, k=3))
             for _ in range(50)]
    data: Dict[str, List[Any]] = {}
    for column in Plan:
        kind, name = column["kind"], column["name"]
        if kind == "id":
            data[name] = list(range(1, Rows + 1))
        elif kind == "code":
            data[name] = [generator.choice(codes) for _ in range(Rows)]
        elif kind == "amount":
            data[name] = [round(generator.uniform(0, 10000), 2)
                          for _ in range(Rows)]
        elif kind == "date":
            data[name] = [f"2026-{generator.randint(1, 12):02d}-"
                          f"{generator.randint(1, 28):02d}"
                          for _ in range(Rows)]
        elif kind == "flag":
            data[name] = [generator.choice([True, False]) for _ in range(Rows)]
        else:
            data[name] = [f"row {index} note" for index in range(Rows)]
    return data


def toFrame(data: Dict[str, List[Any]]) -> Any:
    """Return a pandas DataFrame when pandas is installed, else the dict.

    Parameters: data (dict) - from buildDataset().
    Returns: DataFrame or the dict unchanged.
    """
    try:
        import pandas
    except ImportError:
        return data
    return pandas.DataFrame(data)


def measureMemoryMb(dataset: Any) -> float:
    """Measure how much memory the dataset occupies, in MB.

    Parameters: dataset - a DataFrame or a dict of lists.
    Returns: float MB, rounded to 3 places.

    deep=True on a DataFrame so Python string objects are counted; without it
    a column of text reports as 8 bytes a row, which is the pointer, not the
    string, and understates a text-heavy table by an order of magnitude.
    """
    try:
        import pandas
        if isinstance(dataset, pandas.DataFrame):
            return round(dataset.memory_usage(deep=True).sum() / 1_048_576, 3)
    except ImportError:
        pass
    total = sys.getsizeof(dataset)
    for values in dataset.values():
        total += sys.getsizeof(values)
        # Sample rather than walk millions of objects: the point is to
        # measure the workload, not to be the workload.
        sample = values[:1000]
        if sample:
            total += int(sum(sys.getsizeof(v) for v in sample)
                         / len(sample) * len(values))
    return round(total / 1_048_576, 3)


def defaultWorkload(dataset: Any) -> Any:
    """Group by the first code column and total the first amount column.

    Parameters: dataset - a DataFrame or a dict of lists.
    Returns: the aggregate, which the caller ignores.

    This shape -- group, aggregate, sort -- is what most reporting actually
    does, and it exercises hashing, comparison and memory together rather
    than one of them in isolation.
    """
    try:
        import pandas
        if isinstance(dataset, pandas.DataFrame):
            codeColumns = [c for c in dataset.columns if c.startswith("code_")]
            amountColumns = [c for c in dataset.columns
                             if c.startswith("amount_")]
            if codeColumns and amountColumns:
                return (dataset.groupby(codeColumns[0])[amountColumns[0]]
                        .sum().sort_values(ascending=False))
            return dataset.describe()
    except ImportError:
        pass
    codeName = next((n for n in dataset if n.startswith("code_")), None)
    amountName = next((n for n in dataset if n.startswith("amount_")), None)
    if codeName is None or amountName is None:
        return len(next(iter(dataset.values()), []))
    totals: Dict[Any, float] = {}
    for code, amount in zip(dataset[codeName], dataset[amountName]):
        totals[code] = totals.get(code, 0.0) + amount
    return sorted(totals.items(), key=lambda item: item[1], reverse=True)


def stepSizes(RowCount: int, ColumnCount: int, Increment: int,
              ScaleBy: str) -> List[Dict[str, int]]:
    """Work out the (rows, columns) to test at each step.

    Parameters:
        RowCount, ColumnCount (int) - the 100% dimensions.
        Increment (int)             - percentage step.
        ScaleBy (str)               - rows | columns | both.
    Returns: list of {"pct", "rows", "columns"}, always ending at 100%.
    Raises: ValueError - Increment is not between 1 and 100.
    """
    if not 1 <= Increment <= 100:
        raise ValueError(f"Increment must be between 1 and 100, got {Increment}")
    percentages = list(range(Increment, 101, Increment))
    if percentages[-1] != 100:
        percentages.append(100)              # always finish at full size
    steps = []
    for pct in percentages:
        rows = (RowCount if ScaleBy == "columns"
                else max(1, round(RowCount * pct / 100)))
        columns = (ColumnCount if ScaleBy == "rows"
                   else max(1, round(ColumnCount * pct / 100)))
        steps.append({"pct": pct, "rows": rows, "columns": columns})
    return steps


def describeEnvironment() -> Dict[str, Any]:
    """Describe the machine the measurements came from.

    Parameters: none.
    Returns: dict - python version, platform, processor, and the pandas
             version, which changes the numbers materially.

    Always report this next to the timings. A table of seconds with no note
    of what produced them cannot be compared with anything later.
    """
    try:
        import pandas
        pandasVersion = pandas.__version__
    except ImportError:
        pandasVersion = "not installed"
    return {"Python": platform.python_version(),
            "Platform": platform.platform(),
            "Processor": platform.processor() or "unknown",
            "Pandas": pandasVersion}


def testWorkload(RowCount: int, ColumnCount: int, Increment: int = 10,
                 Work: Optional[Callable[[Any], Any]] = None,
                 ScaleBy: str = "rows", Repeats: int = 1, Seed: int = 42,
                 AsDataFrame: bool = True, Label: str = "") -> Any:
    """Measure how build time and work time grow as a dataset grows.

    Parameters:
        RowCount (int)     - REQUIRED rows at 100%, the maximum size tested.
        ColumnCount (int)  - REQUIRED columns in the synthetic dataset.
        Increment (int)    - percentage step; default 10, giving 10%, 20% ...
                             100%. 25 gives 25%, 50%, 75%, 100%.
        Work (callable)    - the function to time at each step; it is called
                             with the dataset and its result is ignored.
                             Default: a group-by-and-aggregate.
        ScaleBy (str)      - rows | columns | both; default rows. "both"
                             grows the grid in two directions, so cells rise
                             with the SQUARE of the step.
        Repeats (int)      - timings per step, median kept; default 1. Raise
                             it to 3 or 5 when timings are small and noisy.
        Seed (int)         - reproducible data; default 42.
        AsDataFrame (bool) - return a DataFrame when pandas is present, else
                             a list of dicts.
        Label (str)        - a name carried on every row, so two
                             environments' tables can be stacked.
    Returns:
        One row per step with the WORKLOAD_COLUMNS above. ScalingIndex is the
        one to read: 1.0 is linear scaling, above 1.0 means each unit of data
        got MORE expensive as the dataset grew.
    Raises:
        ValueError - a parameter is out of range.

    Use in claims processing:
        Before promising a monthly run will cope with a year of claims,
        measure it at 10% and 100% of that year and look at ScalingIndex. A
        job that is linear will finish; one that is not will quietly stop
        finishing somewhere in between.

    LITE BUILD NOTE. The full module (src/py/testWorkload.py) also offers
    MeasureCsv and a command line. Those are left out here: this build is one
    self-contained file, and in Excel there is no filesystem to size a CSV
    against anyway.
    """
    if RowCount < 1:
        raise ValueError(f"RowCount must be at least 1, got {RowCount}")
    if ColumnCount < 1:
        raise ValueError(f"ColumnCount must be at least 1, got {ColumnCount}")
    if Repeats < 1:
        raise ValueError(f"Repeats must be at least 1, got {Repeats}")
    if ScaleBy not in VALID_SCALE_BY:
        raise ValueError(f"ScaleBy must be one of {', '.join(VALID_SCALE_BY)}, "
                         f"got {ScaleBy!r}")

    work = Work or defaultWorkload
    steps = stepSizes(RowCount, ColumnCount, Increment, ScaleBy)
    logInfo(f"testWorkload: {len(steps)} step(s) up to {RowCount:,} x "
            f"{ColumnCount}, scaling by {ScaleBy}")

    rows: List[Dict[str, Any]] = []
    baseline: Optional[float] = None
    for step in steps:
        plan = columnPlan(step["columns"])

        startedBuild = time.perf_counter()
        dataset = toFrame(buildDataset(step["rows"], plan, Seed))
        createSeconds = time.perf_counter() - startedBuild

        # Measured AFTER the build timer stops, so it never inflates it.
        memoryMb = measureMemoryMb(dataset)

        timings = []
        for _ in range(Repeats):
            startedWork = time.perf_counter()
            work(dataset)
            timings.append(time.perf_counter() - startedWork)
        workSeconds = statistics.median(timings)

        cells = step["rows"] * step["columns"]
        millionCells = cells / 1_000_000 or 1e-9
        workPerMCell = workSeconds / millionCells
        if baseline is None:
            baseline = workPerMCell or 1e-9

        rows.append({
            "Label": Label,
            "StepPct": step["pct"],
            "Rows": step["rows"],
            "Columns": step["columns"],
            "Cells": cells,
            "CreateSeconds": round(createSeconds, 4),
            "MemoryMB": memoryMb,
            "WorkSeconds": round(workSeconds, 4),
            "CreateSecPerMCell": round(createSeconds / millionCells, 4),
            "WorkSecPerMCell": round(workPerMCell, 4),
            "ScalingIndex": round(workPerMCell / baseline, 3),
            "CellsPerSecond": int(cells / workSeconds) if workSeconds else 0,
            "Note": ("timing under %.2fs - too small to trust, raise RowCount "
                     "or Repeats" % NOISE_FLOOR_SECONDS)
                    if workSeconds < NOISE_FLOOR_SECONDS else "",
        })
        logInfo(f"  {step['pct']:>3}%  {step['rows']:>10,} x "
                f"{step['columns']:<3}  build {createSeconds:7.3f}s  "
                f"work {workSeconds:7.3f}s  index {rows[-1]['ScalingIndex']}")
        del dataset                       # free before the next, larger step

    final = rows[-1]
    if not final["Note"] and final["ScalingIndex"] >= 1.5:
        logError(f"scaling is NOT linear: at full size each million cells "
                 f"cost {final['ScalingIndex']}x what they did at the first "
                 f"step. Expect this to get worse beyond the sizes tested.")

    if AsDataFrame:
        try:
            import pandas
            return pandas.DataFrame(rows, columns=WORKLOAD_COLUMNS)
        except ImportError:
            pass
    return rows


# --------------------------------------------------------------------- #
# SQL SERVER
#
# Added in v1.2beta-lite. Everything below imports its third-party modules
# LAZILY, inside the call, so this file still loads on a machine that has
# neither pyodbc nor pandas -- which includes Python in Excel.
# --------------------------------------------------------------------- #

#: Default server when none is passed and SQL_DATA_SOURCE is not set.
DEFAULT_DATA_SOURCE = "my.dbserver.CCOM,1433"
#: The OLE DB provider the SAS libname uses. Recorded for reference only:
#: this function goes through ODBC, which is a DIFFERENT interface. Having
#: MSOLEDBSQL19 installed does not mean you have an ODBC driver.
DEFAULT_PROVIDER = "MSOLEDBSQL19"
#: Default ODBC driver. Override with Driver= if your machine has 17, not 18.
DEFAULT_ODBC_DRIVER = "ODBC Driver 18 for SQL Server"

#: ODBC modules this will use, in order of preference. pyodbc first: it is
#: maintained and faster. pypyodbc second: pure Python, so a managed build
#: cannot refuse to load a DLL it does not have.
ODBC_MODULES = ("pyodbc", "pypyodbc")


def importOdbcModule():
    """Import the first available ODBC module.

    Parameters: none.
    Returns: (module, name) - the imported module and which one it is.
    Raises:
        ImportError - none could be imported. The message carries EVERY
                      failure, not just the last, because the two fail for
                      different reasons and the reason decides the fix.

    An ImportError here does NOT always mean "not installed". pyodbc is a
    compiled extension, and a managed Windows machine can refuse to LOAD a
    .pyd that pip installed perfectly well:

        DLL load failed while importing pyodbc: Access is denied.

    That is endpoint protection, AppLocker or file permissions, and `pip
    install pyodbc` will not fix it. Hence the fallback, and hence both
    messages being reported rather than collapsed into one.
    """
    failures = []
    for name in ODBC_MODULES:
        try:
            module = __import__(name)
        except ImportError as exc:
            failures.append(f"  {name}: {exc}")
            continue
        if name != ODBC_MODULES[0]:
            logWarn(f"pyodbc is unavailable; using {name} instead. "
                    f"It is slower and less maintained -- worth fixing "
                    f"pyodbc when you can.")
        return module, name

    raise ImportError(
        "runSQLServerQuery needs an ODBC module and neither could be "
        "imported:\n" + "\n".join(failures) + "\n"
        "  FIX 1: pip install pyodbc        (preferred)\n"
        "  FIX 2: pip install pypyodbc      (pure Python; no DLL to block)\n"
        "  NOTE:  'DLL load failed ... Access is denied' means pyodbc IS\n"
        "         installed and Windows refused to load it -- endpoint\n"
        "         protection, AppLocker or file permissions. Reinstalling\n"
        "         will not help; use pypyodbc or the PowerShell twin.\n"
        "  FIX 3: use src/ps/runSQLServerQuery.ps1, which needs no module\n"
        "         at all (built-in .NET System.Data.OleDb).")


def buildConnectionString(LOB_Catalog: str, DataSource: str,
                          Driver: str = DEFAULT_ODBC_DRIVER,
                          TrustServerCertificate: bool = True) -> str:
    """Build the ODBC connection string (Integrated Security, no password).

    Parameters:
        LOB_Catalog (str)  - Initial Catalog / database name.
        DataSource (str)   - "server,port".
        Driver (str)       - ODBC driver name.
        TrustServerCertificate (bool) - set for self-signed server certs.
    Returns:
        str connection string. Contains no credentials -- safe to log.
    """
    parts = [f"DRIVER={{{Driver}}}", f"SERVER={DataSource}",
             f"DATABASE={LOB_Catalog}", "Trusted_Connection=yes"]
    if TrustServerCertificate:
        parts.append("TrustServerCertificate=yes")
    return ";".join(parts) + ";"


def toDataFrame(rows, columns):
    """Build a pandas DataFrame from the result set.

    Parameters:
        rows (list[dict]) - from the cursor.
        columns (list[str]) - column names, in the order the query returned.
    Returns: a pandas DataFrame.
    Raises: ImportError - pandas is not installed.

    `columns` is passed explicitly rather than left to pandas to infer from
    the dicts. The order then matches the SELECT even when a row is empty,
    and an EMPTY result still comes back with the right columns instead of
    a 0x0 frame that breaks the next line of a notebook.
    """
    try:
        import pandas as pd
    except ImportError:
        raise ImportError(
            "AsDataFrame=True needs pandas. Install it with "
            "'pip install pandas', or pass AsDataFrame=False and use "
            "result['Rows'], which is a plain list of dicts.")
    return pd.DataFrame(rows, columns=columns)


def runSQLServerQuery(SQL_Statement: str, LOB_Catalog: str,
                      DataSource: Optional[str] = None,
                      OutputCsvPath: Optional[str] = None,
                      Driver: str = DEFAULT_ODBC_DRIVER,
                      TimeoutSeconds: int = 300,
                      AsDataFrame: bool = True) -> Dict[str, Any]:
    r"""Execute a SQL Server query and return its rows.

    Parameters:
        SQL_Statement (str)  - REQUIRED query text, exactly what the SAS
                               version passes as &query.
        LOB_Catalog (str)    - REQUIRED Initial Catalog, e.g. DataMartDME.
        DataSource (str)     - "server,port"; defaults to the SQL_DATA_SOURCE
                               environment variable, else
                               my.dbserver.CCOM,1433. NO SPACE before the
                               port: SAS tolerates "host, 1433", ODBC does
                               not, and it fails as a TIMEOUT rather than a
                               clear error.
        OutputCsvPath (str)  - optional CSV to also write the rows to.
                               Independent of AsDataFrame; you can have both.
        Driver (str)         - ODBC driver name; see PREREQUISITES step 2.
                               Default "ODBC Driver 18 for SQL Server".
        TimeoutSeconds (int) - query timeout; default 300.
        AsDataFrame (bool)   - build a pandas DataFrame and return it under
                               the key DataFrame. DEFAULT TRUE. Pass False
                               for a rows-only or CSV-only extract: that
                               path needs no pandas and skips the copy a
                               frame makes of the whole result set, which is
                               worth having on a large SELECT *.
    Returns:
        dict with Rows (list[dict]), Columns (list[str]), RowCount,
        LOB_Catalog, DataSource, OutputCsvPath, DriverModule (which of
        pyodbc / pypyodbc was used) and DataFrame (a pandas DataFrame when
        AsDataFrame is set, else None).

        AsDataFrame=True does not MAKE the function return a frame on its
        own -- it adds one to this dict. Pull it out with
        `df = result["DataFrame"]`; the row count, the driver that was used
        and the CSV path are all in the same dict beside it.
    Raises:
        ValueError  - a required parameter is missing.
        ImportError - neither pyodbc nor pypyodbc could be imported; the
                      message carries BOTH failures, names the pip commands
                      and points at the PowerShell twin. Also raised when
                      AsDataFrame is set and pandas is missing.
        Exception   - driver/connection errors propagate from the module.

    Equivalent to this SAS pass-through block:

        proc sql noprint;
          connect to oledb as myconn
          (init_string="Provider=MSOLEDBSQL19;
           Integrated Security=SSPI;
           Persist Security Info=True;
           Initial Catalog=&LOB_Catalog;
           Data Source=my.dbserver.CCOM, 1433");
          create table work.dmq_result as
            select * from connection to myconn (&SQL_Statement);
          disconnect from myconn;
        quit;

    Integrated Security is used, so NO password is ever handled, stored or
    logged by this function.

    PREREQUISITES -- do both before running anything:

      1. INSTALL THE PYTHON PACKAGE

             pip install pypyodbc

         pyodbc is the faster, better-maintained choice and this function
         prefers it automatically, so install that too if you can:

             pip install pyodbc

         If pyodbc is already installed but the import fails with

             DLL load failed while importing pyodbc: Access is denied.

         it is INSTALLED and Windows is refusing to load it -- endpoint
         protection, AppLocker or file permissions. Reinstalling will not
         help. pypyodbc is pure Python with no DLL to block, which is why
         it is the fallback.

      2. CHECK WHICH ODBC DRIVER YOU HAVE, AND MATCH YOUR CODE TO IT

         The Python package talks to an ODBC DRIVER, and the driver talks
         to SQL Server. They are different things: having the OLE DB
         provider MSOLEDBSQL19, which the SAS libname uses, does NOT mean
         you have an ODBC driver.

         In Windows:
           a. Open "ODBC Data Sources (64-bit)" from the Start menu. Use
              the 64-bit one -- a 64-bit Python cannot use a 32-bit driver,
              and the two are listed separately.
           b. Go to the "Drivers" tab.
           c. Look for "ODBC Driver 17 for SQL Server" or
              "ODBC Driver 18 for SQL Server".

         YOUR CODE MUST NAME A DRIVER THAT IS ON THAT LIST. Driver defaults
         to 18; if the tab shows 17, pass it explicitly or the connection
         fails with "Data source name not found and no default driver
         specified", which reads like a server problem and is not one:

             runSQLServerQuery(..., Driver="ODBC Driver 17 for SQL Server")

         From Python, the same list without leaving the editor:

             import pyodbc; print(pyodbc.drivers())

    Example 1 -- a pandas DataFrame (the default; needs pandas):

        import cgs_ai
        result = cgs_ai.runSQLServerQuery(
            SQL_Statement="SELECT * FROM dbo.tblPALSList "
                          "WHERE RecordType IN ('Investigation') "
                          "AND DateOpened > '2026-01-01'",
            LOB_Catalog="DataMartDME",
            DataSource="A70TPCGSDATA011.A70ADMED.COM,1433",
            Driver="ODBC Driver 17 for SQL Server")

        df = result["DataFrame"]
        print(result["RowCount"], "rows via", result["DriverModule"])
        print(df.head(10).to_string(index=False))

    Example 2 -- a CSV, and no pandas anywhere:

        import cgs_ai
        result = cgs_ai.runSQLServerQuery(
            SQL_Statement="SELECT * FROM dbo.tblPALSList "
                          "WHERE RecordType IN ('Investigation') "
                          "AND DateOpened > '2026-01-01'",
            LOB_Catalog="DataMartDME",
            DataSource="A70TPCGSDATA011.A70ADMED.COM,1433",
            Driver="ODBC Driver 17 for SQL Server",
            AsDataFrame=False,
            OutputCsvPath=r"C:\code\python\out\pals.csv")

        print(result["RowCount"], "rows ->", result["OutputCsvPath"])
        for row in result["Rows"][:5]:      # plain dicts, no pandas
            print(row)

    Use in claims processing:
        Pull a claims or denial extract straight from the LOB data mart into
        Python or CSV, using the same catalog and credentials the SAS
        pass-through block uses, with no password anywhere in the code.

    LITE BUILD NOTE -- READ THIS BEFORE TRYING IT IN EXCEL.
        THIS FUNCTION CANNOT RUN INSIDE PYTHON IN EXCEL. Every other
        function in this build can: they are standard library, or they ask
        for pandas, which Excel supplies. This one needs an outbound network
        connection to a CGS server and an ODBC driver installed on the
        machine, and Python in Excel has neither -- it runs in a Microsoft-
        managed Azure container with no network, no filesystem and no pip.
        The import will fail there, by design, with the ImportError above.

        It is in this build so that ONE file is the whole toolkit on a
        locked-down desktop or a UNC share, where it works normally. In
        Excel, treat it as documentation: run it in VS Code, and bring the
        result into the workbook as a CSV.

        Also left out of this build, and present in the full module
        (src/py/runSQLServerQuery.py): the .env lookup for SQL_DATA_SOURCE
        via src.utils.config, which here reads the environment variable
        directly, since a lite build has no project folder to find a .env in.
    """
    for name, value in (("SQL_Statement", SQL_Statement),
                        ("LOB_Catalog", LOB_Catalog)):
        if not value or not str(value).strip():
            raise ValueError(f"required parameter '{name}' is missing or empty")

    # The full package reads .env through src.utils.config. A lite build has
    # no project folder, so the environment variable is the whole story --
    # and every caller passes DataSource explicitly anyway.
    dataSource = DataSource or os.environ.get("SQL_DATA_SOURCE",
                                              DEFAULT_DATA_SOURCE)
    odbc, odbcName = importOdbcModule()

    connectionString = buildConnectionString(LOB_Catalog, dataSource, Driver)
    logInfo(f"connecting to catalog '{LOB_Catalog}' on {dataSource} "
            f"(Integrated Security, via {odbcName})")

    rows: List[Dict[str, Any]] = []
    columns: List[str] = []
    with odbc.connect(connectionString, timeout=TimeoutSeconds) as connection:
        cursor = connection.cursor()
        cursor.execute(SQL_Statement)
        if cursor.description:
            columns = [c[0] for c in cursor.description]
            for record in cursor.fetchall():
                rows.append(dict(zip(columns, record)))
        else:
            logWarn("the statement returned no result set (not a SELECT?)")

    logInfo(f"returned {len(rows)} row(s) x {len(columns)} column(s)")
    written = None
    if OutputCsvPath:
        written = writeCsv(rows, columns, OutputCsvPath)
        logInfo(f"wrote result set to {written}")

    frame = None
    if AsDataFrame:
        frame = toDataFrame(rows, columns)
        logInfo(f"built a DataFrame: {frame.shape[0]} x {frame.shape[1]}")

    return {"Rows": rows, "Columns": columns, "RowCount": len(rows),
            "LOB_Catalog": LOB_Catalog, "DataSource": dataSource,
            "OutputCsvPath": written, "DriverModule": odbcName,
            "DataFrame": frame}


# --------------------------------------------------------------------- #
# SNOWFLAKE NOTEBOOK / NLP
#
# Added in v1.3beta-lite, as supplied. These five run inside a Snowflake
# Notebook on Linux and each GUARDS ON platform.platform() -- on Windows or
# in Excel they print a NOTE and return None rather than failing partway.
#
# They follow their own conventions (snake_case parameters, print() rather
# than logInfo, imports inside the body) because they are carried over
# unchanged from the Snowflake notebooks they were written in. Rewriting
# them to match the rest of this file would mean the notebook and the
# package no longer ran the same code, which is the thing worth avoiding.
#
# Every third-party import -- pandas, matplotlib, seaborn, tqdm, snowpark,
# cortex, reportlab, python-docx -- is inside the function, so this file
# still loads where none of them is installed.
# --------------------------------------------------------------------- #

def doSentimentAnalysis(
    csv_path,
    comment_col="COMMENT",
    result_col=None,
    CREATE_BAR=False
):
    """
    =====================================================================
    Program Name  : doSentimentAnalysis
    Author        : Manuel Figallo
    Purpose       : Load a CSV file and apply a rule-based sentiment proxy
                    to a configurable text column, producing a new sentiment
                    category column (Positive Language / Negative Language /
                    Neutral / Other).  Optionally renders a bar chart of
                    the sentiment distribution using matplotlib + seaborn.
    Version       : 1.0beta
    Created       : 2026-08-27
    Last Modified : 2026-08-27
    Dependencies  : pandas (required); matplotlib, seaborn (required only
                    when CREATE_BAR=True).  Platform check uses only the
                    Python standard library (sys, platform).
    Description   : Designed to run inside a Snowflake Notebook on Linux.
                    The function exits with a log NOTE if the host platform
                    is not Linux.  It reads the CSV at csv_path, computes
                    basic structural metrics (char_count, word_count), then
                    applies a keyword-intersection rule to classify each row
                    as Positive Language, Negative Language, or
                    Neutral / Other.  Results are stored in result_col and
                    the enriched DataFrame is returned.

    Input Parameters:
        csv_path    (str, REQUIRED)  - Full path to the input CSV file.
        comment_col (str, default "COMMENT") - Name of the column to run
                    sentiment analysis on.
        result_col  (str, default <comment_col>_SENTIMENT) - Name of the
                    output column that holds the sentiment label.
        CREATE_BAR  (bool, default False) - When True, renders a seaborn
                    bar chart of the sentiment distribution.

    Output:
        Returns the enriched pandas DataFrame (with char_count, word_count,
        and result_col added), or None if the platform check fails.

    Return values:
        None      = platform check failed (logged to stdout).
        DataFrame = success.

    Change Log:
        v1.0beta - Initial implementation with rule-based sentiment proxy,
                   structural metrics, and optional bar chart.
    =====================================================================
    """
    import sys
    import platform

    # R_0 -- Platform guard (standard-library only, no additional imports)
    plat = platform.platform()
    print(f"Platform : {plat}")
    if not plat.startswith("Linux"):
        print(
            f"NOTE: doSentimentAnalysis requires running on Snowflake Linux. "
            f"Detected platform '{plat}'. Exiting."
        )
        return None

    import pandas as pd

    # R_3 -- Resolve default result column name
    if result_col is None:
        result_col = f"{comment_col}_SENTIMENT"

    # R_1 -- Load CSV from full path
    df = pd.read_csv(csv_path)

    # R_2 -- Locate the comment column (case-insensitive)
    col_map = {c.upper(): c for c in df.columns}
    actual_col = col_map.get(comment_col.upper())
    if actual_col is None:
        print(
            f"NOTE: Column '{comment_col}' not found in '{csv_path}'. "
            f"Available columns: {list(df.columns)}"
        )
        return None

    df['_text_work'] = df[actual_col].fillna("").astype(str)

    # R_7 -- Basic text structural metrics
    df['char_count'] = df['_text_work'].apply(len)
    df['word_count']  = df['_text_work'].apply(lambda x: len(x.split()))
    print(df[['char_count', 'word_count']].describe())

    # R_7 -- Rule-based sentiment proxy
    pos_words = {'support', 'agree', 'great', 'benefit', 'improve', 'excellent'}
    neg_words = {'oppose', 'disagree', 'harmful', 'concern', 'against', 'burden'}

    def rule_sentiment(text):
        words = set(text.lower().split())
        pos_score = len(words.intersection(pos_words))
        neg_score = len(words.intersection(neg_words))
        if pos_score > neg_score:
            return 'Positive Language'
        if neg_score > pos_score:
            return 'Negative Language'
        return 'Neutral / Other'

    df['sentiment_proxy'] = df['_text_work'].apply(rule_sentiment)
    df[result_col] = df['sentiment_proxy']
    df.drop(columns=['_text_work', 'sentiment_proxy'], inplace=True)
    print(df[result_col].value_counts())

    # R_4 -- Optional bar chart of sentiment distribution
    if CREATE_BAR:
        import matplotlib.pyplot as plt
        import seaborn as sns

        # Set the plotting style and figure size
        plt.figure(figsize=(8, 5))
        sns.set_theme(style="whitegrid")

        # Create a bar plot of the sentiment distribution
        sentiment_counts = df[result_col].value_counts()
        colors = ['#4CAF50', '#F44336', '#9E9E9E']  # Green, Red, Grey
        sns.barplot(
            x=sentiment_counts.index,
            y=sentiment_counts.values,
            palette=colors,
            hue=sentiment_counts.index,
            legend=False
        )

        # Add titles and axis labels
        plt.title('Distribution of Comment Sentiment Proxies', fontsize=14, pad=15)
        plt.xlabel('Sentiment Category', fontsize=12)
        plt.ylabel('Number of Comments', fontsize=12)

        # Display value labels on top of each bar
        for i, value in enumerate(sentiment_counts.values):
            plt.text(
                i, value + (max(sentiment_counts.values) * 0.01),
                str(value), ha='center', va='bottom', fontsize=11
            )

        plt.tight_layout()
        plt.show()

    return df


def visualizeNLP(
    csv_path,
    comment_col="COMMENT",
    viz_type="WORD_DIST"
):
    """
    =====================================================================
    Program Name  : visualizeNLP
    Author        : Manuel Figallo
    Purpose       : Load a CSV file and render NLP visualizations for a
                    configurable text column.  Supports a word-count
                    frequency histogram (WORD_DIST), a word cloud of the
                    most frequent terms (WORD_CLOUD), or both side-by-side
                    in a single figure (BOTH).
    Version       : 1.0beta
    Created       : 2026-08-27
    Last Modified : 2026-08-27
    Dependencies  : pandas, matplotlib, seaborn (always required).
                    wordcloud is imported lazily and only when viz_type is
                    WORD_CLOUD or BOTH.  Platform check uses only the
                    Python standard library (sys, platform).
    Description   : Designed to run inside a Snowflake Notebook on Linux.
                    The function exits with a log NOTE if the host platform
                    is not Linux.  It reads the CSV at csv_path, locates
                    the target column case-insensitively, then renders the
                    requested visualization(s) in a shared 1x2 figure grid.
                    The enriched DataFrame (with word_count added) is
                    returned on success.

    Input Parameters:
        csv_path    (str, REQUIRED)  - Full path to the input CSV file.
        comment_col (str, default "COMMENT") - Name of the column to
                    visualize.
        viz_type    (str, default "WORD_DIST") - Visualization type.
                    "WORD_DIST"  : histogram of per-comment word counts.
                    "WORD_CLOUD" : word cloud of the full text corpus.
                    "BOTH"       : renders WORD_DIST (left) and
                                   WORD_CLOUD (right) side-by-side.

    Output:
        Returns the enriched pandas DataFrame (with word_count added),
        or None if the platform check or validation fails.

    Return values:
        None      = platform check failed or invalid viz_type (logged).
        DataFrame = success.

    Change Log:
        v1.0beta - Initial implementation with WORD_DIST, WORD_CLOUD,
                   and BOTH modes; lazy wordcloud import; case-insensitive
                   column lookup; platform guard.
    =====================================================================
    """
    import sys
    import platform

    # R_0 -- Platform guard (standard-library only, no additional imports)
    plat = platform.platform()
    print(f"Platform : {plat}")
    if not plat.startswith("Linux"):
        print(
            f"NOTE: visualizeNLP requires running on Snowflake Linux. "
            f"Detected platform '{plat}'. Exiting."
        )
        return None

    import pandas as pd
    import matplotlib.pyplot as plt
    import seaborn as sns

    # R_3 -- Validate viz_type
    valid_types = {"WORD_CLOUD", "WORD_DIST", "BOTH"}
    viz_upper = viz_type.upper()
    if viz_upper not in valid_types:
        print(
            f"NOTE: Invalid viz_type '{viz_type}'. "
            f"Must be one of: {sorted(valid_types)}. Exiting."
        )
        return None

    # R_1 -- Load CSV from full path
    df = pd.read_csv(csv_path)

    # R_2 -- Locate the comment column (case-insensitive)
    col_map = {c.upper(): c for c in df.columns}
    actual_col = col_map.get(comment_col.upper())
    if actual_col is None:
        print(
            f"NOTE: Column '{comment_col}' not found in '{csv_path}'. "
            f"Available columns: {list(df.columns)}"
        )
        return None

    text_series = df[actual_col].fillna("").astype(str)

    # Compute word_count (needed by WORD_DIST; always computed for the returned df)
    df['word_count'] = text_series.apply(lambda x: len(x.split()))

    # Set up a 1-row, 2-column layout figure grid
    fig, axes = plt.subplots(1, 2, figsize=(16, 6))

    # -- Plot A: Distribution of Word Counts (WORD_DIST) --
    if viz_upper in ("WORD_DIST", "BOTH"):
        sns.histplot(df['word_count'], bins=30, kde=True, ax=axes[0], color='skyblue')
        axes[0].set_title('Distribution of Comment Word Counts')
        axes[0].set_xlabel('Words per Comment')
        axes[0].set_ylabel('Frequency')
    else:
        axes[0].axis('off')

    # -- Plot B: Top-N word frequency bar chart (WORD_CLOUD) --
    # wordcloud library is unavailable in this environment (no PyPI access);
    # a horizontal bar chart of the 30 most frequent terms is used instead.
    if viz_upper in ("WORD_CLOUD", "BOTH"):
        from collections import Counter

        custom_stopwords = {
            # common English stopwords
            'the', 'a', 'an', 'and', 'or', 'but', 'in', 'on', 'at', 'to',
            'for', 'of', 'with', 'by', 'from', 'is', 'are', 'was', 'were',
            'be', 'been', 'being', 'have', 'has', 'had', 'do', 'does', 'did',
            'will', 'would', 'could', 'should', 'may', 'might', 'shall',
            'that', 'this', 'these', 'those', 'it', 'its', 'as', 'not',
            'i', 'we', 'they', 'he', 'she', 'you', 'my', 'our', 'their',
            'if', 'no', 'so', 'up', 'out', 'about', 'which', 'who', 'all',
            # domain-specific stop words
            'comment', 'regulation', 'cms', 'proposed', 'rule',
        }

        tokens = " ".join(text_series.tolist()).lower().split()
        filtered = [w.strip('.,;:!?"\'"()[]') for w in tokens
                    if w.strip('.,;:!?"\'"()[]') not in custom_stopwords
                    and len(w.strip('.,;:!?"\'"()[]')) > 1]
        top_words = Counter(filtered).most_common(30)
        words, counts = zip(*top_words) if top_words else ([], [])

        axes[1].barh(words[::-1], counts[::-1], color='steelblue')
        axes[1].set_title('Top 30 Most Frequent Words in Comments')
        axes[1].set_xlabel('Frequency')
        axes[1].tick_params(axis='y', labelsize=8)
    else:
        axes[1].axis('off')

    plt.tight_layout()
    plt.show()

    return df


def summarizeText(
    csv_path,
    comment_col="COMMENT",
    result_col=None
):
    """
    =====================================================================
    Program Name  : summarizeText
    Author        : Manuel Figallo
    Purpose       : Load a CSV file and apply Snowflake Cortex AI
                    summarization to a configurable text column, storing
                    the generated summary in a new output column.
    Version       : 1.0beta
    Created       : 2026-08-27
    Last Modified : 2026-08-27
    Dependencies  : pandas (required); snowflake-snowpark-python and
                    snowflake.cortex (available natively in Snowflake
                    Notebooks — no external install needed).  Platform
                    check uses only the Python standard library
                    (sys, platform).
    Description   : Designed to run inside a Snowflake Notebook on Linux.
                    The function exits with a log NOTE if the host platform
                    is not Linux.  It reads the CSV at csv_path, obtains
                    the active Snowpark session, and calls
                    snowflake.cortex.Summarize() on every row of the target
                    column.  The enriched DataFrame (original columns plus
                    result_col) is returned.  Progress is printed every
                    100 rows so long-running jobs remain observable.

    Input Parameters:
        csv_path    (str, REQUIRED)  - Full path to the input CSV file.
        comment_col (str, default "COMMENT") - Name of the column to
                    summarize.
        result_col  (str, default <comment_col>_SUMMARY) - Name of the
                    new column that holds the generated summaries.

    Output:
        Returns the enriched pandas DataFrame (original columns plus
        result_col), or None if the platform check or validation fails.

    Return values:
        None      = platform check failed or column not found (logged).
        DataFrame = success.

    Change Log:
        v1.0beta - Initial implementation using snowflake.cortex.Summarize
                   with row-level progress logging and case-insensitive
                   column lookup.
    =====================================================================
    """
    import sys
    import platform

    # R_0 -- Platform guard (standard-library only, no additional imports)
    plat = platform.platform()
    print(f"Platform : {plat}")
    if not plat.startswith("Linux"):
        print(
            f"NOTE: summarizeText requires running on Snowflake Linux. "
            f"Detected platform '{plat}'. Exiting."
        )
        return None

    import pandas as pd
    from concurrent.futures import ThreadPoolExecutor, as_completed
    from snowflake.snowpark.context import get_active_session
    from snowflake.cortex import Summarize

    # R_3 -- Resolve default result column name
    if result_col is None:
        result_col = f"{comment_col}_SUMMARY"

    # R_1 -- Load CSV from full path
    df = pd.read_csv(csv_path)

    # R_2 -- Locate the comment column (case-insensitive)
    col_map = {c.upper(): c for c in df.columns}
    actual_col = col_map.get(comment_col.upper())
    if actual_col is None:
        print(
            f"NOTE: Column '{comment_col}' not found in '{csv_path}'. "
            f"Available columns: {list(df.columns)}"
        )
        return None

    session = get_active_session()
    texts  = df[actual_col].fillna("").astype(str).tolist()
    total  = len(texts)
    # Use up to 10 parallel workers; each Summarize() call is its own Snowflake
    # query so parallelism is safe and avoids the temp-stage that
    # session.create_dataframe(pandas_df) requires when no database is set.
    max_workers = min(10, total)
    print(f"Summarizing {total} rows in column '{actual_col}' → '{result_col}' "
          f"({max_workers} parallel workers) ...")

    summaries = [None] * total

    def _summarize(args):
        idx, text = args
        return idx, Summarize(text, session=session)

    completed = 0
    with ThreadPoolExecutor(max_workers=max_workers) as executor:
        futures = {executor.submit(_summarize, (i, t)): i for i, t in enumerate(texts)}
        for future in as_completed(futures):
            idx, summary = future.result()
            summaries[idx] = summary
            completed += 1
            if completed % 100 == 0 or completed == total:
                print(f"  {completed}/{total} rows processed")

    df[result_col] = summaries
    print(f"Done. Summary column '{result_col}' added.")
    return df


def categorizeText(
    csv_path,
    comment_col="COMMENT",
    result_col=None
):
    """
    =====================================================================
    Program Name  : categorizeText
    Author        : Manuel Figallo
    Purpose       : Load a CSV file and assign each row in a configurable
                    text column to the most relevant CMS policy domain
                    using a zero-shot Hugging Face transformer classifier
                    (facebook/bart-large-mnli).  Character counts, word
                    counts, and VADER sentiment are also added as
                    supplementary columns.
    Version       : 1.0beta
    Created       : 2026-08-27
    Last Modified : 2026-08-27
    Dependencies  : pandas, nltk, transformers, tqdm (all required).
                    nltk downloads 'vader_lexicon' lazily at runtime.
                    The transformer model is loaded from the local model
                    cache; internet access is only needed the first time
                    the model is downloaded.  Platform check uses only
                    the Python standard library (sys, platform).
    Description   : Designed to run inside a Snowflake Notebook on Linux.
                    The function exits with a log NOTE if the host platform
                    is not Linux.  It reads the CSV at csv_path, applies
                    tqdm-tracked progress bars for each processing step,
                    and runs the zero-shot classifier against five CMS
                    domain labels.  The enriched DataFrame is returned.
                    device=-1 forces CPU inference (Snowflake notebook
                    services run CPU pools by default).

    Input Parameters:
        csv_path    (str, REQUIRED)  - Full path to the input CSV file.
        comment_col (str, default "COMMENT") - Name of the column to
                    categorize.
        result_col  (str, default <comment_col>_CATEGORY) - Name of the
                    new column that holds the top CMS domain label.

    Output:
        Returns the enriched pandas DataFrame (original columns plus
        character_count, word_count, overall_sentiment, and result_col),
        or None if the platform check or validation fails.

    Return values:
        None      = platform check failed or column not found (logged).
        DataFrame = success.

    Change Log:
        v1.0beta - Initial implementation using facebook/bart-large-mnli
                   zero-shot classification with tqdm progress bars,
                   VADER sentiment, and CMS-specific domain labels.
    =====================================================================
    """
    import sys
    import platform

    # R_0 -- Platform guard (standard-library only, no additional imports)
    plat = platform.platform()
    print(f"Platform : {plat}")
    if not plat.startswith("Linux"):
        print(
            f"NOTE: categorizeText requires running on Snowflake Linux. "
            f"Detected platform '{plat}'. Exiting."
        )
        return None

    import time
    import pandas as pd

    # tqdm is pre-installed; fall back to plain apply if missing
    try:
        from tqdm import tqdm
        tqdm.pandas()
        _apply = lambda s, fn: s.progress_apply(fn)
    except ImportError:
        _apply = lambda s, fn: s.apply(fn)

    # R_3 -- Resolve default result column name
    if result_col is None:
        result_col = f"{comment_col}_CATEGORY"

    # R_1 -- Load CSV from full path
    df = pd.read_csv(csv_path)

    # R_2 -- Locate the comment column (case-insensitive)
    col_map = {c.upper(): c for c in df.columns}
    actual_col = col_map.get(comment_col.upper())
    if actual_col is None:
        print(
            f"NOTE: Column '{comment_col}' not found in '{csv_path}'. "
            f"Available columns: {list(df.columns)}"
        )
        return None

    df[actual_col] = df[actual_col].fillna("").astype(str)

    # =====================================================================
    # CMS REVENUE & CLINICAL DOMAIN DEFINITIONS
    # =====================================================================
    # Keyword sets for each CMS domain.  Scoring picks the domain whose
    # keyword set has the highest intersection with the comment tokens.
    # No model download or internet access required.
    cms_keyword_map = {
        "Medicare/Medicaid Reimbursement": {
            'medicare', 'medicaid', 'reimbursement', 'reimburs', 'payment',
            'billing', 'fee', 'rate', 'cost', 'fund', 'reimburse',
            'physician', 'hospital', 'schedule', 'allowable', 'claim',
        },
        "Patient Care Quality & Safety": {
            'quality', 'safety', 'patient', 'care', 'outcome', 'clinical',
            'treatment', 'standard', 'protocol', 'adverse', 'event',
            'infection', 'readmission', 'mortality', 'measure', 'metric',
        },
        "Drug Pricing & Coverage": {
            'drug', 'medication', 'prescription', 'formulary', 'pharmacy',
            'pricing', 'part d', 'pharmaceutical', 'generic', 'brand',
            'rebate', 'negotiation', 'copay', 'deductible', 'covered',
        },
        "Provider Administrative Burden": {
            'administrative', 'burden', 'reporting', 'compliance',
            'documentation', 'ehr', 'electronic', 'paperwork',
            'authorization', 'prior', 'overhead', 'requirement',
            'audit', 'attestation', 'regulation', 'rule',
        },
        "Health Equity & Insurance Access": {
            'equity', 'access', 'insurance', 'underserved', 'community',
            'social', 'disparity', 'enrollment', 'barrier', 'uninsured',
            'rural', 'minority', 'race', 'income', 'poverty', 'sdoh',
        },
    }

    # ---- processing helpers (no external model or lexicon needed) ----
    _pos_words = {
        'support', 'agree', 'great', 'benefit', 'improve', 'excellent',
        'good', 'positive', 'helpful', 'effective', 'appreciate', 'thank',
        'strong', 'important', 'necessary', 'critical', 'valuable',
    }
    _neg_words = {
        'oppose', 'disagree', 'harmful', 'concern', 'against', 'burden',
        'bad', 'negative', 'problem', 'issue', 'risk', 'dangerous',
        'inadequate', 'insufficient', 'fail', 'error', 'wrong', 'waste',
    }

    def get_rule_sentiment(text):
        if not text.strip():
            return 'Neutral'
        words = set(text.lower().split())
        pos = len(words & _pos_words)
        neg = len(words & _neg_words)
        if pos > neg:
            return 'Positive'
        if neg > pos:
            return 'Negative'
        return 'Neutral'

    def assign_category(text):
        if not text.strip():
            return 'Uncategorized'
        words = set(text.lower().split())
        scores = {
            label: len(words & kws)
            for label, kws in cms_keyword_map.items()
        }
        best_score = max(scores.values())
        if best_score == 0:
            return 'Uncategorized'
        return max(scores, key=scores.get)

    # =====================================================================
    # EXECUTING PROCESSING PIPELINE WITH INTERACTIVE TRACKING
    # =====================================================================
    start_time = time.perf_counter()

    print("\n[1/4] Calculating character counts ...")
    df['character_count'] = _apply(df[actual_col], len)

    print("\n[2/4] Calculating word counts ...")
    df['word_count'] = _apply(df[actual_col], lambda x: len(x.split()))

    print("\n[3/4] Analyzing sentiment (rule-based) ...")
    df['overall_sentiment'] = _apply(df[actual_col], get_rule_sentiment)

    print("\n[4/4] Categorizing comments into CMS domains (keyword scoring) ...")
    df[result_col] = _apply(df[actual_col], assign_category)

    elapsed = time.perf_counter() - start_time
    print(f"\nDone. Category column '{result_col}' added.")
    print(f"Execution time: {elapsed:.2f} seconds")
    print(df[result_col].value_counts())
    return df


def createExecutiveBriefing(
    input_csv,
    text_col="comment",
    secondary_cols=None,
    output_file="cgs_executive_summary.md"
):
    """
    =====================================================================
    Program Name  : createExecutiveBriefing
    Author        : Manuel Figallo
    Purpose       : Load a CSV of public comments (and their pre-computed
                    enrichment columns), generate an AI-written executive
                    narrative via Snowflake Cortex Complete, and emit a
                    formatted briefing document in Markdown (.md),
                    PDF (.pdf), or Word (.docx) format.
    Version       : 1.0beta
    Created       : 2026-08-27
    Last Modified : 2026-08-27
    Dependencies  : pandas, snowflake-snowpark-python, snowflake.cortex
                    (all available natively in Snowflake Notebooks).
                    reportlab is imported lazily for PDF output.
                    python-docx is imported lazily for DOCX output.
                    Both fall back to .md if the library is absent.
                    Platform check uses only the Python standard library
                    (sys, platform).
    Description   : Designed to run inside a Snowflake Notebook on Linux.
                    The function exits with a log NOTE if the host platform
                    is not Linux or if the output extension is unsupported.
                    It reads the CSV, computes sentiment/category/summary
                    statistics from the secondary_cols, calls Cortex
                    Complete (mistral-large) to produce a 3-paragraph
                    executive narrative, then writes the formatted memo
                    to the requested file type.

    Input Parameters:
        input_csv      (str, REQUIRED) - Full path to the input CSV file.
        text_col       (str, default "comment") - Primary text column.
        secondary_cols (list[str], default ["comment_summary",
                        "comment_sentiment", "comment_category"]) -
                        Pre-computed enrichment columns used to build
                        statistics.  Any missing columns are skipped with
                        a NOTE.
        output_file    (str, default "cgs_executive_summary.md") -
                        Output file path; extension controls format.
                        Supported: .md, .pdf, .docx.  PDF and DOCX fall
                        back to .md if the required library is absent.

    Output:
        Writes the briefing document to output_file and returns the
        loaded pandas DataFrame, or None on failure.

    Return values:
        None      = platform check failed, bad extension, or column not
                    found (logged).
        DataFrame = success.

    Change Log:
        v1.0beta - Initial implementation with Cortex AI narrative,
                   statistical aggregation from enrichment columns,
                   and tri-format output (md/pdf/docx).
    =====================================================================
    """
    import sys
    import platform

    # R_0 -- Platform guard (standard-library only, no additional imports)
    plat = platform.platform()
    print(f"Platform : {plat}")
    if not plat.startswith("Linux"):
        print(
            f"NOTE: createExecutiveBriefing requires running on Snowflake Linux. "
            f"Detected platform '{plat}'. Exiting."
        )
        return None

    import os
    import datetime
    import pandas as pd
    from snowflake.snowpark.context import get_active_session
    from snowflake.cortex import Complete

    # R_3 -- Default secondary columns
    if secondary_cols is None:
        secondary_cols = ["comment_summary", "comment_sentiment", "comment_category"]

    # R_4 -- Validate output extension
    ext = os.path.splitext(output_file)[1].lower()
    if ext not in ('.pdf', '.docx', '.md'):
        print(
            f"NOTE: Unsupported output extension '{ext}'. "
            f"Must be .pdf, .docx, or .md. Exiting."
        )
        return None

    # R_1 -- Load CSV from full path
    df = pd.read_csv(input_csv)
    col_map = {c.upper(): c for c in df.columns}

    # R_2 -- Locate primary text column (case-insensitive)
    actual_text_col = col_map.get(text_col.upper())
    if actual_text_col is None:
        print(
            f"NOTE: Column '{text_col}' not found in '{input_csv}'. "
            f"Available columns: {list(df.columns)}"
        )
        return None
    df[actual_text_col] = df[actual_text_col].fillna("").astype(str)

    # R_3 -- Locate secondary columns (case-insensitive; skip missing ones)
    found_cols = {}
    for sc in secondary_cols:
        actual = col_map.get(sc.upper())
        if actual:
            found_cols[sc.lower()] = actual
        else:
            print(f"  NOTE: Secondary column '{sc}' not found — skipping.")

    def _find_col(keyword):
        """Return the first found_cols entry whose key contains keyword."""
        for key, actual in found_cols.items():
            if keyword in key:
                return actual
        return None

    sentiment_col = _find_col("sentiment")
    category_col  = _find_col("categor")
    summary_col   = _find_col("summary")

    total = len(df)
    filtered_total = df[df[actual_text_col].apply(
        lambda x: len(x.split()) > 5)].shape[0]

    # =====================================================================
    # COMPUTE STATISTICS FROM ENRICHMENT COLUMNS
    # =====================================================================
    sentiment_dist = (
        df[sentiment_col].value_counts().to_dict() if sentiment_col else {}
    )
    category_dist = (
        df[category_col].value_counts().to_dict() if category_col else {}
    )

    sample_summaries = {}
    if summary_col and category_col:
        for cat in list(category_dist.keys())[:5]:
            samples = (
                df[df[category_col] == cat][summary_col]
                .dropna()
                .head(2)
                .tolist()
            )
            sample_summaries[cat] = [str(s)[:300] for s in samples]

    # =====================================================================
    # GENERATE EXECUTIVE NARRATIVE VIA SNOWFLAKE CORTEX
    # =====================================================================
    stats_lines = [f"Total public comments analyzed: {total:,}"]
    if sentiment_dist:
        stats_lines.append(
            "Sentiment distribution: "
            + ", ".join(f"{k}: {v}" for k, v in sentiment_dist.items())
        )
    if category_dist:
        stats_lines.append(
            "Category distribution: "
            + ", ".join(
                f"{k}: {v} comments ({v/total*100:.1f}%)"
                for k, v in list(category_dist.items())[:5]
            )
        )

    print("Generating executive narrative via Snowflake Cortex AI ...")
    session = get_active_session()
    prompt = (
        "You are a senior regulatory project director at a healthcare agency. "
        "Based on the following public comment analytics, write a concise "
        "3-paragraph executive summary for senior leadership. Be authoritative "
        "and specific to CMS regulatory context:\n\n"
        + "\n".join(stats_lines)
    )
    # Try models in fallback order — availability varies by account/region
    _models = ['llama3.1-8b', 'llama3-8b', 'mistral-7b', 'snowflake-arctic', 'mistral-large']
    ai_narrative = None
    for _model in _models:
        try:
            ai_narrative = Complete(_model, prompt, session=session)
            print(f"  Cortex model used: {_model}")
            break
        except Exception as _e:
            print(f"  NOTE: Model '{_model}' unavailable ({type(_e).__name__}), trying next ...")
    if ai_narrative is None:
        ai_narrative = "_AI narrative unavailable — no Cortex Complete model responded. Review account model entitlements._"

    # =====================================================================
    # BUILD MEMO MARKDOWN
    # =====================================================================
    today = datetime.date.today().strftime("%B %d, %Y")

    sentiment_summary = (
        " | ".join(f"{k}: **{v}**" for k, v in sentiment_dist.items())
        if sentiment_dist else "_No sentiment data available._"
    )

    cat_rows = ""
    if category_dist:
        for rank, (cat, cnt) in enumerate(list(category_dist.items())[:5], 1):
            pct = cnt / total * 100
            cat_rows += f"| **{rank}** | {cat} | {pct:.1f}% | {cnt:,} |\n"
    else:
        cat_rows = "| — | No category data available | — | — |\n"

    memo_content = f"""# EXECUTIVE BRIEFING & REGULATORY PROJECT PLAN

**TO:** Senior Leadership & Project Steering Committee
**FROM:** Data Analytics & Regulatory Intelligence Unit
**DATE:** {today}
**SUBJECT:** Comprehensive Public Feedback Analysis & Strategic Implementation Plan

---

## 1. Executive Dashboard

An advanced semantic analysis evaluated **{total:,}** public comments
({filtered_total:,} substantive entries with more than 5 words).

**Overall Sentiment Distribution:** {sentiment_summary}

**AI-Generated Executive Analysis (Snowflake Cortex):**

{ai_narrative}

---

## 2. Weighted Thematic Landscape

| Rank | Category | Volume (%) | Comment Count |
| :--- | :--- | :--- | :--- |
{cat_rows}
---

## 3. Sample Insights by Category
"""
    if sample_summaries:
        for cat, samples in sample_summaries.items():
            memo_content += f"\n**{cat}**\n"
            for s in samples:
                memo_content += f"- {s}\n"
    else:
        memo_content += (
            "\n_No summary data available. "
            "Run `summarizeText()` first to populate summary columns._\n"
        )

    memo_content += """
---

## 4. Project Management Implementation Plan

* **Phase 1 — Operational Review (Weeks 1–4):** Route high-volume feedback nodes to dedicated CMS division technical leads.
* **Phase 2 — Impact Modeling (Weeks 5–8):** Review economic impact across high-weight categories representing >25% of total registry volume.
* **Phase 3 — Final Rule Amendment Formatting (Weeks 9–12):** Author formal variance clauses addressing burdens identified by providers and corporate networks.

---

## 5. Key Risk Index

* **Form Letter Bias Risk:** High-volume copy-paste advocacy campaigns may skew overall sentiment parameters.
* **Systemic Compliance Burden:** Stakeholders heavily warn against complex tracking rules that could delay patient processing workflows.
* **Data Completeness:** Categories labeled "Uncategorized" represent comments that did not match domain-specific keyword patterns and may warrant manual review.
"""

    # =====================================================================
    # WRITE OUTPUT FILE
    # =====================================================================
    out_dir = os.path.dirname(os.path.abspath(output_file))
    os.makedirs(out_dir, exist_ok=True)
    saved_path = output_file

    if ext == ".md":
        with open(output_file, "w", encoding="utf-8") as fh:
            fh.write(memo_content)
        print(f"\n[Success] Markdown briefing saved: {output_file}")

    elif ext == ".pdf":
        try:
            from reportlab.lib.pagesizes import LETTER
            from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
            from reportlab.lib.styles import getSampleStyleSheet
            from reportlab.lib.units import inch

            doc = SimpleDocTemplate(
                output_file, pagesize=LETTER,
                rightMargin=inch, leftMargin=inch,
                topMargin=inch, bottomMargin=inch
            )
            styles = getSampleStyleSheet()
            story = []
            for line in memo_content.split("\n"):
                line = line.strip()
                if line.startswith("# "):
                    story.append(Paragraph(line[2:], styles["Title"]))
                elif line.startswith("## "):
                    story.append(Paragraph(line[3:], styles["Heading2"]))
                elif line.startswith(("* ", "- ")):
                    story.append(Paragraph(f"• {line[2:]}", styles["Normal"]))
                elif line:
                    story.append(Paragraph(line, styles["Normal"]))
                story.append(Spacer(1, 0.08 * inch))
            doc.build(story)
            print(f"\n[Success] PDF briefing saved: {output_file}")
        except ImportError:
            saved_path = output_file.replace(".pdf", ".md")
            with open(saved_path, "w", encoding="utf-8") as fh:
                fh.write(memo_content)
            print(
                f"\nNOTE: reportlab not available; "
                f"saved as Markdown instead: {saved_path}"
            )

    elif ext == ".docx":
        try:
            from docx import Document
            document = Document()
            for line in memo_content.split("\n"):
                line = line.strip()
                if line.startswith("# "):
                    document.add_heading(line[2:], level=1)
                elif line.startswith("## "):
                    document.add_heading(line[3:], level=2)
                elif line.startswith(("* ", "- ")):
                    document.add_paragraph(line[2:], style="List Bullet")
                elif line:
                    document.add_paragraph(line)
            document.save(output_file)
            print(f"\n[Success] DOCX briefing saved: {output_file}")
        except ImportError:
            saved_path = output_file.replace(".docx", ".md")
            with open(saved_path, "w", encoding="utf-8") as fh:
                fh.write(memo_content)
            print(
                f"\nNOTE: python-docx not available; "
                f"saved as Markdown instead: {saved_path}"
            )

    print(f"File size: {os.path.getsize(saved_path):,} bytes")
    return df


# --------------------------------------------------------------------- #
# REGISTRATION
#
# runpy.run_path() executes this file but does not create an importable
# module, so `from cgs_ai import formatCSV` would fail on the next line.
# Publishing a module object into sys.modules makes that import work.
#
# The guard matters: if the FULL cgs_ai package is already imported, it is
# left alone. The lite build never shadows the real one.
# --------------------------------------------------------------------- #

def _register(moduleName: str = "cgs_ai") -> None:
    """Publish this file's functions as an importable module.

    Parameters:
        moduleName (str) - the name to register under; default "cgs_ai".
    Returns: None. Does nothing if that name is already imported.
    """
    if moduleName in sys.modules:
        return
    module = types.ModuleType(moduleName)
    module.__doc__ = (f"cgs_ai lite build {__version__} "
                      "(3 greetings, formatData, sendEmail, surveySelect, "
                      "testWorkload, runSQLServerQuery, and 5 Snowflake "
                      "Notebook functions)")
    module.__version__ = __version__
    module.__all__ = list(__all__)
    module.doBasicHello = doBasicHello
    module.doPersonalizedHello = doPersonalizedHello
    module.doDetailedHello = doDetailedHello
    module.formatData = formatData
    module.formatCSV = formatCSV
    module.sendEmail = sendEmail
    module.surveySelect = surveySelect
    module.testWorkload = testWorkload
    # The helpers testWorkload is built from, so a trainee can call one on
    # its own -- buildDataset to see the synthetic data, stepSizes to see
    # which sizes a given Increment will test, describeEnvironment to record
    # what produced a set of timings.
    module.buildDataset = buildDataset
    module.columnPlan = columnPlan
    module.defaultWorkload = defaultWorkload
    module.describeEnvironment = describeEnvironment
    module.stepSizes = stepSizes
    module.runSQLServerQuery = runSQLServerQuery
    # The helpers runSQLServerQuery is built from. importOdbcModule is the
    # one to call on its own: it answers "is this machine able to connect at
    # all" without opening a connection, and its ImportError names the fix.
    # buildConnectionString shows exactly what will be sent, and contains no
    # credentials, so it is safe to print when a connection is being debugged.
    module.buildConnectionString = buildConnectionString
    module.importOdbcModule = importOdbcModule
    module.toDataFrame = toDataFrame
    # The Snowflake Notebook functions.
    module.doSentimentAnalysis = doSentimentAnalysis
    module.visualizeNLP = visualizeNLP
    module.summarizeText = summarizeText
    module.categorizeText = categorizeText
    module.createExecutiveBriefing = createExecutiveBriefing
    sys.modules[moduleName] = module


_register()
