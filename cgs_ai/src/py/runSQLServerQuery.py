r"""
=====================================================================
  Program Name  : runSQLServerQuery.py
  Author        : Manuel Figallo
  Purpose       : Run a SQL Server query against a LOB catalog using
                  Windows Integrated Security and return the result set.
  Version       : 1.0beta
  Created       : 2026-08-26
  Last Modified : 2026-12-21

  Dependencies:
    pandas, for the DataFrame the function returns by default. It is
    imported lazily and ONLY when a frame is wanted, so a caller that
    passes AsDataFrame=False still runs on a machine without it -- see
    sample 2 in the Example section.

    pyodbc OR pypyodbc, imported lazily, in that order. Either works: they
    implement the same DB-API surface, and this module uses only connect()
    with a timeout, the connection as a context manager, and the standard
    cursor / execute / description / fetchall.

    pypyodbc is the fallback because pyodbc is a compiled extension and a
    managed Windows build can refuse to LOAD it even when pip installed it
    cleanly -- "DLL load failed while importing pyodbc: Access is denied",
    which is endpoint protection, AppLocker or file permissions, not a
    missing package. pypyodbc is pure Python, so nothing has a DLL to
    block. Prefer pyodbc where it works: it is maintained and faster.

    The PowerShell twin needs no module at all (it uses the built-in .NET
    System.Data.OleDb), so prefer the PowerShell version on a locked-down
    server where pip installs are not permitted.

  PREREQUISITES:
    Two setup steps -- the pip install and the ODBC driver check -- are
    written out in full under PREREQUISITES IN FULL, at the end of this
    header. Do both before running anything.

  RUNNING IT STANDALONE:
    This file works on its own, copied anywhere. See RUNNING IT STANDALONE
    IN FULL at the end of this header.

  Description:
    Python equivalent of this SAS pass-through block:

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

  Input Parameters (required first):
    SQL_Statement  (REQUIRED, str) - the query to execute.
    LOB_Catalog    (REQUIRED, str) - Initial Catalog, e.g. DataMartKYA.
    DataSource     (optional, str) - "server,port"; defaults to
                                     SQL_DATA_SOURCE in .env, else
                                     my.dbserver.CCOM,1433. NO SPACE before
                                     the port: SAS tolerates "host, 1433",
                                     ODBC does not, and it fails as a
                                     timeout rather than a clear error.
    OutputCsvPath  (optional, str) - when given, the rows are also written
                                     here. Independent of AsDataFrame.
    Driver         (optional, str) - ODBC driver name; see PREREQUISITES
                                     step 2. Default "ODBC Driver 18 for
                                     SQL Server".
    TimeoutSeconds (optional, int) - query timeout; default 300.
    AsDataFrame    (optional, bool)- build a pandas DataFrame and return
                                     it under the DataFrame key. DEFAULT
                                     TRUE. Pass False for a rows-only or
                                     CSV-only extract: that path needs no
                                     pandas, and it skips the copy a frame
                                     makes of the whole result set, which
                                     is worth having on a large SELECT *.

  Example 1 -- a pandas DataFrame (the default; needs pandas):

      result = runSQLServerQuery(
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

      result = runSQLServerQuery(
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
  RUNNING IT STANDALONE IN FULL:
    This file works on its own. Copy it anywhere, add your call to the
    bottom, and run it -- the three helpers it needs (a log line, a .env
    lookup and a CSV writer) fall back to standard-library versions when
    the cgs_ai package is not on the path. STANDALONE says which mode it
    is in. In the package the real helpers win, so logging and .env keep
    behaving as they do everywhere else in the toolkit.

    If you keep the package, prefer importing instead of copying -- one
    copy of the code means one place to fix it:

        import sys
        sys.path.insert(0, r"C:\path\to\cgs_ai")
        from src.py.runSQLServerQuery import runSQLServerQuery

  PREREQUISITES IN FULL -- do these two before running anything:

    1. INSTALL THE PYTHON PACKAGE

           pip install pypyodbc

       pyodbc is the faster, better-maintained choice and this module
       prefers it automatically, so install that too if you can:

           pip install pyodbc

       If pyodbc is already installed but the import fails with

           DLL load failed while importing pyodbc: Access is denied.

       it is INSTALLED and Windows is refusing to load it -- endpoint
       protection, AppLocker or file permissions. Reinstalling will not
       help. pypyodbc is pure Python with no DLL to block, which is why it
       is the fallback and why it is the one named first above.

    2. CHECK WHICH ODBC DRIVER YOU HAVE, AND MATCH YOUR CODE TO IT

       The Python package talks to an ODBC DRIVER, and the driver talks to
       SQL Server. They are different things: having the OLE DB provider
       MSOLEDBSQL19, which the SAS libname uses, does NOT mean you have an
       ODBC driver.

       In Windows:
         a. Open "ODBC Data Sources (64-bit)" from the Start menu.
            Use the 64-bit one -- a 64-bit Python cannot use a 32-bit
            driver, and the two are listed separately.
         b. Go to the "Drivers" tab.
         c. Look for "ODBC Driver 17 for SQL Server" or
            "ODBC Driver 18 for SQL Server".

       YOUR CODE MUST NAME A DRIVER THAT IS ON THAT LIST. The Driver
       parameter defaults to ODBC Driver 18; if the tab shows 17, pass it
       explicitly or the connection fails with "Data source name not found
       and no default driver specified", which reads like a server problem
       and is not one:

           runSQLServerQuery(..., Driver="ODBC Driver 17 for SQL Server")

       From Python, the same list without leaving the editor:

           import pyodbc; print(pyodbc.drivers())

       Neither 17 nor 18 present and you cannot install one? Use the
       PowerShell twin, src/ps/runSQLServerQuery.ps1. It goes through OLE
       DB rather than ODBC, matches the SAS libname exactly, and needs
       nothing installed at all.
=====================================================================
"""

from __future__ import annotations

import csv
import datetime as _dt
import os
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence

# --------------------------------------------------------------------- #
# Helpers: the package's own where this file sits in the package, plain
# standard-library equivalents where it does not.
#
# WHY. Copying this one file somewhere else and running it is the first
# thing anyone does, and the package import then fails with
# "ModuleNotFoundError: No module named 'src'", which says nothing about
# what to do next. The three helpers are a timestamped log line, a .env
# lookup and a CSV writer -- forty lines of standard library between them,
# so the file carries its own rather than refusing to start.
#
# In the package the real ones win, so logging and .env keep working the
# way every other function in the toolkit does.
# --------------------------------------------------------------------- #
_HERE = Path(__file__).resolve()
_PACKAGE_ROOT = _HERE.parent.parent.parent
if (_PACKAGE_ROOT / "src" / "utils" / "logger.py").is_file():
    if str(_PACKAGE_ROOT) not in sys.path:
        sys.path.insert(0, str(_PACKAGE_ROOT))

try:
    from src.utils.config import getConfig            # noqa: E402
    from src.utils.helpers import writeCsv            # noqa: E402
    from src.utils.logger import logInfo, logWarn     # noqa: E402
    STANDALONE = False
except ImportError:
    STANDALONE = True

    def _writeLog(level: str, message: str) -> None:
        """Write one timestamped line to stderr, as the package's does."""
        stamp = _dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        print(f"{stamp} {level:<7} {message}", file=sys.stderr, flush=True)

    def logInfo(message: str) -> None:                # noqa: F811
        """Log an INFO line. Parameters: message (str). Returns: None."""
        _writeLog("INFO", message)

    def logWarn(message: str) -> None:                # noqa: F811
        """Log a WARNING line. Parameters: message (str). Returns: None."""
        _writeLog("WARNING", message)

    def getConfig(key: str, default: Optional[str] = None,
                  required: bool = False) -> Optional[str]:   # noqa: F811
        """Read one setting from the environment.

        Parameters: key (str); default (str); required (bool).
        Returns: the value, or `default`.
        Raises: KeyError - required and absent. The message names the KEY
                only, never a value, so nothing can leak into a log.

        The package version also reads a project .env; standalone there is
        no project, so this reads the environment alone. Every caller of
        this function passes DataSource explicitly anyway.
        """
        value = os.environ.get(key, default)
        if required and not value:
            raise KeyError(f"Required configuration '{key}' is not set. "
                           f"Export it as an environment variable, or pass "
                           f"the value directly.")
        return value

    def writeCsv(rows: Sequence[Dict[str, Any]], columns: Sequence[str],
                 outputPath: str) -> str:             # noqa: F811
        """Write rows to CSV with the standard library alone.

        Parameters: rows (sequence[dict]); columns (sequence[str]);
                    outputPath (str).
        Returns: the path written.
        """
        target = Path(outputPath)
        target.parent.mkdir(parents=True, exist_ok=True)
        with open(target, "w", encoding="utf-8", newline="") as handle:
            writer = csv.DictWriter(handle, fieldnames=list(columns),
                                    extrasaction="ignore")
            writer.writeheader()
            for row in rows:
                writer.writerow({c: row.get(c, "") for c in columns})
        return str(target)

__version__ = "1.0beta"

DEFAULT_DATA_SOURCE = "my.dbserver.CCOM,1433"
DEFAULT_PROVIDER = "MSOLEDBSQL19"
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
            "'pip install pandas', or leave AsDataFrame off and use "
            "result['Rows'], which is a plain list of dicts.")
    return pd.DataFrame(rows, columns=columns)


def runSQLServerQuery(SQL_Statement: str, LOB_Catalog: str,
                      DataSource: Optional[str] = None,
                      OutputCsvPath: Optional[str] = None,
                      Driver: str = DEFAULT_ODBC_DRIVER,
                      TimeoutSeconds: int = 300,
                      AsDataFrame: bool = True) -> Dict[str, Any]:
    """Execute a SQL Server query and return its rows.

    Parameters:
        SQL_Statement (str)  - REQUIRED query text, exactly what the SAS
                               version passes as &query.
        LOB_Catalog (str)    - REQUIRED Initial Catalog, e.g. DataMartKYA.
        DataSource (str)     - "server,port"; defaults to SQL_DATA_SOURCE
                               from .env, else my.dbserver.CCOM,1433.
        OutputCsvPath (str)  - optional CSV to also write the rows to.
        Driver (str)         - ODBC driver name.
        TimeoutSeconds (int) - query timeout.
        AsDataFrame (bool)   - build a pandas DataFrame and return it
                               under the key DataFrame. DEFAULT TRUE.
                               Pass False for a rows-only or CSV-only
                               extract: that path needs no pandas and
                               skips the copy a frame makes of the whole
                               result set.
    Returns:
        dict with Rows (list[dict]), Columns (list[str]), RowCount,
        LOB_Catalog, DataSource, OutputCsvPath, DriverModule (which of
        pyodbc / pypyodbc was used) and DataFrame (a pandas DataFrame when
        AsDataFrame is set, else None).
    Raises:
        ValueError  - a required parameter is missing.
        ImportError - neither pyodbc nor pypyodbc could be imported; the
                      message carries BOTH failures, names the pip commands
                      and points at the PowerShell twin. Also raised when
                      AsDataFrame is set and pandas is missing.
        Exception   - driver/connection errors propagate from the module.

    Use in claims processing:
        Pull a claims or denial extract straight from the LOB data mart into
        Python or CSV, using the same catalog and credentials the SAS
        pass-through block uses, with no password anywhere in the code.
    """
    for name, value in (("SQL_Statement", SQL_Statement),
                        ("LOB_Catalog", LOB_Catalog)):
        if not value or not str(value).strip():
            raise ValueError(f"required parameter '{name}' is missing or empty")

    dataSource = DataSource or getConfig("SQL_DATA_SOURCE", DEFAULT_DATA_SOURCE)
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
