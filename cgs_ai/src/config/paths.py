"""
=====================================================================
  Program Name  : paths.py
  Author        : Manuel Figallo
  Purpose       : Resolve where the cgs_ai package lives, from one
                  editable file, so moving the package to a new share is
                  a one-line change rather than a search-and-replace.
  Version       : 1.0beta
  Created       : 2026-12-24

  Dependencies:
    STANDARD LIBRARY ONLY (configparser, os, pathlib). No third-party
    package, so this imports inside Snowflake and in Python in Excel.

  Description:
    The package root used to be written out in full in eighteen places
    across ten files -- pipelines, SAS macros, the README and four
    document builders. When the share moved, every one of them was wrong,
    and the ones in generated .docx files were wrong silently.

    This module puts the root in ONE place, src/config/paths.ini, and
    derives everything else from it. Nothing downstream needs to know the
    UNC path; it asks for `rootSrc()` or `sourceFolder("sas")`.

  Resolution order, highest first:
    1. The environment variable (CGS_AI_ROOT, CGS_AI_ROOT_SRC, ...).
       A scheduled task or a test run overrides without editing a file.
    2. src/config/paths.ini.
    3. The built-in default below, which is the current share.

  Input Parameters:
    None at import. Each accessor takes no required argument.

  Usage:
      from src.config import rootPath, rootSrc, sourceFolder

      rootPath()              # \\\\A70admed.com\\r1\\...\\code\\cgs_ai
      rootSrc()               # ...\\cgs_ai\\src
      sourceFolder("sas")     # ...\\cgs_ai\\src\\sas

  Change Log:
    v1.0beta - First version, created when the package moved from
               ...\\APPS\\SAS\\UNIT\\SAS_G\\GSIT_Prod\\MANUAL\\cgs_ai to
               ...\\DEPTS\\Nashville\\GSIT\\...\\UNIT\\code\\cgs_ai.
=====================================================================
"""

from __future__ import annotations

import configparser
import os
from pathlib import Path
from typing import Dict, Optional

__version__ = "1.0beta"

#: The share the package lives on today. This is the FALLBACK -- paths.ini
#: is what you edit. It is kept in the code as well so that a copy of this
#: file with no paths.ini beside it still resolves to something correct.
DEFAULT_ROOT = (r"\\A70admed.com\r1\CGS\DEPTS\Nashville\GSIT"
                r"\7_DataAnalytics\007_DataMart\DMW\UNIT\code\cgs_ai")

#: The root this package moved FROM. Kept so a stale path can be
#: recognised and reported, rather than failing as "folder not found".
LEGACY_ROOTS = (
    r"\\a70admed.com\R1\CGS\APPS\SAS\UNIT\SAS_G\GSIT_Prod\MANUAL\cgs_ai",
)

#: Subfolders derived from the root, and the environment variable that
#: overrides each one on its own.
SUBFOLDERS = ("src", "data", "docs", "tests", "logs")

#: The three folders the SAS macros add to their search paths.
SOURCE_FOLDERS = ("ps", "py", "sas")

#: Where the editable file sits, next to this module.
CONFIG_FILE = Path(__file__).resolve().parent / "paths.ini"

_CACHE: Optional[configparser.ConfigParser] = None


def envName(key: str) -> str:
    """Environment variable that overrides one key.

    Parameters: key (str) - "root", "src", "sas", ...
    Returns: str, e.g. "CGS_AI_ROOT_SRC" -- "CGS_AI_ROOT" for the root.
    """
    return "CGS_AI_ROOT" if key == "root" else f"CGS_AI_ROOT_{key.upper()}"


def loadIni(refresh: bool = False) -> configparser.ConfigParser:
    """Read paths.ini once and cache it.

    Parameters: refresh (bool) - re-read instead of using the cache.
    Returns: the parser; empty when the file is absent.

    interpolation=None on purpose: a Windows path may contain '%' (as in
    '%USERPROFILE%' or an escaped share name) and the default
    BasicInterpolation would treat it as a substitution and raise.
    """
    global _CACHE
    if _CACHE is not None and not refresh:
        return _CACHE
    parser = configparser.ConfigParser(interpolation=None)
    if CONFIG_FILE.is_file():
        parser.read(CONFIG_FILE, encoding="utf-8")
    _CACHE = parser
    return parser


def _fromIni(section: str, key: str) -> str:
    """One value from paths.ini, or "" when absent or blank."""
    parser = loadIni()
    if not parser.has_section(section):
        return ""
    return (parser.get(section, key, fallback="") or "").strip()


def rootPath() -> str:
    """The package root: the folder containing src, data, docs and tests.

    Parameters: none.
    Returns: str - the root, with no trailing separator.
    """
    return (os.environ.get(envName("root"))
            or _fromIni("roots", "root")
            or DEFAULT_ROOT).rstrip("\\/")


def subPath(name: str) -> str:
    """One folder under the root.

    Parameters:
        name (str) - one of SUBFOLDERS: src, data, docs, tests, logs.
    Returns: str - the folder path.
    Raises: ValueError - `name` is not one of SUBFOLDERS.

    An explicit value in paths.ini or the environment wins, so one folder
    can sit on a different share from the rest -- data kept away from
    code is the usual reason.
    """
    if name not in SUBFOLDERS:
        raise ValueError(f"unknown folder {name!r}; expected one of "
                         f"{', '.join(SUBFOLDERS)}")
    override = os.environ.get(envName(name)) or _fromIni("roots", name)
    if override:
        return override.rstrip("\\/")
    return f"{rootPath()}\\{name}"


def rootSrc() -> str:
    """The src folder. Parameters: none. Returns: str."""
    return subPath("src")


def rootData() -> str:
    """The data folder. Parameters: none. Returns: str."""
    return subPath("data")


def sourceFolder(language: str) -> str:
    """One of the three folders SAS loads source from.

    Parameters:
        language (str) - ps | py | sas (case-insensitive).
    Returns: str - the folder path.
    Raises: ValueError - not one of SOURCE_FOLDERS.
    """
    key = language.lower()
    if key not in SOURCE_FOLDERS:
        raise ValueError(f"unknown source folder {language!r}; expected one "
                         f"of {', '.join(SOURCE_FOLDERS)}")
    override = (os.environ.get(envName(key))
                or _fromIni("source_folders", key))
    if override:
        return override.rstrip("\\/")
    return f"{rootSrc()}\\{key}"


def allPaths() -> Dict[str, str]:
    """Every resolved path, for printing or for a test to compare.

    Parameters: none.
    Returns: dict of name -> path.
    """
    resolved = {"root": rootPath()}
    resolved.update({name: subPath(name) for name in SUBFOLDERS})
    resolved.update({f"src/{name}": sourceFolder(name)
                     for name in SOURCE_FOLDERS})
    return resolved


def isLegacyRoot(path: str) -> bool:
    """Is this the share the package moved away from?

    Parameters: path (str) - a path to test.
    Returns: bool.

    UNC comparison is CASE-INSENSITIVE: the old root was written
    '\\\\a70admed.com\\R1' in some files and '\\\\A70admed.com\\r1' in
    others, and Windows treats those as the same place.
    """
    probe = (path or "").rstrip("\\/").lower()
    return any(probe.startswith(old.rstrip("\\/").lower())
               for old in LEGACY_ROOTS)


def describe() -> str:
    """A printable report of where everything resolved to, and from where.

    Parameters: none.
    Returns: str, ready to print.

    Say which SOURCE won, not just the value: "it is reading the old path"
    and "it is reading paths.ini, which still holds the old path" need
    different fixes.
    """
    lines = [f"cgs_ai paths {__version__}",
             f"  config file : {CONFIG_FILE}"
             f"{'' if CONFIG_FILE.is_file() else '  (ABSENT -- using defaults)'}"]
    if os.environ.get(envName("root")):
        source = f"environment {envName('root')}"
    elif _fromIni("roots", "root"):
        source = f"paths.ini [roots] root"
    else:
        source = "built-in DEFAULT_ROOT"
    lines.append(f"  root source : {source}")
    for name, value in allPaths().items():
        flag = "  <-- LEGACY ROOT" if isLegacyRoot(value) else ""
        lines.append(f"  {name:<10}: {value}{flag}")
    return "\n".join(lines)


if __name__ == "__main__":
    print(describe())
