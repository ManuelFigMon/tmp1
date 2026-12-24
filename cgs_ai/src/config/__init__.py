"""
=====================================================================
  Program Name  : __init__.py  (src.config)
  Author        : Manuel Figallo
  Purpose       : The one place cgs_ai configuration lives, and the one
                  import that reaches all of it.
  Version       : 1.0beta
  Created       : 2026-12-24

  Dependencies:
    STANDARD LIBRARY ONLY.

  Description:
    Two kinds of configuration, both reachable from here:

      WHERE THE PACKAGE LIVES -- paths.ini in this folder. Edit `root`
      there and src, data, docs, tests and the three SAS source folders
      all follow. This is the file to change when the share moves.

      EVERYTHING ELSE -- the project .env (SMTP server, SQL data source,
      API keys). Read through getConfig, re-exported here so callers need
      only one import. The .env itself stays at the project root and
      stays git-ignored, because it may hold credentials and this folder
      is committed.

  Usage:
      from src.config import rootSrc, sourceFolder, getConfig

      rootSrc()                      # ...\\cgs_ai\\src
      sourceFolder("sas")            # ...\\cgs_ai\\src\\sas
      getConfig("SMTP_SERVER")       # from .env or the environment

    To see what resolved and why:

      python src/config/paths.py

  Change Log:
    v1.0beta - First version.
=====================================================================
"""

from __future__ import annotations

from .paths import (                                      # noqa: F401
    CONFIG_FILE,
    DEFAULT_ROOT,
    LEGACY_ROOTS,
    SOURCE_FOLDERS,
    SUBFOLDERS,
    allPaths,
    describe,
    isLegacyRoot,
    rootData,
    rootPath,
    rootSrc,
    sourceFolder,
    subPath,
)

__version__ = "1.0beta"

__all__ = [
    "CONFIG_FILE", "DEFAULT_ROOT", "LEGACY_ROOTS", "SOURCE_FOLDERS",
    "SUBFOLDERS", "allPaths", "describe", "isLegacyRoot", "rootData",
    "rootPath", "rootSrc", "sourceFolder", "subPath",
    "getConfig", "loadConfig",
    "__version__",
]


def __getattr__(name: str):
    """Re-export getConfig/loadConfig from src.utils.config, lazily.

    Parameters: name (str) - the attribute asked for.
    Returns: the attribute.
    Raises: AttributeError - not one of ours.

    LAZY on purpose. src.utils.config reaches the project root through
    its own __file__, and importing it eagerly here would make
    `import src.config` depend on the whole src.utils package being
    importable -- which it is not inside Snowflake or Python in Excel,
    where this module still needs to resolve paths.
    """
    if name in ("getConfig", "loadConfig"):
        from src.utils import config as _config
        return getattr(_config, name)
    raise AttributeError(f"module {__name__!r} has no attribute {name!r}")
