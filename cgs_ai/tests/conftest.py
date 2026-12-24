"""
=====================================================================
  Program Name  : conftest.py
  Author        : Manuel Figallo
  Purpose       : Keep pytest from collecting files that sit in tests/
                  but are not pytest tests.
  Version       : 1.0beta
  Created       : 2026-12-24

  Dependencies:
    pytest.

  Description:
    test_module1.py is a Colaboratory notebook export -- a few plotting
    helpers kept for reference. Its NAME matches pytest's test_*.py
    pattern, so pytest imports it during collection, and the import runs
    `import matplotlib.pyplot` at module level. On a machine without
    matplotlib that is a COLLECTION ERROR, which stops the whole run
    before a single real test executes.

    Renaming the file would fix it too, but the file was placed here by
    name on purpose, so it is excluded here instead and left untouched.

  Change Log:
    v1.0beta - First version, when scanFileSystem/ and test_module1.py
               were moved into tests/.
=====================================================================
"""

from __future__ import annotations

#: Files in this folder that pytest must not import.
#: Each entry needs a REASON, so the next person can tell "not a test"
#: from "a test somebody silenced".
collect_ignore = [
    # Notebook export, not a test: imports matplotlib at module level.
    "test_module1.py",
]
