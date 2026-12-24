# One-line workspace bootstrap: %run cgs_ai_setup  — puts the package root on
# sys.path and imports cgs_ai.
#
# WHY THIS IS NOT JUST sys.path.insert(0, ''): '' means the current working
# directory. That was the package root while this file sat there, but the file
# now lives in src/py, so a notebook started anywhere else would import
# nothing. The root is resolved from __file__ instead, and the cwd is kept
# only as the fallback for the case where __file__ is undefined (some %run
# and exec contexts).
#
# NOTE THE LEVEL. "import cgs_ai" needs the folder that CONTAINS the cgs_ai
# folder on sys.path -- the workspace root -- not the package folder itself.
# That is parents[3] from src/py/cgs_ai_setup.py. main.py in this same folder
# needs parents[2] instead, because it imports "src.py.*" rather than
# "cgs_ai"; the two are one level apart and both are correct.
import importlib as _importlib
import sys as _sys

try:
    from pathlib import Path as _Path
    _root = str(_Path(__file__).resolve().parents[3])
except NameError:                      # no __file__: fall back to the cwd
    _root = ''

if _root not in _sys.path:
    _sys.path.insert(0, _root)

import cgs_ai
_importlib.reload(cgs_ai)  # picks up any edits made to __init__.py mid-session
