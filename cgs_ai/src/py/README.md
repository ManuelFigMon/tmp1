# cgs_ai — Python implementations

This folder holds the Python side of the toolkit, plus the project's entry
points. Packaging metadata lives here too (`pyproject.toml`), which is why
this README exists: a build backend requires the readme to sit inside the
project directory.

## Run things from here

```
pip install -r requirements.txt
python Examples.py            # confirms the package imports
python main.py --list         # the CLI dispatcher
```

`main.py` puts the package root (three levels up) on `sys.path`, so it can
be run from any working directory.

## Layout

| Path | What it is |
|---|---|
| `main.py` | CLI dispatcher — `python main.py <function> [flags]` |
| `Examples.py` | Smoke test: imports the package and calls a few functions |
| `cgs_ai_setup.py` | Puts the workspace root on `sys.path` for notebooks |
| `requirements.txt` | Dependencies, all optional |
| `pyproject.toml` | Packaging metadata for the **lite** build |
| `lite/cgs_ai/` | Single-file build for Snowflake and Python in Excel |
| everything else | One module per function |

## Building

Run build commands **from this folder**, not the project root — packaging
tools read `pyproject.toml` from the directory they are invoked in:

```
cd src/py
pip install -e .
python -m build --wheel
```

The wheel packages `lite/cgs_ai` — the dependency-free single-file build —
not the individual modules in this folder. The full modules import each
other as `src.py.<name>` and expect the package tree around them, so they
are used from a checkout rather than installed from a wheel.
