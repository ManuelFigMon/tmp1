# `src/config` — all cgs_ai configuration

Everything configurable lives in this folder. There is one file to edit.

## Moving the package to a different share

Open **`paths.ini`** and change one line:

```ini
[roots]
root = \\A70admed.com\r1\CGS\DEPTS\Nashville\GSIT\7_DataAnalytics\007_DataMart\DMW\UNIT\code\cgs_ai
```

`src`, `data`, `docs`, `tests`, `logs` and the three SAS source folders
(`src\ps`, `src\py`, `src\sas`) are all derived from it, so nothing else has
to change.

Write the path exactly as Windows shows it. **Backslashes are literal** — do
not double them. That is the reason this is an `.ini` and not a `.json`; JSON
would need `\\` for every `\`, and a UNC path written that way is unreadable
and easy to get wrong.

Leave the other keys blank unless you want one folder somewhere else — for
example, keeping `data` on a different share from the code. A value you fill
in wins over the derived one.

## Checking what it resolved to

```
python src/config/paths.py
```

It prints every path **and where the value came from**: the environment, this
file, or the built-in default. That distinction matters — "it is pointing at
the old share" and "`paths.ini` still holds the old share" need different
fixes. Any path still on the retired root is flagged `<-- LEGACY ROOT`.

## Overriding without editing a committed file

Set the matching environment variable; it always wins.

| Variable | Overrides |
|---|---|
| `CGS_AI_ROOT` | the root, and everything derived from it |
| `CGS_AI_ROOT_SRC` | `src` alone |
| `CGS_AI_ROOT_DATA` | `data` alone |
| `CGS_AI_ROOT_DOCS`, `CGS_AI_ROOT_TESTS`, `CGS_AI_ROOT_LOGS` | that folder alone |
| `CGS_AI_ROOT_PS`, `CGS_AI_ROOT_PY`, `CGS_AI_ROOT_SAS` | that source folder alone |

That is how a scheduled task or a test run points somewhere else without a
commit.

## Using it from code

```python
from src.config import rootSrc, sourceFolder, getConfig

rootSrc()                  # ...\cgs_ai\src
sourceFolder("sas")        # ...\cgs_ai\src\sas
getConfig("SMTP_SERVER")   # from .env, or the environment
```

Nothing downstream should spell the UNC path out again. That is what this
folder exists to prevent: the root was previously written out in eighteen
places across ten files, and when the share moved every one of them was
wrong — the ones baked into generated `.docx` files silently so.

## What is *not* here, and why

`.env` stays at the project root and stays git-ignored. It holds the SMTP
server, the SQL data source and any API key, so it must never be committed —
and **this folder is committed**. `.env.example` documents every variable it
may hold. Read those values with `getConfig`, re-exported from `src.config`
so there is still only one import to remember.

## Files

| File | What it is |
|---|---|
| `paths.ini` | **the file you edit** — where the package lives |
| `paths.py` | resolves the paths; `python src/config/paths.py` reports them |
| `__init__.py` | the single import: paths plus `getConfig` |
