"""Cross-language capability scan for cgs_ai, by CALLABLE NAME.

WHY THIS EXISTS. An earlier scan compared FILE names and reported two
capabilities as SAS-only that were not: runFilescanPipeline is a function
inside filescan_pipeline.py, and in PowerShell it is filescan_pipeline.ps1
whose entry function is Invoke-Main. A capability does not have to live in
a file named after it.

TWO QUESTIONS, kept apart, because conflating them is what produced the
noise on the second attempt:

  1. PUBLIC CAPABILITY PARITY. The SAS layer is deliberately thin -- it is
     wrapper macros that shell out to py or ps. So the curated public
     surface is the %macro list in cgsFunctions.sas, and the question is
     whether each one is reachable in Python and PowerShell.

  2. HELPER PARITY between Python and PowerShell only. These two are
     feature-matched twins, so a helper in one and not the other is worth
     seeing. "Missing in SAS" is NOT a finding here: SAS is not supposed to
     have them.

Usage:
    python src/utils/check_parity.py [src_dir]

    Exits 1 when a public capability is missing from a language
    that should have it, so it can gate a build.
"""
import ast
import re
import sys
from pathlib import Path

SRC = Path(sys.argv[1]) if len(sys.argv) > 1 else \
      Path(__file__).resolve().parent.parent

#: Entry points and shims, not capabilities.
SKIP_FILES = {"__init__", "main", "Examples", "cgs_ai_setup", "setup",
              "formatExcel.Examples", "Examples_cgs_ai"}
#: Shared libraries: their functions are infrastructure for one language.
HELPER_LIBS = {"cgsUtils", "cgsCore", "helpers", "config", "logger", "paths",
               "dags", "pipeline", "readme_content", "guide_content"}
#: Verb prefixes one language adds and another does not.
VERB_PREFIXES = ("run", "invoke")


def normalize(name: str) -> str:
    """Collapse snake_case, kebab-case and an optional verb prefix to one key.

    PowerShell's Verb-Noun names are handled by mapping the verb to the
    closest Python/SAS equivalent rather than stripping it blindly: an
    earlier attempt stripped any verb and turned downloadBulkFiles into
    "loadbulkfiles", matching nothing.
    """
    key = re.sub(r"[_\-]", "", name.lower())
    for verb in VERB_PREFIXES:
        if key.startswith(verb) and len(key) > len(verb) + 4:
            return key[len(verb):]
    return key


#: PowerShell Verb-Noun -> the Python name for the same helper. Only pairs
#: that genuinely differ by the verb; everything else matches on the stem.
PS_VERB_MAP = {"get": "", "test": "", "set": "", "new": "", "select": "",
               "read": "", "write": "", "convertto": "", "resolve": ""}


def psStem(name: str) -> str:
    """Strip a PowerShell approved verb, so Get-SortRank -> sortrank."""
    if "-" in name:
        verb, _, noun = name.partition("-")
        if verb.lower() in PS_VERB_MAP:
            return re.sub(r"[_\-]", "", noun.lower())
    return normalize(name)


def pythonNames():
    found = {}
    for path in sorted(SRC.rglob("*.py")):
        if "__pycache__" in path.parts or path.stem in SKIP_FILES:
            continue
        try:
            tree = ast.parse(path.read_text(encoding="utf-8", errors="replace"))
        except SyntaxError:
            continue
        for node in tree.body:
            if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)) \
                    and not node.name.startswith("_"):
                found.setdefault(normalize(node.name), set()).add(
                    f"{path.relative_to(SRC)}:{node.name}")
    return found


def powershellNames():
    found = {}
    for path in sorted(SRC.rglob("*.ps1")):
        if path.stem in SKIP_FILES:
            continue
        text = path.read_text(encoding="utf-8", errors="replace")
        # A cgs_ai .ps1 with a param() block IS the callable.
        if re.search(r"(?m)^param\(", text) and path.stem not in HELPER_LIBS:
            found.setdefault(normalize(path.stem), set()).add(
                f"{path.relative_to(SRC)} (script)")
        for name in re.findall(r"(?im)^\s*function\s+([A-Za-z0-9_\-]+)", text):
            found.setdefault(psStem(name), set()).add(
                f"{path.relative_to(SRC)}:{name}")
    return found


def sasNames():
    found = {}
    for path in sorted(SRC.rglob("*.sas")):
        for name in re.findall(r"(?im)^\s*%macro\s+([A-Za-z0-9_]+)",
                               path.read_text(encoding="utf-8", errors="replace")):
            found.setdefault(normalize(name), set()).add(
                f"{path.relative_to(SRC)}:{name}")
    return found


def sasPublicSurface():
    """The %macro names in cgsFunctions.sas plus the standalone .sas files.

    cgsCore's macros are the argument-builder plumbing, not capabilities.
    """
    surface = {}
    for path in sorted(SRC.rglob("*.sas")):
        if path.stem in ("cgsCore", "Examples_cgs_ai"):
            continue
        for name in re.findall(r"(?im)^\s*%macro\s+([A-Za-z0-9_]+)",
                               path.read_text(encoding="utf-8", errors="replace")):
            surface[normalize(name)] = name
    return surface


py, ps, sas = pythonNames(), powershellNames(), sasNames()
surface = sasPublicSurface()

print("=" * 78)
print("1. PUBLIC CAPABILITY PARITY  (anchored on the SAS wrapper macros)")
print("=" * 78)
print(f"{'capability':<26} {'py':^5} {'ps':^5} {'sas':^5}  note")
print("-" * 78)
missing = []
for key, original in sorted(surface.items(), key=lambda kv: kv[1].lower()):
    inPy, inPs = key in py, key in ps
    note = ""
    if not (inPy and inPs):
        lacking = [lang for lang, flag in (("py", inPy), ("ps", inPs)) if not flag]
        note = "MISSING " + ", ".join(lacking)
        missing.append((original, lacking, key))
    print(f"{original:<26} {'  Y  ' if inPy else '  -  '} "
          f"{'  Y  ' if inPs else '  -  '} {'  Y  ':^5}  {note}")

print()
print(f"{len(surface)} public capabilities; {len(surface) - len(missing)} "
      f"in all three languages; {len(missing)} with a real gap")
for original, lacking, key in missing:
    print(f"\n  {original}: no {', '.join(lacking)} implementation")
    for location in sorted(py.get(key, set()) | ps.get(key, set()) | sas.get(key, set())):
        print(f"      has: {location}")

print()
print("=" * 78)
print("2. HELPER PARITY, src/py vs src/ps")
print("=" * 78)
# SCOPED TO THE TWIN FOLDERS. Counting all of src/ put src/utils' document
# generators (200+ functions that build .docx and .pptx, Python-only on
# purpose) in the "Python only" column, which made the number meaningless.
twinPy = {key for key, locations in py.items()
          if any(location.startswith("py/") for location in locations)}
twinPs = {key for key, locations in ps.items()
          if any(location.startswith("ps/") for location in locations)}
shared = (twinPy & twinPs) - set(surface)
onlyPy = sorted(twinPy - twinPs - set(surface))
onlyPs = sorted(twinPs - twinPy - set(surface))
print(f"shared helpers  : {len(shared)}")
print(f"Python only     : {len(onlyPy)}")
if onlyPy:
    print("   " + ", ".join(onlyPy[:14]) + (" ..." if len(onlyPy) > 14 else ""))
print(f"PowerShell only : {len(onlyPs)}")
if onlyPs:
    print("   " + ", ".join(onlyPs[:14]) + (" ..." if len(onlyPs) > 14 else ""))
print()
print("THESE TWO COUNTS OVERSTATE THE DIVERGENCE and are indicative only.")
print("The languages name helpers differently -- PowerShell writes")
print("Get-CgsConfig where Python writes getConfig, and the Cgs prefix")
print("appears on the PowerShell side only -- so pairs that ARE twins land")
print("in both columns. Only section 1 is authoritative, and only section 1")
print("sets the exit code. Read section 2 as a prompt to look, not a defect")
print("list.")


#: Capabilities that are SAS-only BY DESIGN, with the reason. These are not
#: gaps and must not fail the check.
#:
#: Both exist precisely because they do NOT shell out: porting either would
#: defeat its purpose, not complete it.
BY_DESIGN_SAS_ONLY = {
    "cgsformatcsvods":
        "renders with ODS EXCEL inside SAS, for servers where neither the "
        "PowerShell ImportExcel module nor Python is installed; formatData."
        "{py,ps1} already are the non-SAS renderers of the same look",
    "logegprocess":
        "captures the SAS session's own log with PROC PRINTTO inside an "
        "Enterprise Guide process flow; there is no SAS log to capture from "
        "Python or PowerShell",
}

real = [(name, lacking) for name, lacking, key in missing
        if key not in BY_DESIGN_SAS_ONLY]
if real:
    print()
    print("FAILING: capabilities missing from a language that should have one:")
    for name, lacking in real:
        print(f"  {name}: no {', '.join(lacking)}")
    sys.exit(1)
print()
print("OK: every public capability is present in each language that should "
      "have it.")
for key, reason in sorted(BY_DESIGN_SAS_ONLY.items()):
    print(f"  (SAS-only by design: {key} -- {reason.split(';')[0]})")
