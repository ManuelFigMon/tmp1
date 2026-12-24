"""
=====================================================================
  Program Name  : build_component_docs.py
  Author        : Manuel Figallo
  Purpose       : Build cgs_ai_components.html -- a Javadoc-style browser
                  for every PowerShell script, Python module and SAS macro
                  in the toolkit, with one searchable AG Grid per language.
  Version       : 1.0beta
  Created       : 2026-12-24
  Last Modified : 2026-12-24

  Dependencies:
    Standard library only (ast, re, json, html). AG Grid ships beside the
    output as local files; nothing is fetched from a CDN at run time.

  Description:
    GENERATED, NOT HAND-WRITTEN, on purpose. A component table maintained
    by hand goes stale the first time somebody adds a function, and a stale
    API list is worse than none -- it sends people looking for something
    that moved. Re-run this after changing src/ and the page is current.

    Each language is read with the unit that language uses:
      PowerShell - the script itself (its param() block is the interface)
                   and each `function`, with its .SYNOPSIS comment help.
      Python     - the module docstring, and every public top-level def
                   with its real signature taken from the AST.
      SAS        - every %macro, with the parameter list and the comment
                   block beneath it.

    The Usage column is built from the ACTUAL signature in each case, not
    from prose, so it cannot drift from the code the way a hand-written
    example does.

  Input Parameters (required first):
    srcDir   (optional, str) - the src/ folder to read; defaults to the one
               containing this file.
    outPath  (optional, str) - the .html to write; defaults to
               docs/html/cgs_ai_components.html beside that src/.

  Usage:
      python src/utils/build_component_docs.py
      python src/utils/build_component_docs.py src docs/html/out.html
=====================================================================
"""

from __future__ import annotations

import ast
import html
import json
import re
import sys
from datetime import date
from pathlib import Path
from typing import Any, Dict, List, Optional

__version__ = "1.0beta"

#: Files that are examples or entry points, not components to document.
SKIP_STEMS = {"Examples", "Examples_cgs_ai", "formatExcel.Examples",
              "cgs_ai_setup", "__init__"}


# --------------------------------------------------------------------------
# text helpers
# --------------------------------------------------------------------------

def collapse(text: str, limit: int = 0) -> str:
    """Flatten whitespace to single spaces; optionally truncate on a word."""
    flat = re.sub(r"\s+", " ", (text or "").strip())
    if limit and len(flat) > limit:
        cut = flat[:limit].rsplit(" ", 1)[0]
        return cut + " ..."
    return flat


def headerValue(text: str, key: str) -> str:
    """Read `  Key   : value` from a banner header, including its wrapped lines.

    The continuation lines are indented under the colon, so anything more
    indented than the key line and not itself `Key :` belongs to the value.
    """
    pattern = rf"(?m)^\s*{re.escape(key)}\s*:\s*(.*(?:\n\s{{6,}}(?!\w+\s*:).*)*)"
    found = re.search(pattern, text)
    return collapse(found.group(1)) if found else ""


def firstSentences(text: str, count: int = 2) -> str:
    """The first `count` sentences, for a description cell."""
    flat = collapse(text)
    if not flat:
        return ""
    pieces = re.split(r"(?<=[.!?])\s+", flat)
    return " ".join(pieces[:count]).strip()


# --------------------------------------------------------------------------
# PowerShell
# --------------------------------------------------------------------------

def psParams(text: str) -> List[str]:
    """Parameter names from a param(...) block, in declaration order."""
    block = re.search(r"(?ms)^param\s*\((.*?)^\)", text)
    if not block:
        return []
    return re.findall(r"\$(\w+)", block.group(1))


def powershellComponents(srcDir: Path) -> List[Dict[str, Any]]:
    rows: List[Dict[str, Any]] = []
    for path in sorted((srcDir / "ps").glob("*.ps1")):
        if path.stem in SKIP_STEMS:
            continue
        text = path.read_text(encoding="utf-8", errors="replace")
        relative = f"src/ps/{path.name}"

        # 1. The script itself, when it takes parameters.
        names = psParams(text)
        if names:
            purpose = headerValue(text, "Purpose")
            described = headerValue(text, "Description")
            usage = f".\\{path.name} " + " ".join(f"-{name} <value>"
                                                  for name in names[:4])
            if len(names) > 4:
                usage += f" ... ({len(names)} parameters)"
            rows.append({
                "Name": path.stem,
                "Kind": "script",
                "File": relative,
                "Usage": usage,
                "Description": firstSentences(purpose or described, 3) or
                               "PowerShell script.",
                "Parameters": ", ".join(names),
            })

        # 2. Each function, with its comment-based help.
        for match in re.finditer(
                r"(?m)^\s*function\s+([A-Za-z0-9_\-]+)\s*\{\s*(?:<#(.*?)#>)?",
                text, re.S):
            name, helpBlock = match.group(1), match.group(2) or ""
            # Stop at a REAL help keyword only. A bare "\.\w+" lookahead
            # cut descriptions at the first filename or possessive it met,
            # turning "describing the cgsUtils.ps1 library" into
            # "describing the cgsUtils".
            synopsis = re.search(
                r"\.SYNOPSIS\s*(.*?)(?=\.(?:PARAMETER|OUTPUTS|INPUTS|EXAMPLE"
                r"|NOTES|DESCRIPTION|LINK|COMPONENT|ROLE|FUNCTIONALITY)\b|\Z)",
                helpBlock, re.S | re.I)
            # A function's own param() is the one that follows its brace --
            # and ONLY before the next `function`, or a helper with no
            # param() of its own inherits the next one's parameters.
            tail = text[match.end():]
            nextFunction = re.search(r"(?m)^\s*function\s+[A-Za-z0-9_\-]+", tail)
            if nextFunction:
                tail = tail[:nextFunction.start()]
            inner = re.search(r"param\s*\(([^)]*)\)", tail[:1500], re.S)
            innerNames = re.findall(r"\$(\w+)", inner.group(1)) if inner else []
            usage = name + (" " + " ".join(f"-{p} <value>" for p in innerNames[:4])
                            if innerNames else "")
            rows.append({
                "Name": name,
                "Kind": "function",
                "File": relative,
                "Usage": usage,
                "Description": collapse(synopsis.group(1)) if synopsis
                               else "Internal helper.",
                "Parameters": ", ".join(innerNames),
            })
    return rows


# --------------------------------------------------------------------------
# Python
# --------------------------------------------------------------------------

def signature(node: ast.AST) -> str:
    """Render a def's real signature, defaults included."""
    args = node.args
    parts: List[str] = []
    positional = list(args.posonlyargs) + list(args.args)
    padding = [None] * (len(positional) - len(args.defaults)) + list(args.defaults)
    for argument, default in zip(positional, padding):
        if argument.arg == "self":
            continue
        if default is None:
            parts.append(argument.arg)
        else:
            try:
                shown = ast.unparse(default)
            except Exception:                       # noqa: BLE001
                shown = "..."
            parts.append(f"{argument.arg}={shown}")
    if args.vararg:
        parts.append("*" + args.vararg.arg)
    for argument, default in zip(args.kwonlyargs, args.kw_defaults):
        rendered = ast.unparse(default) if default is not None else None
        parts.append(f"{argument.arg}={rendered}" if rendered else argument.arg)
    if args.kwarg:
        parts.append("**" + args.kwarg.arg)
    return f"({', '.join(parts)})"


def pythonComponents(srcDir: Path) -> List[Dict[str, Any]]:
    rows: List[Dict[str, Any]] = []
    for path in sorted((srcDir / "py").glob("*.py")):
        if path.stem in SKIP_STEMS or path.stem == "main":
            continue
        text = path.read_text(encoding="utf-8", errors="replace")
        try:
            tree = ast.parse(text)
        except SyntaxError:
            continue
        relative = f"src/py/{path.name}"
        moduleDoc = ast.get_docstring(tree) or ""

        rows.append({
            "Name": path.stem,
            "Kind": "module",
            "File": relative,
            "Usage": f"from src.py.{path.stem} import {path.stem}",
            "Description": firstSentences(headerValue(moduleDoc, "Purpose"), 3)
                           or "Python module.",
            "Parameters": "",
        })

        for node in tree.body:
            if not isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)):
                continue
            if node.name.startswith("_"):
                continue
            doc = ast.get_docstring(node) or ""
            rows.append({
                "Name": node.name,
                "Kind": "function",
                "File": relative,
                "Usage": f"{node.name}{signature(node)}",
                "Description": firstSentences(doc, 2) or "No docstring.",
                "Parameters": ", ".join(
                    argument.arg for argument in node.args.args
                    if argument.arg != "self"),
            })
    return rows


# --------------------------------------------------------------------------
# SAS
# --------------------------------------------------------------------------

def sasComponents(srcDir: Path) -> List[Dict[str, Any]]:
    rows: List[Dict[str, Any]] = []
    for path in sorted((srcDir / "sas").glob("*.sas")):
        if path.stem in SKIP_STEMS:
            continue
        text = path.read_text(encoding="utf-8", errors="replace")
        relative = f"src/sas/{path.name}"

        for match in re.finditer(r"(?m)^\s*%macro\s+([A-Za-z0-9_]+)\s*", text):
            name = match.group(1)
            # BALANCE THE PARENTHESES rather than matching up to the first
            # ';'. Ten of the eighteen macros were missed that way, because
            # their parameter comments say "semicolon-delimited" and a ';'
            # inside a /* */ annotation ended the match early.
            rawParams, cursor = "", match.end()
            if cursor < len(text) and text[cursor] == "(":
                depth, start = 0, cursor + 1
                while cursor < len(text):
                    if text[cursor] == "(":
                        depth += 1
                    elif text[cursor] == ")":
                        depth -= 1
                        if depth == 0:
                            rawParams = text[start:cursor]
                            cursor += 1
                            break
                    cursor += 1
            signatureEnd = text.find(";", cursor)
            if signatureEnd == -1:
                continue
            # Strip the /* ... */ annotations before reading the names.
            cleaned = re.sub(r"/\*.*?\*/", "", rawParams, flags=re.S)
            names = [piece.split("=")[0].strip()
                     for piece in cleaned.split(",") if piece.strip()]
            # Which names are REQUIRED. The annotation TRAILS its parameter
            # but sits AFTER the comma:
            #     input_folder_root =,    /* REQUIRED; ... */
            #     extract_keyword   =,    /* REQUIRED; ... */
            # so splitting on "," hands each comment to the parameter that
            # FOLLOWS it, and the first required parameter of every macro
            # was dropped while a later optional one was promoted. Each name
            # is therefore matched against the span from itself to the next
            # name, which is where its own annotation actually lies.
            required = []
            positions = [(found.group(1), found.start(), found.end())
                         for found in re.finditer(r"([A-Za-z_][A-Za-z0-9_]*)\s*=",
                                                  rawParams)]
            for index, (bare, _, endsAt) in enumerate(positions):
                stop = (positions[index + 1][1] if index + 1 < len(positions)
                        else len(rawParams))
                if "REQUIRED" in rawParams[endsAt:stop].upper():
                    required.append(bare)
            # The comment block that follows the signature is the description.
            after = text[signatureEnd + 1:signatureEnd + 2600]
            comment = re.match(r"\s*/\*(.*?)\*/", after, re.S)
            body = comment.group(1) if comment else ""

            shown = required or names[:3]
            usage = f"%{name}(" + ", ".join(f"{p}=" for p in shown) + ")"
            if len(names) > len(shown):
                usage = usage[:-1] + f", ...)  /* {len(names)} parameters */"
            rows.append({
                "Name": name,
                "Kind": "macro",
                "File": relative,
                "Usage": usage,
                "Description": firstSentences(body, 3) or "SAS macro.",
                "Parameters": ", ".join(names),
            })
    return rows


# --------------------------------------------------------------------------
# page
# --------------------------------------------------------------------------

PAGE = """<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>cgs_ai -- Component Reference v__VERSION__</title>

<!--
=====================================================================
  cgs_ai COMPONENT REFERENCE
  GENERATED FILE -- DO NOT EDIT BY HAND.

  Built by src/utils/build_component_docs.py from the source headers in
  src/ps, src/py and src/sas. Re-run that script after changing src/ and
  this page is current again; edits made here are lost on the next build.

  OFFLINE BY DESIGN. AG Grid is loaded from scripts/ and styles/ beside
  this file, never from a CDN, so the page works on a share with no
  outbound internet access. Keep those folders with the .html when you
  copy it anywhere.
=====================================================================
-->

<link rel="stylesheet" href="styles/ag-grid.css">
<link rel="stylesheet" href="styles/ag-theme-alpine.css">
<style>
* { margin: 0; padding: 0; box-sizing: border-box; }
body {
    font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
    background: #f0f0f0; font-size: 11px; color: #222;
    display: flex; flex-direction: column; height: 100vh; overflow: hidden;
}
.header {
    background: #4a7ba7; color: #fff; padding: 15px 20px;
    border-bottom: 2px solid #3a6b97; position: relative; flex-shrink: 0;
}
.header h1 { font-size: 16px; font-weight: 600; }
.header p  { font-size: 11px; opacity: .95; margin-top: 3px; }
.top-nav { position: absolute; top: 15px; right: 20px; }
.top-nav a {
    color: #fff; text-decoration: none; font-size: 11px; font-weight: 600;
    margin-left: 14px; opacity: .95;
}
.top-nav a:hover { text-decoration: underline; }

.toolbar {
    display: flex; gap: 8px; align-items: center; padding: 8px 16px;
    background: #fff; border-bottom: 1px solid #d0d7de; flex-shrink: 0;
}
.btn {
    padding: 5px 12px; font-size: 11px; font-weight: 600; border: 1px solid #c0c7cf;
    border-radius: 3px; background: #fff; color: #333; cursor: pointer;
    font-family: inherit;
}
.btn:hover { background: #f3f6f9; }
.btn-primary { background: #4a7ba7; border-color: #3a6b97; color: #fff; }
.btn-primary:hover { background: #3a6b97; }
#quickSearch {
    flex: 1 1 auto; max-width: 420px; padding: 5px 9px; font-size: 11px;
    border: 1px solid #c0c7cf; border-radius: 3px; font-family: inherit;
    outline: none;
}
#quickSearch:focus { border-color: #4a7ba7; }

.info-bar {
    display: flex; gap: 6px; flex-wrap: wrap; padding: 6px 16px;
    background: #f7f9fb; border-bottom: 1px solid #e3e8ee; flex-shrink: 0;
}
.pill {
    background: #fff; border: 1px solid #dde3ea; border-radius: 10px;
    padding: 2px 9px; font-size: 10px; color: #556;
}
.pill strong { color: #222; }

.tab-bar {
    display: flex; gap: 2px; padding: 0 16px; background: #eef2f6;
    border-bottom: 1px solid #d0d7de; flex-shrink: 0;
}
.tab-btn {
    padding: 7px 14px; font-size: 11px; font-weight: 600; border: none;
    background: transparent; color: #556; cursor: pointer;
    border-bottom: 2px solid transparent; font-family: inherit;
}
.tab-btn:hover  { color: #222; }
.tab-btn.active { color: #4a7ba7; background: #fff; border-bottom-color: #4a7ba7; }

.panel-host { flex: 1 1 auto; min-height: 0; display: flex; flex-direction: column; }
.panel { display: none; flex: 1 1 auto; min-height: 0; overflow: auto; padding: 12px 16px; }
.panel.active { display: flex; flex-direction: column; }
.grid-host { flex: 1 1 auto; min-height: 320px; width: 100%; }

.cell-code {
    font-family: 'Consolas', 'Courier New', monospace; font-size: 11px;
    color: #0b5394;
}
.kind-tag {
    display: inline-block; padding: 1px 6px; border-radius: 3px;
    font-size: 9px; font-weight: 700; text-transform: uppercase;
    letter-spacing: .3px;
}
.kind-module   { background: #e8f0fe; color: #1a53a8; }
.kind-script   { background: #e8f0fe; color: #1a53a8; }
.kind-macro    { background: #e8f0fe; color: #1a53a8; }
.kind-function { background: #eef2f6; color: #55606c; }

.doc { max-width: 1000px; line-height: 1.65; }
.doc h2 { font-size: 14px; color: #2d5a8a; margin: 18px 0 8px; }
.doc h2:first-child { margin-top: 0; }
.doc h3 { font-size: 12px; color: #333; margin: 14px 0 6px; }
.doc p, .doc li { font-size: 11px; margin-bottom: 7px; }
.doc ul { margin-left: 18px; }
.doc code {
    font-family: 'Consolas','Courier New',monospace; background: #eef2f6;
    padding: 1px 5px; border-radius: 3px; color: #0b5394;
}
.doc pre {
    background: #1e1e1e; color: #d4d4d4; padding: 10px 12px; border-radius: 4px;
    font-family: 'Consolas','Courier New',monospace; font-size: 11px;
    overflow-x: auto; margin-bottom: 10px; line-height: 1.5;
}
.doc table { border-collapse: collapse; margin-bottom: 12px; }
.doc th, .doc td {
    border: 1px solid #dde3ea; padding: 5px 9px; font-size: 11px; text-align: left;
}
.doc th { background: #eef2f6; font-weight: 600; }
.stat-row { display: flex; gap: 10px; flex-wrap: wrap; margin-bottom: 16px; }
.stat {
    background: #fff; border: 1px solid #dde3ea; border-radius: 4px;
    padding: 10px 16px; min-width: 120px;
}
.stat .n { font-size: 20px; font-weight: 700; color: #4a7ba7; }
.stat .l { font-size: 10px; color: #667; text-transform: uppercase; letter-spacing: .4px; }
.note {
    background: #fff8e6; border-left: 3px solid #e0a800; padding: 9px 12px;
    margin-bottom: 12px; font-size: 11px;
}
</style>
</head>
<body>

<div class="header">
    <h1>cgs_ai &mdash; Component Reference</h1>
    <p>PowerShell scripts, Python modules and SAS macros available to CGS
       Administrators &middot; generated __DATE__ &middot; v__VERSION__</p>
    <div class="top-nav">
        <a href="#" id="navAbout">About</a>
        <a href="#" id="navHelp">Help</a>
    </div>
</div>

<div class="toolbar">
    <input type="search" id="quickSearch"
           placeholder="Quick search across all columns on the active tab&hellip;">
    <button class="btn" id="clearFiltersBtn">Clear Filters</button>
    <button class="btn" id="autoSizeBtn">Auto-Size</button>
    <button class="btn" id="expandBtn">Expand Descriptions</button>
    <button class="btn btn-primary" id="exportBtn">Export CSV</button>
</div>

<div class="info-bar">
    <span class="pill">Tab: <strong id="infoTab">Overview</strong></span>
    <span class="pill">Components: <strong id="infoRows">0</strong></span>
    <span class="pill">Showing: <strong id="infoFiltered">0</strong></span>
    <span class="pill">PowerShell: <strong id="infoPs">0</strong></span>
    <span class="pill">Python: <strong id="infoPy">0</strong></span>
    <span class="pill">SAS: <strong id="infoSas">0</strong></span>
</div>

<div class="tab-bar">
    <button class="tab-btn active" data-panel="overviewPanel">Overview</button>
    <button class="tab-btn" data-panel="psPanel"  data-grid="ps">PowerShell Scripts</button>
    <button class="tab-btn" data-panel="pyPanel"  data-grid="py">Python Modules</button>
    <button class="tab-btn" data-panel="sasPanel" data-grid="sas">SAS Macros</button>
    <button class="tab-btn" data-panel="allPanel" data-grid="all">All Components</button>
    <button class="tab-btn" data-panel="helpPanel">How to Use</button>
</div>

<div class="panel-host">

  <div class="panel active" id="overviewPanel">
    <div class="doc">
      <div class="stat-row">
        <div class="stat"><div class="n" id="statPs">0</div><div class="l">PowerShell</div></div>
        <div class="stat"><div class="n" id="statPy">0</div><div class="l">Python</div></div>
        <div class="stat"><div class="n" id="statSas">0</div><div class="l">SAS</div></div>
        <div class="stat"><div class="n" id="statAll">0</div><div class="l">Total</div></div>
      </div>

      <h2>What this page is</h2>
      <p>A browsable index of every component in the <code>cgs_ai</code>
         toolkit, in the three languages it ships in. Each tab holds a
         sortable, filterable table with the <strong>name</strong>, the
         <strong>usage</strong> (the real call signature) and a
         <strong>description</strong> of what the component does.</p>

      <div class="note">
        <strong>Generated file.</strong> This page is built from the source
        headers by <code>src/utils/build_component_docs.py</code>. Do not
        edit it by hand &mdash; re-run that script after changing
        <code>src/</code> instead. A component table maintained by hand goes
        stale the first time someone adds a function, and a stale API list
        is worse than none: it sends people looking for something that moved.
      </div>

      <h2>The three languages, and when to use which</h2>
      <table>
        <tr><th>Language</th><th>Where it runs</th><th>Reach for it when</th></tr>
        <tr><td><strong>SAS</strong></td>
            <td>Inside an existing SAS session or Enterprise Guide flow</td>
            <td>You are already in SAS. The macros are thin wrappers that
                launch the PowerShell or Python implementation, so you get
                the same behaviour without leaving your program.</td></tr>
        <tr><td><strong>PowerShell</strong></td>
            <td>Any Windows machine, no install</td>
            <td>Nothing is installed and nothing may be. Every script runs
                on stock Windows PowerShell 5.1.</td></tr>
        <tr><td><strong>Python</strong></td>
            <td>Anywhere Python 3.9+ is available</td>
            <td>You want the richest version, or you are composing steps in a
                notebook or a pipeline.</td></tr>
      </table>

      <h2>Reading the tables</h2>
      <ul>
        <li><strong>Kind</strong> separates an entry point from a helper.
            <span class="kind-tag kind-module">module</span>
            <span class="kind-tag kind-script">script</span>
            <span class="kind-tag kind-macro">macro</span>
            are the things you call;
            <span class="kind-tag kind-function">function</span>
            entries are the pieces they are built from, listed so the page
            is a complete index rather than a summary.</li>
        <li><strong>Usage</strong> is taken from the actual signature in the
            source, not from prose, so it cannot drift from the code.</li>
        <li><strong>File</strong> is where to look when the description is
            not enough. Every source file carries a fuller header than fits
            in a table cell.</li>
      </ul>
    </div>
  </div>

  <div class="panel" id="psPanel"><div class="grid-host" id="gridPs"></div></div>
  <div class="panel" id="pyPanel"><div class="grid-host" id="gridPy"></div></div>
  <div class="panel" id="sasPanel"><div class="grid-host" id="gridSas"></div></div>
  <div class="panel" id="allPanel"><div class="grid-host" id="gridAll"></div></div>

  <div class="panel" id="helpPanel">
    <div class="doc">
      <h2>How to use the components</h2>

      <h3>From SAS</h3>
      <p>Include the macro library once, then call the wrapper. The macros
         shell out to PowerShell by default; pass <code>engine=py</code> for
         the Python implementation.</p>
      <pre>%include "&lt;root&gt;\\src\\sas\\cgsCore.sas";
%include "&lt;root&gt;\\src\\sas\\cgsFunctions.sas";

%scanFileSystem(input_folder_root=%str(\\\\server\\logs),
                extract_keyword=%str(real time;cpu time),
                output_file_path=%str(C:\\temp\\scan.csv),
                engine=ps);</pre>
      <p><strong>SAS must be running with XCMD</strong> for any wrapper that
         launches an engine. Without it the macro stops and says so rather
         than failing quietly.</p>

      <h3>From PowerShell</h3>
      <p>Each script is self-contained and takes its parameters on the
         command line. No module needs installing.</p>
      <pre>.\\scanFileSystem.ps1 -input_folder_root "\\\\server\\logs" `
                     -extract_keyword "real time;cpu time" `
                     -output_file_path "C:\\temp\\scan.csv"</pre>

      <h3>From Python</h3>
      <p>Import the function, or drive it from the CLI dispatcher.</p>
      <pre>from src.py.scanFileSystem import scanFileSystem
result = scanFileSystem(input_folder_root=[r"\\\\server\\logs"],
                        extract_keyword=["real time"],
                        output_file_path=r"C:\\temp\\scan.csv")

# or, from a terminal:
python src\\py\\main.py scanFileSystem --input-folder-root "\\\\server\\logs" ^
    --extract-keyword "real time"</pre>

      <h3>Two conventions worth knowing</h3>
      <ul>
        <li><strong>Lists are semicolon-delimited</strong>, never comma, on
            every command line in all three languages. A comma is legal
            inside an email display name and inside a Windows path, so
            splitting on it breaks real values.</li>
        <li><strong>Flag spelling differs by engine.</strong> PowerShell
            takes <code>-under_scored</code> names; Python takes
            <code>--hyphen-ated</code> ones. The SAS wrappers handle this
            for you, which is why they branch on <code>engine=</code>.</li>
      </ul>

      <h3>Where the package lives</h3>
      <p>The share path is held in one place,
         <code>src/config/paths.ini</code>. Everything else derives from it,
         so moving the package is a single edit rather than a
         search-and-replace. Check what is currently resolved with:</p>
      <pre>python src\\config\\paths.py</pre>
    </div>
  </div>

</div>

<script src="scripts/ag-grid-community.min.js"></script>
<script>
/* ===================================================================
   DATA -- emitted by build_component_docs.py from the source headers.
   =================================================================== */
const COMPONENTS = __DATA__;

const $ = id => document.getElementById(id);
const GRIDS = {};            /* key -> { api, host, rows } */
/* null while a non-grid tab (Overview, How to Use) is showing. The grids
   are built at boot and each fires onGridReady, so without this the first
   grid to become ready overwrote the Overview tab's totals with its own
   row count -- the page opened reading "Components: 100" on a tab that is
   describing all 237. */
let activeGrid = null;

/* ---------------- cell renderers ---------------- */
function kindCell(p) {
    if (!p.value) return '';
    const span = document.createElement('span');
    span.className = 'kind-tag kind-' + p.value;
    span.textContent = p.value;
    return span;
}
function codeCell(p) {
    const span = document.createElement('span');
    span.className = 'cell-code';
    span.textContent = p.value == null ? '' : String(p.value);
    return span;
}

/* ---------------- grid construction ---------------- */
function columns() {
    return [
        { field: 'Name', headerName: 'Name', minWidth: 190, flex: 1.1,
          cellClass: 'cell-code',
          tooltipValueGetter: p => p.data ? p.data.File : '' },
        { field: 'Kind', headerName: 'Kind', minWidth: 96, maxWidth: 110,
          flex: 0, cellRenderer: kindCell },
        { field: 'Usage', headerName: 'Usage', minWidth: 300, flex: 2,
          cellRenderer: codeCell,
          tooltipValueGetter: p => p.value },
        { field: 'Description', headerName: 'Description', minWidth: 340,
          flex: 3, wrapText: false, autoHeight: false,
          tooltipValueGetter: p => p.value },
        { field: 'File', headerName: 'File', minWidth: 170, flex: 1,
          cellClass: 'cell-code' }
    ];
}

function buildGrid(key, hostId, rows) {
    const host = $(hostId);
    host.className = 'grid-host ag-theme-alpine';
    const options = {
        theme: 'legacy',          /* the CSS-file themes need this on v33+ */
        columnDefs: columns(),
        rowData: rows,
        defaultColDef: {
            sortable: true, filter: true, resizable: true,
            floatingFilter: true, minWidth: 110
        },
        pagination: true,
        paginationPageSize: 50,
        paginationPageSizeSelector: [25, 50, 100, 250],
        animateRows: false,
        rowSelection: 'multiple',
        suppressDragLeaveHidesColumns: true,
        tooltipShowDelay: 300,
        onFilterChanged: () => { if (key === activeGrid) updatePills(); },
        onGridReady: p => { GRIDS[key].api = p.api; if (key === activeGrid) updatePills(); }
    };
    GRIDS[key] = { api: null, host: host, rows: rows };
    agGrid.createGrid(host, options);
}

/* ---------------- info pills ---------------- */
function showTotals() {
    const total = COMPONENTS.all.length.toLocaleString('en-US');
    $('infoRows').textContent = total;
    $('infoFiltered').textContent = total;
}

function updatePills() {
    if (!activeGrid) { showTotals(); return; }
    const grid = GRIDS[activeGrid];
    if (!grid || !grid.api) return;
    let shown = 0;
    grid.api.forEachNodeAfterFilter(() => shown++);
    $('infoRows').textContent = grid.rows.length.toLocaleString('en-US');
    $('infoFiltered').textContent = shown.toLocaleString('en-US');
}

/* ---------------- toolbar ---------------- */
$('quickSearch').addEventListener('input', e => {
    const grid = GRIDS[activeGrid];
    if (grid && grid.api) {
        grid.api.setGridOption('quickFilterText', e.target.value);
    }
});
$('clearFiltersBtn').addEventListener('click', () => {
    const grid = GRIDS[activeGrid];
    if (grid && grid.api) {
        grid.api.setFilterModel(null);
        grid.api.setGridOption('quickFilterText', '');
    }
    $('quickSearch').value = '';
});
$('autoSizeBtn').addEventListener('click', () => {
    const grid = GRIDS[activeGrid];
    if (grid && grid.api) {
        grid.api.autoSizeAllColumns();
    }
});
let expanded = false;
$('expandBtn').addEventListener('click', () => {
    expanded = !expanded;
    $('expandBtn').textContent = expanded ? 'Collapse Descriptions'
                                          : 'Expand Descriptions';
    Object.keys(GRIDS).forEach(key => {
        const grid = GRIDS[key];
        if (!grid.api) return;
        grid.api.setGridOption('columnDefs', columns().map(col => {
            if (col.field === 'Description') {
                return Object.assign({}, col, { wrapText: expanded,
                                                autoHeight: expanded });
            }
            return col;
        }));
    });
});
$('exportBtn').addEventListener('click', () => {
    const grid = GRIDS[activeGrid];
    if (grid && grid.api) {
        grid.api.exportDataAsCsv({ fileName: 'cgs_ai_components_' + activeGrid + '.csv' });
    }
});

/* ---------------- tabs ---------------- */
document.querySelectorAll('.tab-btn').forEach(btn => {
    btn.addEventListener('click', () => {
        document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
        document.querySelectorAll('.panel').forEach(p => p.classList.remove('active'));
        btn.classList.add('active');
        $(btn.dataset.panel).classList.add('active');
        $('infoTab').textContent = btn.textContent.trim();
        if (btn.dataset.grid) {
            activeGrid = btn.dataset.grid;
            $('quickSearch').value = '';
            const grid = GRIDS[activeGrid];
            if (grid && grid.api) {
                grid.api.setGridOption('quickFilterText', '');
                /* The grid was sized while its panel was display:none, so
                   it must be told to measure again now that it is visible.
                   Without this the columns render at zero width. */
                setTimeout(() => { grid.api.sizeColumnsToFit(); updatePills(); }, 0);
            }
        } else {
            activeGrid = null;
            showTotals();
        }
    });
});

$('navAbout').addEventListener('click', e => {
    e.preventDefault();
    alert('cgs_ai Component Reference v__VERSION__\\n\\n'
        + 'Generated __DATE__ by src/utils/build_component_docs.py from the '
        + 'source headers in src/ps, src/py and src/sas.\\n\\n'
        + COMPONENTS.ps.length + ' PowerShell, '
        + COMPONENTS.py.length + ' Python, '
        + COMPONENTS.sas.length + ' SAS components.');
});
$('navHelp').addEventListener('click', e => {
    e.preventDefault();
    document.querySelector('[data-panel="helpPanel"]').click();
});

/* ---------------- boot ---------------- */
buildGrid('ps',  'gridPs',  COMPONENTS.ps);
buildGrid('py',  'gridPy',  COMPONENTS.py);
buildGrid('sas', 'gridSas', COMPONENTS.sas);
buildGrid('all', 'gridAll', COMPONENTS.all);

$('infoPs').textContent  = $('statPs').textContent  = COMPONENTS.ps.length;
$('infoPy').textContent  = $('statPy').textContent  = COMPONENTS.py.length;
$('infoSas').textContent = $('statSas').textContent = COMPONENTS.sas.length;
$('statAll').textContent = COMPONENTS.all.length;
$('infoRows').textContent = COMPONENTS.all.length.toLocaleString('en-US');
$('infoFiltered').textContent = COMPONENTS.all.length.toLocaleString('en-US');
</script>
</body>
</html>
"""


def buildPage(srcDir: Path, outPath: Path) -> Dict[str, Any]:
    """Harvest every component and write the HTML page.

    Args:
        srcDir (Path)  - the src/ folder to read.
        outPath (Path) - the .html to write.

    Returns:
        dict with OutputPath and a count per language.
    """
    powershell = powershellComponents(srcDir)
    python = pythonComponents(srcDir)
    sas = sasComponents(srcDir)
    everything = (
        [dict(row, Language="PowerShell") for row in powershell]
        + [dict(row, Language="Python") for row in python]
        + [dict(row, Language="SAS") for row in sas]
    )

    data = {"ps": powershell, "py": python, "sas": sas, "all": everything}
    page = (PAGE
            .replace("__DATA__", json.dumps(data, indent=1))
            .replace("__DATE__", date.today().isoformat())
            .replace("__VERSION__", __version__))

    outPath.parent.mkdir(parents=True, exist_ok=True)
    outPath.write_text(page, encoding="utf-8")
    return {"OutputPath": str(outPath), "PowerShell": len(powershell),
            "Python": len(python), "SAS": len(sas), "Total": len(everything)}


def main(argv: Optional[List[str]] = None) -> int:
    """Build the page. Returns 0, or 2 when src/ cannot be found."""
    argv = list(sys.argv[1:] if argv is None else argv)
    here = Path(__file__).resolve()
    srcDir = Path(argv[0]) if argv else here.parent.parent
    if not (srcDir / "py").is_dir():
        print(f"not a src/ folder: {srcDir}", file=sys.stderr)
        return 2
    outPath = (Path(argv[1]) if len(argv) > 1
               else srcDir.parent / "docs" / "html" / "cgs_ai_components.html")
    result = buildPage(srcDir, outPath)
    print(f"wrote {result['OutputPath']}")
    print(f"  PowerShell {result['PowerShell']}, Python {result['Python']}, "
          f"SAS {result['SAS']} -- {result['Total']} components")
    return 0


if __name__ == "__main__":
    sys.exit(main())
