"""
=====================================================================
  Program Name  : build_md_docx.py
  Author        : Manuel Figallo
  Purpose       : Convert every Markdown file in the package to a .docx
                  twin, so a reader who only opens Word sees the same
                  content as a reader who browses the repository.
  Version       : 1.0beta
  Created       : 2026-12-24
  Last Modified : 2026-12-24

  Dependencies:
    python-docx. Install with 'pip install python-docx'.

  Description:
    THE .md IS THE SOURCE OF TRUTH; the .docx is generated from it. Doing
    it the other way round -- or letting both be edited -- is how the two
    drift, and a reader has no way to tell which copy is current.

    EVERY Markdown file is converted, README.md included. It used to be an
    exception, because the file called README.docx was not a twin of it at
    all: it was the full manual, built from src/utils/readme_content.py,
    and converting README.md over it would have destroyed the section
    numbering, the tables and the VS Code tutorial.

    That manual is now named cgs_ai_Reference_Manual.docx, which is what
    it is. The shared basename was the whole problem -- it implied the two
    files said the same thing while one quietly held three times the
    content -- so README.docx is now an ordinary, faithful conversion of
    README.md like every other twin here.

    Supported Markdown: ATX headings, paragraphs, fenced code blocks,
    pipe tables, bullet and numbered lists (nested), block quotes,
    horizontal rules, and inline bold, italic, code and links. That is
    everything the package's own Markdown uses -- checked, not assumed.

  Input Parameters (required first):
    root    (optional, str) - the package folder to sweep; defaults to the
              cgs_ai folder containing this file.
    --check (optional flag) - report what is missing or stale and exit 1
              without writing anything. For a build gate.

  Usage:
      python src/utils/build_md_docx.py
      python src/utils/build_md_docx.py --check
=====================================================================
"""

from __future__ import annotations

import re
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

__version__ = "1.0beta"

#: Markdown that is NOT converted here, and why. Empty on purpose: the one
#: exception went away when the full manual stopped being called README.docx
#: and took its own name, cgs_ai_Reference_Manual.docx.
SKIP: Dict[str, str] = {}

#: Folders never swept: build caches and anything not ours.
SKIP_DIRS = {".pytest_cache", "__pycache__", ".git", ".venv", "node_modules"}

NAVY = "1F3864"
HEADER_FILL = "2E75B6"
CODE_FILL = "F2F2F2"
QUOTE_FILL = "FFF8E6"


# --------------------------------------------------------------------------
# docx helpers
# --------------------------------------------------------------------------

def _shade(element: Any, fill: str) -> None:
    """Paint a paragraph or table cell background."""
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    shading = OxmlElement("w:shd")
    shading.set(qn("w:val"), "clear")
    shading.set(qn("w:color"), "auto")
    shading.set(qn("w:fill"), fill)
    element.get_or_add_pPr().append(shading) if hasattr(element, "get_or_add_pPr") \
        else element.append(shading)


def _shadeParagraph(paragraph: Any, fill: str) -> None:
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    shading = OxmlElement("w:shd")
    shading.set(qn("w:val"), "clear")
    shading.set(qn("w:color"), "auto")
    shading.set(qn("w:fill"), fill)
    paragraph._p.get_or_add_pPr().append(shading)


def _shadeCell(cell: Any, fill: str) -> None:
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    shading = OxmlElement("w:shd")
    shading.set(qn("w:val"), "clear")
    shading.set(qn("w:color"), "auto")
    shading.set(qn("w:fill"), fill)
    cell._tc.get_or_add_tcPr().append(shading)


def _horizontalRule(paragraph: Any) -> None:
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    borders = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:color"), "BFBFBF")
    borders.append(bottom)
    paragraph._p.get_or_add_pPr().append(borders)


# --------------------------------------------------------------------------
# inline markdown
# --------------------------------------------------------------------------

#: Inline spans, in the order they must be tried. Code first: a `**` inside
#: backticks is literal, not bold.
INLINE = re.compile(
    # Double-backtick FIRST: ``Ctrl+` `` is how Markdown embeds a literal
    # backtick in code, and a single-backtick pattern mis-parses it.
    r"(?P<code2>``.+?``)"
    r"|(?P<code>`[^`]+`)"
    r"|(?P<link>\[(?P<linkText>[^\]]+)\]\((?P<href>[^)]+)\))"
    r"|(?P<bold>\*\*[^*]+\*\*)"
    r"|(?P<italic>(?<![*\w])\*[^*\n]+\*(?!\*))"
)


def addInline(paragraph: Any, text: str, bold: bool = False,
              italic: bool = False) -> None:
    """Write `text` into `paragraph`, honouring inline Markdown.

    RECURSIVE, because the markup nests: `**``paths.ini``**` is code inside
    bold, and a flat left-to-right pass matched the bold first and emitted
    the backticks literally. Each span re-parses its own content, carrying
    the emphasis it inherited.

    Args:
        paragraph - a python-docx paragraph to append runs to.
        text (str) - Markdown source for one paragraph, already unwrapped.
        bold (bool)   - emphasis inherited from an enclosing span.
        italic (bool) - ditto.
    """
    from docx.shared import Pt, RGBColor

    def plain(chunk: str, mono: bool = False) -> None:
        if not chunk:
            return
        run = paragraph.add_run(chunk)
        run.bold = bold or None
        run.italic = italic or None
        if mono:
            run.font.name = "Consolas"
            run.font.size = Pt(9.5)
            run.font.color.rgb = RGBColor(0x0B, 0x53, 0x94)

    cursor = 0
    for match in INLINE.finditer(text):
        if match.start() > cursor:
            plain(text[cursor:match.start()])
        if match.group("code2"):
            plain(match.group("code2")[2:-2].strip(), mono=True)
        elif match.group("code"):
            plain(match.group("code")[1:-1], mono=True)
        elif match.group("link"):
            # Rendered as text plus the target, because a reader with the
            # .docx on a share cannot follow a relative repository link --
            # dropping the href would lose where the thing actually is.
            before = len(paragraph.runs)
            addInline(paragraph, match.group("linkText"), bold, italic)
            for run in paragraph.runs[before:]:
                run.underline = True
            href = match.group("href")
            if not href.startswith("#"):
                trailer = paragraph.add_run(f" ({href})")
                trailer.font.size = Pt(8)
        elif match.group("bold"):
            addInline(paragraph, match.group("bold")[2:-2], True, italic)
        elif match.group("italic"):
            addInline(paragraph, match.group("italic")[1:-1], bold, True)
        cursor = match.end()
    if cursor < len(text):
        plain(text[cursor:])


# --------------------------------------------------------------------------
# block markdown
# --------------------------------------------------------------------------

def splitRow(line: str) -> List[str]:
    """Cells of a pipe-table row, outer pipes removed."""
    stripped = line.strip()
    if stripped.startswith("|"):
        stripped = stripped[1:]
    if stripped.endswith("|"):
        stripped = stripped[:-1]
    return [cell.strip() for cell in stripped.split("|")]


def isDivider(line: str) -> bool:
    """True for a table's |---|---| separator row."""
    return bool(re.fullmatch(r"\s*\|?[\s:|-]+\|?\s*", line)) and "-" in line


def convertMarkdown(mdPath: Path, docxPath: Path) -> Dict[str, Any]:
    """Render one Markdown file as a .docx.

    Args:
        mdPath (Path)   - the Markdown source.
        docxPath (Path) - the .docx to write; its folder is created.

    Returns:
        dict with Source, Output, Headings, Tables, CodeBlocks, Paragraphs.

    Raises:
        ImportError - python-docx is not installed.
        OSError     - the source cannot be read or the target written.
    """
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt, RGBColor, Inches

    lines = mdPath.read_text(encoding="utf-8").splitlines()
    document = Document()

    # House styling, matching the other generated documents.
    normal = document.styles["Normal"]
    normal.font.name = "Segoe UI"
    normal.font.size = Pt(10)
    for level, size in ((1, 16), (2, 13), (3, 11.5), (4, 10.5)):
        style = document.styles[f"Heading {level}"]
        style.font.name = "Segoe UI"
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = RGBColor.from_string(NAVY)

    counts = {"Headings": 0, "Tables": 0, "CodeBlocks": 0, "Paragraphs": 0}
    index = 0
    titleDone = False
    paragraphBuffer: List[str] = []

    def flushParagraph() -> None:
        nonlocal paragraphBuffer
        if not paragraphBuffer:
            return
        paragraph = document.add_paragraph()
        addInline(paragraph, " ".join(paragraphBuffer))
        paragraph.paragraph_format.space_after = Pt(6)
        counts["Paragraphs"] += 1
        paragraphBuffer = []

    while index < len(lines):
        line = lines[index]
        stripped = line.strip()

        # ---- fenced code -------------------------------------------------
        if stripped.startswith("```"):
            flushParagraph()
            index += 1
            body: List[str] = []
            while index < len(lines) and not lines[index].strip().startswith("```"):
                body.append(lines[index])
                index += 1
            index += 1
            paragraph = document.add_paragraph()
            run = paragraph.add_run("\n".join(body) if body else " ")
            run.font.name = "Consolas"
            run.font.size = Pt(9)
            paragraph.paragraph_format.left_indent = Inches(0.15)
            paragraph.paragraph_format.space_before = Pt(4)
            paragraph.paragraph_format.space_after = Pt(8)
            _shadeParagraph(paragraph, CODE_FILL)
            counts["CodeBlocks"] += 1
            continue

        # ---- heading -------------------------------------------------------
        heading = re.match(r"^(#{1,6})\s+(.*)$", stripped)
        if heading:
            flushParagraph()
            level, text = len(heading.group(1)), heading.group(2).strip()
            # Through addInline, not add_run/add_heading: a heading such as
            # "# `src/config` -- all cgs_ai configuration" otherwise kept
            # its backticks as literal characters in the output.
            if level == 1 and not titleDone:
                paragraph = document.add_paragraph()
                addInline(paragraph, text)
                for run in paragraph.runs:
                    run.bold = True
                    run.font.size = Pt(20)
                    run.font.color.rgb = RGBColor.from_string(NAVY)
                paragraph.paragraph_format.space_after = Pt(10)
                titleDone = True
            else:
                paragraph = document.add_heading("", level=min(level, 4))
                addInline(paragraph, text)
            counts["Headings"] += 1
            index += 1
            continue

        # ---- table -----------------------------------------------------------
        if stripped.startswith("|") and index + 1 < len(lines) \
                and isDivider(lines[index + 1]):
            flushParagraph()
            header = splitRow(line)
            index += 2
            rows: List[List[str]] = []
            while index < len(lines) and lines[index].strip().startswith("|"):
                rows.append(splitRow(lines[index]))
                index += 1
            table = document.add_table(rows=1, cols=len(header))
            table.style = "Table Grid"
            for position, title in enumerate(header):
                cell = table.rows[0].cells[position]
                cell.text = ""
                addInline(cell.paragraphs[0], title)
                for run in cell.paragraphs[0].runs:
                    run.bold = True
                    run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                _shadeCell(cell, HEADER_FILL)
            for values in rows:
                cells = table.add_row().cells
                for position in range(len(header)):
                    value = values[position] if position < len(values) else ""
                    cells[position].text = ""
                    addInline(cells[position].paragraphs[0], value)
            document.add_paragraph().paragraph_format.space_after = Pt(4)
            counts["Tables"] += 1
            continue

        # ---- horizontal rule ---------------------------------------------
        if re.fullmatch(r"(-{3,}|\*{3,}|_{3,})", stripped):
            flushParagraph()
            _horizontalRule(document.add_paragraph())
            index += 1
            continue

        # ---- block quote ---------------------------------------------------
        if stripped.startswith(">"):
            flushParagraph()
            quoted: List[str] = []
            while index < len(lines) and lines[index].strip().startswith(">"):
                quoted.append(re.sub(r"^\s*>\s?", "", lines[index]))
                index += 1
            paragraph = document.add_paragraph()
            addInline(paragraph, " ".join(part.strip() for part in quoted
                                          if part.strip()))
            paragraph.paragraph_format.left_indent = Inches(0.25)
            paragraph.paragraph_format.space_after = Pt(8)
            _shadeParagraph(paragraph, QUOTE_FILL)
            counts["Paragraphs"] += 1
            continue

        # ---- list item -------------------------------------------------------
        listItem = re.match(r"^(\s*)([-*]|\d+\.)\s+(.*)$", line)
        if listItem:
            flushParagraph()
            indent = len(listItem.group(1)) // 2
            ordered = listItem.group(2).endswith(".")
            style = "List Number" if ordered else "List Bullet"
            if indent and f"{style} {min(indent + 1, 3)}" in \
                    [s.name for s in document.styles]:
                style = f"{style} {min(indent + 1, 3)}"
            paragraph = document.add_paragraph(style=style)
            addInline(paragraph, listItem.group(3).strip())
            paragraph.paragraph_format.space_after = Pt(2)
            counts["Paragraphs"] += 1
            index += 1
            continue

        # ---- blank / prose ---------------------------------------------------
        if not stripped:
            flushParagraph()
        else:
            paragraphBuffer.append(stripped)
        index += 1

    flushParagraph()
    docxPath.parent.mkdir(parents=True, exist_ok=True)
    document.save(str(docxPath))
    return dict(Source=str(mdPath), Output=str(docxPath), **counts)


# --------------------------------------------------------------------------
# sweep
# --------------------------------------------------------------------------

def markdownFiles(root: Path) -> List[Path]:
    """Every project Markdown file under `root`, caches excluded."""
    found = []
    for path in sorted(root.rglob("*.md")):
        if any(part in SKIP_DIRS for part in path.parts):
            continue
        found.append(path)
    return found


def docxText(docxPath: Path) -> str:
    """All readable text of a .docx: paragraphs first, then table cells."""
    from docx import Document
    document = Document(str(docxPath))
    parts = [paragraph.text for paragraph in document.paragraphs]
    for table in document.tables:
        for row in table.rows:
            parts.extend(cell.text for cell in row.cells)
    # Backticks are stripped from BOTH sides of the comparison. A
    # double-backtick span such as ``Ctrl+` `` renders as a literal
    # backtick in the .docx but has its backticks removed from the .md
    # probe, so leaving them in reported a false difference.
    # Backticks and asterisks are stripped from BOTH sides of the
    # comparison. They are markup in the .md and literal characters in the
    # rendered .docx -- ``Ctrl+` `` renders a real backtick, and a glob
    # like total_* keeps its star -- so leaving them in on one side only
    # reported differences that are not differences.
    flat = re.sub(r"\s+", " ", "\n".join(parts))
    return flat.replace("`", "").replace("*", "")


def contentMissingFrom(mdPath: Path, docxPath: Path) -> List[str]:
    """Passages of the Markdown that do not appear in the .docx.

    Compares WORDS, not formatting: the Markdown punctuation is stripped
    from each line and a distinctive opening phrase is looked for in the
    rendered text. That is what "no content lost" actually means here --
    the .docx is allowed to look different, not to say less.
    """
    body = docxText(docxPath)
    missing: List[str] = []
    inFence = False
    for raw in mdPath.read_text(encoding="utf-8").splitlines():
        line = raw.strip()
        if line.startswith("```"):
            inFence = not inFence
            continue
        if inFence or not line or re.fullmatch(r"[-*_|:\s]+", line):
            continue
        plain = re.sub(r"^#{1,6}\s*", "", line)
        plain = re.sub(r"^\s*([-*]|\d+\.)\s+", "", plain)
        plain = re.sub(r"^\s*>\s?", "", plain)
        # Model what addInline does with a link rather than just dropping
        # the target: it writes "text (href)", so a probe that kept only
        # the text stopped matching at the inserted target.
        plain = re.sub(r"\[([^\]]+)\]\(#[^)]*\)", r"\1", plain)
        plain = re.sub(r"\[([^\]]+)\]\(([^)]+)\)", r"\1 (\2)", plain)
        plain = plain.replace("**", "").replace("*", "")
        plain = plain.replace("`", "").replace("|", " ")
        plain = re.sub(r"\s+", " ", plain).strip()
        if len(plain) < 12:
            continue
        probe = " ".join(plain.split()[:8])
        if probe and probe not in body:
            missing.append(plain)
    return missing


def main(argv: Optional[List[str]] = None) -> int:
    """Convert, or with --check report staleness. Returns an exit code."""
    argv = list(sys.argv[1:] if argv is None else argv)
    check = "--check" in argv
    argv = [item for item in argv if item != "--check"]
    root = Path(argv[0]) if argv else Path(__file__).resolve().parent.parent.parent

    problems: List[str] = []
    written = 0
    for mdPath in markdownFiles(root):
        relative = mdPath.relative_to(root).as_posix()
        if mdPath.name in SKIP and mdPath.parent == root:
            print(f"  skip  {relative}\n          {SKIP[mdPath.name]}")
            continue
        docxPath = mdPath.with_suffix(".docx")
        if check:
            # BY CONTENT, not by timestamp. A git clone writes every file at
            # checkout time in an arbitrary order, so comparing mtimes would
            # report staleness at random and pass a genuinely stale file
            # just as often.
            if not docxPath.is_file():
                problems.append(f"{relative}: no .docx twin")
            else:
                missing = contentMissingFrom(mdPath, docxPath)
                if missing:
                    problems.append(
                        f"{relative}: {len(missing)} passage(s) in the .md are "
                        f"not in the .docx, e.g. {missing[0][:60]!r}")
            continue
        result = convertMarkdown(mdPath, docxPath)
        written += 1
        print(f"  wrote {docxPath.relative_to(root).as_posix()}  "
              f"({result['Headings']} headings, {result['Tables']} tables, "
              f"{result['CodeBlocks']} code blocks)")

    if check:
        if problems:
            print("STALE OR MISSING:")
            for problem in problems:
                print(f"  {problem}")
            return 1
        print("OK: every Markdown file has an up-to-date .docx twin.")
        return 0
    print(f"{written} file(s) converted.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
