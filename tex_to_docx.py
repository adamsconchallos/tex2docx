"""Convert a LaTeX paper to an editable Word document.

The converter targets article-style papers and understands:
  - multi-file documents via \\input/\\include (flattened before conversion)
  - natbib citations plus a \\bibliography{...} declaration; the .bib file is
    resolved relative to the root .tex (override with --bibliography)
  - booktabs/threeparttable tables and longtable
  - \\appendix section lettering (A, B, ...) with per-section table/figure/
    equation counters
  - figures via \\includegraphics; PDF figures are swapped for a same-named
    .png sibling because Word cannot display embedded PDFs

Documents that lack these constructs still convert; each rewrite is a no-op
when its construct is absent. It uses Pandoc for the semantic conversion and
then patches the generated DOCX styles/section settings to better match the
rendered LaTeX article format.
"""

from __future__ import annotations

import argparse
import html
import json
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
NS = {"w": W_NS, "m": M_NS}
ET.register_namespace("w", W_NS)
ET.register_namespace("m", M_NS)

INPUT_RE = re.compile(r"(?P<prefix>^[ \t]*)\\(?P<cmd>input|include)\{(?P<path>[^}]+)\}", re.MULTILINE)
TABLE_RE = re.compile(r"\\begin\{table\}")
FIGURE_RE = re.compile(r"\\includegraphics(?:\[[^\]]*\])?\{[^}]+\}")
FOOTNOTE_RE = re.compile(r"\\footnote\{")
TOKEN_RE = re.compile(
    r"\\appendix|\\(?P<section>section|subsection)(?P<section_star>\*)?\{(?P<title>[^}]*)\}|"
    r"\\begin\{(?P<env>table|figure|equation)\}|\\end\{(?P<endenv>table|figure|equation)\}|"
    r"\\label\{(?P<label>[^}]+)\}"
)
HTML_FIGURE_RE = re.compile(
    r'<figure id="(?P<id>[^"]+)">\s*<img src="(?P<src>[^"]+)"[^>]*/>\s*'
    r"<figcaption>(?P<caption>.*?)</figcaption>\s*</figure>",
    re.DOTALL,
)
CAPTION_TOKEN_RE = re.compile(
    r"\\appendix|\\section\*?\{[^{}]*\}|"
    r"\\begin\{(?P<env>table|figure)\}|\\end\{(?P<endenv>table|figure)\}|"
    r"(?P<caption>\\caption(?:\[[^\]]*\])?\{)"
)
CITATION_RE = re.compile(
    r"\\(?P<cmd>citep|citet|citealt|citealp)(?:\[[^\]]*\]){0,2}\{(?P<keys>[^}]+)\}"
)
BIBLIOGRAPHY_RE = re.compile(r"\\bibliography\{(?P<names>[^}]+)\}")
ANY_CITE_RE = re.compile(r"\\cite[a-z]*(?:\[[^\]]*\]){0,2}\{")
UNRESOLVED_CITATION_RE = re.compile(r"\[@[A-Za-z0-9_][^\]]*\]")
TABLE_NOTE_MARKER_RE = re.compile(
    r"TEX2DOCX_TABLE_NOTE_(?P<size>TINY|SCRIPTSIZE|FOOTNOTESIZE|SMALL|NORMALSIZE)"
)
TABLE_NOTE_END_MARKER = "TEX2DOCX_TABLE_NOTE_END"


def qn(tag: str) -> str:
    return f"{{{W_NS}}}{tag}"


def mqn(tag: str) -> str:
    return f"{{{M_NS}}}{tag}"


def require_tool(name: str) -> str:
    path = shutil.which(name)
    if not path:
        raise SystemExit(f"Required tool not found on PATH: {name}")
    return path


def run(command: list[str], cwd: Path) -> None:
    printable = " ".join(f'"{c}"' if " " in c else c for c in command)
    print(f"[tex_to_docx] {printable}")
    completed = subprocess.run(command, cwd=cwd, text=True)
    if completed.returncode != 0:
        raise SystemExit(completed.returncode)


def find_repo_root(start: Path) -> Path:
    current = start.resolve()
    for candidate in [current, *current.parents]:
        if (candidate / ".git").exists():
            return candidate
    return current


def build_reference_docx(path: Path, *, font: str, font_size_pt: int) -> None:
    """Create a small reference DOCX for Pandoc if one is not present."""
    require_tool("pandoc")
    path.parent.mkdir(parents=True, exist_ok=True)
    markdown = path.parent / "_tex_to_docx_reference.md"
    markdown.write_text(
        "\n".join(
            [
                "# Heading 1",
                "",
                "Normal paragraph.",
                "",
                "## Heading 2",
                "",
                "| Column | Value |",
                "|---|---:|",
                "| A | 1 |",
                "",
            ]
        ),
        encoding="utf-8",
    )
    try:
        run(["pandoc", str(markdown.name), "-o", str(path)], cwd=path.parent)
    finally:
        markdown.unlink(missing_ok=True)
    patch_docx_layout(path, font=font, font_size_pt=font_size_pt)


def find_bibliographies(flattened_tex: str, base_dir: Path) -> list[Path]:
    """Resolve the .bib files declared by \\bibliography{...} in the source.
    Commented lines are ignored; names resolve relative to the root .tex."""
    paths: list[Path] = []
    for line in flattened_tex.splitlines():
        code = re.split(r"(?<!\\)%", line, maxsplit=1)[0]
        for match in BIBLIOGRAPHY_RE.finditer(code):
            for name in match.group("names").split(","):
                name = name.strip()
                if not name:
                    continue
                candidate = (base_dir / name).resolve()
                if candidate.suffix != ".bib":
                    candidate = candidate.with_suffix(".bib")
                if candidate.exists() and candidate not in paths:
                    paths.append(candidate)
                elif not candidate.exists():
                    print(f"[tex_to_docx] warning: declared bibliography not found: {candidate}")
    return paths


def csl_date_is_empty(value: object) -> bool:
    """Return True only for structurally empty CSL date objects."""
    if not isinstance(value, dict):
        return False
    for key, component in value.items():
        if key == "date-parts":
            continue
        if component not in (None, "", [], {}):
            return False
    parts = value.get("date-parts")
    if parts is None:
        return not value
    return isinstance(parts, list) and all(
        isinstance(part, list)
        and all(component in (None, "") for component in part)
        for part in parts
    )


def strip_empty_issued_dates(entries: list[object]) -> int:
    """Remove empty issued fields so citeproc can disambiguate undated works."""
    stripped = 0
    for entry in entries:
        if (
            isinstance(entry, dict)
            and "issued" in entry
            and csl_date_is_empty(entry["issued"])
        ):
            del entry["issued"]
            stripped += 1
    return stripped


def prepare_citeproc_bibliographies(
    bibliographies: list[Path],
    work_dir: Path,
) -> list[Path]:
    """Convert BibTeX to CSL JSON and repair Pandoc's empty n.d. dates."""
    prepared: list[Path] = []
    for index, bibliography in enumerate(bibliographies, start=1):
        output = work_dir / f"bibliography-{index}.json"
        run(
            [
                "pandoc",
                str(bibliography.resolve()),
                "--from",
                "bibtex",
                "--to",
                "csljson",
                "--output",
                str(output.resolve()),
            ],
            cwd=work_dir,
        )
        entries = json.loads(output.read_text(encoding="utf-8"))
        if not isinstance(entries, list):
            raise SystemExit(
                f"Unexpected CSL JSON generated from bibliography: {bibliography}"
            )
        strip_empty_issued_dates(entries)
        output.write_text(
            json.dumps(entries, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
        prepared.append(output)
    return prepared


def resolve_tex_include(include_name: str, base_dir: Path) -> Path | None:
    include_path = (base_dir / include_name).resolve()
    candidates = [include_path]
    if include_path.suffix == "":
        candidates.append(include_path.with_suffix(".tex"))
    for candidate in candidates:
        if candidate.exists():
            return candidate
    return None


def flatten_tex(tex_path: Path, seen: set[Path] | None = None) -> str:
    """Recursively inline LaTeX \\input and \\include files for Pandoc."""
    seen = seen or set()
    tex_path = tex_path.resolve()
    if tex_path in seen:
        return f"% Skipped recursive include: {tex_path.name}\n"
    seen.add(tex_path)

    text = tex_path.read_text(encoding="utf-8")

    def replace(match: re.Match[str]) -> str:
        include_file = resolve_tex_include(match.group("path"), tex_path.parent)
        if include_file is None:
            return match.group(0)
        included = flatten_tex(include_file, seen)
        return (
            f"\n% >>> begin inlined {include_file.name}\n"
            f"{included}\n"
            f"% <<< end inlined {include_file.name}\n"
        )

    return INPUT_RE.sub(replace, text)


def matching_brace_index(text: str, open_index: int) -> int:
    depth = 0
    i = open_index
    while i < len(text):
        char = text[i]
        if char == "\\":
            i += 2
            continue
        if char == "{":
            depth += 1
        elif char == "}":
            depth -= 1
            if depth == 0:
                return i
        i += 1
    raise ValueError(f"Unmatched brace at offset {open_index}")


def pop_latex_command_arg(tex: str, command: str) -> tuple[str | None, str]:
    match = re.search(rf"\\{command}\{{", tex)
    if match is None:
        return None, tex
    open_index = match.end() - 1
    close_index = matching_brace_index(tex, open_index)
    content = tex[open_index + 1 : close_index]
    return content, tex[: match.start()] + tex[close_index + 1 :]


def pop_environment(tex: str, env: str) -> tuple[str | None, str]:
    pattern = re.compile(rf"\\begin\{{{env}\}}(?P<body>.*?)\\end\{{{env}\}}", re.DOTALL)
    match = pattern.search(tex)
    if match is None:
        return None, tex
    return match.group("body").strip(), tex[: match.start()] + tex[match.end() :]


def latex_inline_to_markdown(text: str) -> str:
    text = text.strip()
    text = text.replace("\r\n", "\n")
    text = re.sub(r"\\\\(?:\[[^\]]*\])?", "\n", text)
    text = text.replace(r"\$", "$")
    text = text.replace(r"\%", "%")
    text = text.replace(r"\&", "&")
    text = text.replace(r"\_", "_")
    text = text.replace(r"\#", "#")
    text = text.replace("``", '"').replace("''", '"')
    text = text.replace(r"\,", " ")
    text = text.replace("~", " ")

    simple_commands = {
        "textit": "*{}*",
        "emph": "*{}*",
        "textbf": "**{}**",
        "texttt": "`{}`",
        "textsuperscript": "^{}^",
    }
    changed = True
    while changed:
        changed = False
        for command, template in simple_commands.items():
            pattern = re.compile(rf"\\{command}\{{([^{{}}]*)\}}")
            text, n = pattern.subn(lambda m, t=template: t.format(m.group(1)), text)
            changed = changed or n > 0

    text = re.sub(r"\{([^{}]*)\}", r"\1", text)
    text = text.replace("{", "").replace("}", "")
    text = re.sub(r"\\[A-Za-z]+\s*", "", text)
    text = re.sub(r"[ \t]+\n", "\n", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def split_author_block(author_tex: str) -> tuple[list[str], list[str]]:
    def clean_author(part: str) -> str:
        part = re.sub(r"\\textsuperscript\{([^{}]+)\}", r" (\1)", part)
        return latex_inline_to_markdown(part)

    def clean_affiliation(part: str) -> str:
        part = re.sub(r"\{?\\normalsize\s*", "", part)
        part = re.sub(r"\\textsuperscript\{([^{}]+)\}", r"\1: ", part)
        return latex_inline_to_markdown(part)

    parts = re.split(r"\\\\(?:\[[^\]]*\])?", author_tex, maxsplit=1)
    author_part = parts[0]
    affiliation_part = parts[1] if len(parts) > 1 else ""
    authors = [
        clean_author(part)
        for part in re.split(r"\\and", author_part)
        if clean_author(part)
    ]
    affiliations = [
        clean_affiliation(part)
        for part in re.split(r"\\\\(?:\[[^\]]*\])?", affiliation_part)
        if clean_affiliation(part)
    ]
    return authors, affiliations


def extract_front_matter(tex: str) -> tuple[dict[str, object], str]:
    title_tex, tex = pop_latex_command_arg(tex, "title")
    author_tex, tex = pop_latex_command_arg(tex, "author")
    _, tex = pop_latex_command_arg(tex, "date")
    abstract_tex, tex = pop_environment(tex, "abstract")
    tex = re.sub(r"(?m)^[ \t]*\\maketitle[ \t]*$", "", tex)

    authors: list[str] = []
    affiliations: list[str] = []
    if author_tex:
        authors, affiliations = split_author_block(author_tex)

    front_matter: dict[str, object] = {
        "title": latex_inline_to_markdown(title_tex or ""),
        "authors": authors,
        "affiliations": affiliations,
        "abstract": latex_inline_to_markdown(abstract_tex or ""),
    }
    return front_matter, tex


def front_matter_markdown(front_matter: dict[str, object]) -> str:
    title = str(front_matter.get("title") or "").strip()
    authors = [str(x) for x in front_matter.get("authors", [])]
    affiliations = [str(x) for x in front_matter.get("affiliations", [])]
    abstract = str(front_matter.get("abstract") or "").strip()
    blocks: list[str] = []

    if title:
        blocks.extend(["::: {custom-style=\"Title\"}", title, ":::"])
    if authors:
        blocks.extend(["::: {custom-style=\"Author\"}", "; ".join(authors), ":::"])
    if affiliations:
        for affiliation in affiliations:
            blocks.extend(["::: {custom-style=\"Author\"}", affiliation, ":::"])
    if abstract:
        blocks.extend(["::: {custom-style=\"Abstract\"}", f"**Abstract.** {abstract}", ":::"])

    return "\n\n".join(blocks).strip()


def markdown_citation(keys: str, *, textual: bool) -> str:
    cite_keys = [key.strip() for key in keys.split(",") if key.strip()]
    if not cite_keys:
        return ""
    if textual:
        return "; ".join(f"@{key}" for key in cite_keys)
    return "[" + "; ".join(f"@{key}" for key in cite_keys) + "]"


def rewrite_caption_citations(caption: str) -> str:
    def replace(match: re.Match[str]) -> str:
        command = match.group("cmd")
        return markdown_citation(match.group("keys"), textual=command in {"citet", "citealt"})

    return CITATION_RE.sub(replace, caption)


def rewrite_caption_math(caption: str) -> str:
    """Convert caption math to plain text so Word captions remain searchable."""
    def math_to_text(match: re.Match[str]) -> str:
        math_text = match.group(1)
        math_text = re.sub(r"\\text\{([^{}]*)\}", r"\1", math_text)
        replacements = {
            r"\geq": ">=",
            r"\leq": "<=",
            r"\times": "x",
            r"\ell": "ell",
            r"\ln": "ln",
            r"\bar{M}": "Mbar",
        }
        for old, new in replacements.items():
            math_text = math_text.replace(old, new)
        math_text = re.sub(r"\^\{([^{}]+)\}", r"^\1", math_text)
        math_text = re.sub(r"_\{([^{}]+)\}", r"\1", math_text)
        math_text = math_text.replace("{", "").replace("}", "")
        math_text = math_text.replace("_", "")
        math_text = re.sub(r"\\[,;! ]", " ", math_text)
        math_text = re.sub(r"\\([A-Za-z]+)", r"\1", math_text)
        return " ".join(math_text.split())

    return re.sub(r"\$(.+?)\$", math_to_text, caption)


def clean_caption_content(caption: str) -> str:
    caption = rewrite_caption_citations(caption)
    caption = rewrite_caption_math(caption)
    return caption.strip()


def rewrite_paragraph_headings(tex: str) -> str:
    """Convert LaTeX run-in paragraphs to inline bold lead-ins for DOCX."""
    return re.sub(r"\\paragraph\{([^{}]+)\}\s*", r"\\textbf{\1} ", tex)


REFS_PLACEHOLDER = "TEX2DOCX_REFS_PLACEHOLDER"


def rewrite_appendix_headings(tex: str) -> str:
    """LaTeX's \\appendix resets section numbering to letters (A, B, C, ...).
    Pandoc's --number-sections does not honor this and would number appendices
    sequentially with the body sections. Replace \\section{X} with
    \\section*{A. X} after \\appendix so Pandoc skips auto-numbering, and
    pre-inject the letter+subsection prefix manually."""
    parts = re.split(r"\\appendix\b", tex, maxsplit=1)
    if len(parts) == 1:
        return tex
    body, appendix_part = parts

    section_count = 0
    subsection_count = 0
    current_letter = ""

    pieces: list[str] = []
    pos = 0
    head_re = re.compile(r"\\(?P<kind>section|subsection)(?P<star>\*?)\{")
    for match in head_re.finditer(appendix_part):
        if match.start() < pos:
            continue
        pieces.append(appendix_part[pos:match.start()])
        kind = match.group("kind")
        is_starred = match.group("star") == "*"
        open_index = match.end() - 1
        close_index = matching_brace_index(appendix_part, open_index)
        title = appendix_part[open_index + 1 : close_index]
        if is_starred:
            pieces.append(match.group(0) + title + "}")
        elif kind == "section":
            section_count += 1
            subsection_count = 0
            current_letter = appendix_letter(section_count)
            pieces.append(f"\\section*{{{current_letter}. {title}}}")
        else:
            subsection_count += 1
            prefix = f"{current_letter}.{subsection_count}" if current_letter else str(subsection_count)
            pieces.append(f"\\subsection*{{{prefix}. {title}}}")
        pos = close_index + 1
    pieces.append(appendix_part[pos:])
    return body + "".join(pieces)


def rewrite_bibliography_placeholder(tex: str) -> str:
    """Replace \\bibliography{...} and \\bibliographystyle{...} with a
    placeholder paragraph that survives the LaTeX -> markdown conversion.
    The placeholder is later replaced with a Pandoc references div so the
    bibliography lands at the LaTeX position (typically before the appendix)
    rather than at the document end."""
    tex = re.sub(r"\\bibliographystyle\{[^}]+\}\s*", "", tex)
    tex = re.sub(
        r"\\bibliography\{[^}]+\}\s*",
        f"\n\n\\\\section*{{References}}\n\n{REFS_PLACEHOLDER}\n\n",
        tex,
    )
    return tex


def rewrite_captions_for_docx(tex: str) -> str:
    """Make captions citation-safe and add Figure/Table prefixes for Word."""
    appendix = False
    appendix_section = 0
    table = 0
    figure = 0
    current_env: tuple[str, str] | None = None

    pieces: list[str] = []
    pos = 0
    for match in CAPTION_TOKEN_RE.finditer(tex):
        if match.start() < pos:
            continue
        pieces.append(tex[pos:match.start()])
        token = match.group(0)

        if token == r"\appendix":
            appendix = True
            appendix_section = 0
            table = 0
            figure = 0
            current_env = None
            pieces.append(token)
            pos = match.end()
            continue

        if token.startswith(r"\section"):
            if token.startswith(r"\section*"):
                pieces.append(token)
                pos = match.end()
                continue
            if appendix:
                appendix_section += 1
                table = 0
                figure = 0
            pieces.append(token)
            pos = match.end()
            continue

        env = match.group("env")
        if env == "table":
            table += 1
            prefix = appendix_letter(appendix_section) if appendix else ""
            current_env = ("Table", f"{prefix + '.' if prefix else ''}{table}")
            pieces.append(token)
            pos = match.end()
            continue
        if env == "figure":
            figure += 1
            prefix = appendix_letter(appendix_section) if appendix else ""
            current_env = ("Figure", f"{prefix + '.' if prefix else ''}{figure}")
            pieces.append(token)
            pos = match.end()
            continue

        if match.group("endenv"):
            current_env = None
            pieces.append(token)
            pos = match.end()
            continue

        if match.group("caption"):
            open_index = match.end() - 1
            close_index = matching_brace_index(tex, open_index)
            caption = clean_caption_content(tex[open_index + 1 : close_index])
            if current_env is not None:
                kind, number = current_env
                caption = f"\\textbf{{{kind} {number}.}} {caption}"
            pieces.append(token)
            pieces.append(caption)
            pieces.append("}")
            pos = close_index + 1
            continue

    pieces.append(tex[pos:])
    return "".join(pieces)


def strip_docx_irrelevant_latex(tex: str) -> str:
    drop_prefixes = (
        r"\makeatletter",
        r"\makeatother",
        r"\@addtoreset",
        r"\renewcommand{\thetable}",
        r"\renewcommand{\thefigure}",
        r"\renewcommand{\theequation}",
        r"\renewcommand{\theHtable}",
        r"\renewcommand{\theHfigure}",
        r"\renewcommand{\theHequation}",
        r"\setcounter{table}",
        r"\setcounter{figure}",
        r"\setcounter{equation}",
    )
    kept: list[str] = []
    for line in tex.splitlines():
        stripped = line.strip()
        if any(stripped.startswith(prefix) for prefix in drop_prefixes):
            continue
        kept.append(line)
    return "\n".join(kept)


INCLUDEGRAPHICS_RE = re.compile(r"(\\includegraphics(?:\[[^\]]*\])?\{)(?P<path>[^}]+)(\})")


def rewrite_figure_extensions(tex: str, base_dir: Path) -> str:
    """Swap PDF figures to PNG for DOCX; Word cannot display PDF images.
    Only rewrites when a same-named .png exists next to the referenced .pdf."""
    def repl(match: "re.Match[str]") -> str:
        path = match.group("path")
        if path.lower().endswith(".pdf"):
            candidate = path[:-4] + ".png"
            if (base_dir / candidate).exists():
                return match.group(1) + candidate + match.group(3)
            print(
                f"[tex_to_docx] warning: PDF figure without a .png sibling; "
                f"Word cannot display it: {path}"
            )
        return match.group(0)
    return INCLUDEGRAPHICS_RE.sub(repl, tex)


def normalize_latex_for_pandoc(tex: str) -> str:
    """Simplify table constructs that Pandoc's LaTeX reader otherwise leaves raw."""
    tex = strip_docx_irrelevant_latex(tex)
    tex = rewrite_paragraph_headings(tex)
    tex = rewrite_captions_for_docx(tex)
    tex = rewrite_appendix_headings(tex)
    tex = rewrite_bibliography_placeholder(tex)
    tex = re.sub(
        r"\\begin\{tablenotes\}(?:\[[^\]]*\])?\s*"
        r"(?:\\(?P<size>tiny|scriptsize|footnotesize|small|normalsize)\b)?",
        lambda match: (
            r"\par "
            + "TEX2DOCX_TABLE_NOTE_"
            + (match.group("size") or "footnotesize").upper()
            + " "
        ),
        tex,
    )
    tex = re.sub(r"\\addlinespace(?:\[[^\]]*\])?", "", tex)
    replacements = {
        r"\begin{threeparttable}": "",
        r"\end{threeparttable}": "",
        r"\end{tablenotes}": f" {TABLE_NOTE_END_MARKER} \\par\\normalsize",
        r"\smallskip": "",
    }
    for old, new in replacements.items():
        tex = tex.replace(old, new)
    tex = re.sub(r"\{\\(?:tiny|scriptsize|footnotesize|small|normalsize|large|Large|LARGE|huge|Huge)\s*(?=\\begin\{tabular\})", "", tex)
    tex = re.sub(r"(\\end\{tabular\})\s*\}", r"\1", tex)
    tex = re.sub(r"\\item\s+", "", tex)
    tex = re.sub(r"(?m)^[ \t]*\\(?:centering|smallskip|noindent|footnotesize|normalsize|par)[ \t]*$", "", tex)
    tex = re.sub(r"\\(?:centering|smallskip|noindent|footnotesize|normalsize)\b[ \t]*", "", tex)
    tex = re.sub(r"\\par\b[ \t]*", "\n\n", tex)
    return tex


def appendix_letter(index: int) -> str:
    result = ""
    while index > 0:
        index -= 1
        result = chr(ord("A") + (index % 26)) + result
        index //= 26
    return result or "A"


def build_label_map(tex: str) -> tuple[dict[str, str], list[str]]:
    """Map labels to display numbers and list every numbered-equation
    environment's number in document order (labels are optional in LaTeX;
    an unlabeled \\begin{equation} is still numbered)."""
    labels: dict[str, str] = {}
    equation_numbers: list[str] = []
    appendix = False
    section = 0
    subsection = 0
    table = 0
    figure = 0
    equation = 0
    current_env: tuple[str, str] | None = None
    pending_heading: str | None = None

    for match in TOKEN_RE.finditer(tex):
        token = match.group(0)
        if token == r"\appendix":
            appendix = True
            section = 0
            subsection = 0
            table = 0
            figure = 0
            equation = 0
            pending_heading = None
            continue

        if match.group("section"):
            if match.group("section_star"):
                pending_heading = None
                continue
            if match.group("section") == "section":
                section += 1
                subsection = 0
                if appendix:
                    table = 0
                    figure = 0
                    equation = 0
                pending_heading = appendix_letter(section) if appendix else str(section)
            else:
                subsection += 1
                section_part = appendix_letter(section) if appendix else str(section)
                pending_heading = f"{section_part}.{subsection}"
            continue

        env = match.group("env")
        if env == "table":
            table += 1
            prefix = appendix_letter(section) if appendix else ""
            current_env = ("table", f"{prefix + '.' if prefix else ''}{table}")
            continue
        if env == "figure":
            figure += 1
            prefix = appendix_letter(section) if appendix else ""
            current_env = ("figure", f"{prefix + '.' if prefix else ''}{figure}")
            continue
        if env == "equation":
            equation += 1
            prefix = appendix_letter(section) if appendix else ""
            number = f"{prefix + '.' if prefix else ''}{equation}"
            equation_numbers.append(number)
            current_env = ("equation", number)
            continue

        if match.group("endenv"):
            current_env = None
            continue

        label = match.group("label")
        if label:
            if current_env is not None:
                labels[label] = current_env[1]
            elif pending_heading is not None and label.startswith(("sec:", "sec-")):
                labels[label] = pending_heading
                pending_heading = None
            elif label.startswith(("eq:", "eq-")):
                # Labeled math outside an equation environment (e.g. align).
                equation += 1
                prefix = appendix_letter(section) if appendix else ""
                labels[label] = f"{prefix + '.' if prefix else ''}{equation}"
    return labels, equation_numbers


def resolve_crossrefs(tex: str, labels: dict[str, str]) -> str:
    def eq_replace(match: re.Match[str]) -> str:
        return f"({labels.get(match.group(1), match.group(1))})"

    def ref_replace(match: re.Match[str]) -> str:
        return labels.get(match.group(1), match.group(1))

    tex = re.sub(r"\\eqref\{([^}]+)\}", eq_replace, tex)
    tex = re.sub(r"~\\ref\{([^}]+)\}", lambda m: "\u00a0" + ref_replace(m), tex)
    tex = re.sub(r"\\ref\{([^}]+)\}", ref_replace, tex)
    return tex


def tag_display_equations(tex: str, equation_numbers: list[str]) -> str:
    """Append the LaTeX equation number to each numbered-equation body.
    Word gets the number as math text; equation* environments never match."""
    numbers = iter(equation_numbers)

    def replace(match: re.Match[str]) -> str:
        body = match.group("body")
        number = next(numbers, None)
        if number is None:
            return match.group(0)
        body = re.sub(r"\s*\\label\{[^}]+\}", "", body).rstrip()
        if re.search(r"\\text\{\([^()]*\)\}\s*$", body) is None:
            body = f"{body} \\qquad \\text{{({number})}}"
        return "\\begin{equation}\n" + body + "\n\\end{equation}"

    return re.sub(
        r"\\begin\{equation\}(?P<body>.*?)\\end\{equation\}",
        replace,
        tex,
        flags=re.DOTALL,
    )


def html_to_markdown_text(html_text: str) -> str:
    def citation_replace(match: re.Match[str]) -> str:
        return markdown_citation(match.group("keys"), textual=False)

    def math_replace(match: re.Match[str]) -> str:
        inner = html.unescape(match.group("math"))
        inner = re.sub(r"<sup>(.*?)</sup>", r"^\1", inner, flags=re.DOTALL)
        inner = re.sub(r"<sub>(.*?)</sub>", r"_\1", inner, flags=re.DOTALL)
        inner = re.sub(r"<[^>]+>", "", inner)
        return f"${' '.join(inner.split())}$"

    html_text = re.sub(
        r'<span class="citation" data-cites="(?P<keys>[^"]+)">.*?</span>',
        citation_replace,
        html_text,
        flags=re.DOTALL,
    )
    html_text = re.sub(
        r'<span class="math inline">(?P<math>.*?)</span>',
        math_replace,
        html_text,
        flags=re.DOTALL,
    )
    text = re.sub(r"<em>(.*?)</em>", r"*\1*", html_text, flags=re.DOTALL)
    text = re.sub(r"<strong>(.*?)</strong>", r"**\1**", text, flags=re.DOTALL)
    text = re.sub(r"<[^>]+>", "", text)
    return " ".join(html.unescape(text).split())


def normalize_markdown_for_docx(markdown: str, front_matter: dict[str, object] | None = None) -> str:
    """Convert Pandoc-emitted HTML figures into Markdown images."""
    def replace_figure(match: re.Match[str]) -> str:
        caption = html_to_markdown_text(match.group("caption"))
        return f'![{caption}]({match.group("src")}){{#{match.group("id")}}}'

    markdown = HTML_FIGURE_RE.sub(replace_figure, markdown)
    markdown = re.sub(r"\\@([A-Za-z0-9:_-]+)", r"@\1", markdown)
    markdown = re.sub(r"\\\[(@[^\]]+)\\\]", r"[\1]", markdown)
    markdown = re.sub(r"(?m)^[ \t]*\\maketitle[ \t]*\n?", "", markdown)
    markdown = re.sub(
        rf"(?m)^[ \t]*{re.escape(REFS_PLACEHOLDER)}[ \t]*$",
        "::: {#refs}\n:::",
        markdown,
    )
    if front_matter:
        header = front_matter_markdown(front_matter)
        if header:
            markdown = header + "\n\n" + markdown.lstrip()
    return markdown


def ensure_child(parent: ET.Element, tag: str) -> ET.Element:
    child = parent.find(f"w:{tag}", NS)
    if child is None:
        child = ET.SubElement(parent, qn(tag))
    return child


def set_attr(element: ET.Element, name: str, value: str) -> None:
    element.set(qn(name), value)


def remove_children(parent: ET.Element, tags: tuple[str, ...]) -> None:
    for tag in tags:
        child = parent.find(f"w:{tag}", NS)
        if child is not None:
            parent.remove(child)


def set_style_font(
    style: ET.Element,
    *,
    font: str,
    half_points: str,
    bold: bool = False,
    italic: bool = False,
) -> None:
    rpr = ensure_child(style, "rPr")
    remove_children(rpr, ("i", "iCs"))
    if not bold:
        remove_children(rpr, ("b", "bCs"))
    fonts = ensure_child(rpr, "rFonts")
    for attr in ("ascii", "hAnsi", "cs"):
        set_attr(fonts, attr, font)
    set_attr(ensure_child(rpr, "sz"), "val", half_points)
    set_attr(ensure_child(rpr, "szCs"), "val", half_points)
    color = ensure_child(rpr, "color")
    set_attr(color, "val", "000000")
    if bold and rpr.find("w:b", NS) is None:
        ET.SubElement(rpr, qn("b"))
    if italic and rpr.find("w:i", NS) is None:
        ET.SubElement(rpr, qn("i"))


def set_paragraph_defaults(
    ppr: ET.Element,
    *,
    line_twips: int | None = None,
    after: str = "0",
    justify: str | None = None,
    first_line_twips: int | None = None,
    left_twips: int | None = None,
    hanging_twips: int | None = None,
) -> None:
    spacing = ensure_child(ppr, "spacing")
    if line_twips is not None:
        set_attr(spacing, "line", str(line_twips))
        set_attr(spacing, "lineRule", "auto")
    set_attr(spacing, "after", after)
    if justify is not None:
        set_attr(ensure_child(ppr, "jc"), "val", justify)
    if first_line_twips is not None or left_twips is not None or hanging_twips is not None:
        ind = ensure_child(ppr, "ind")
        if first_line_twips is not None:
            set_attr(ind, "firstLine", str(first_line_twips))
        if left_twips is not None:
            set_attr(ind, "left", str(left_twips))
        if hanging_twips is not None:
            set_attr(ind, "hanging", str(hanging_twips))


def patch_styles(styles_xml: bytes, *, font: str, font_size_pt: int, line_twips: int) -> bytes:
    root = ET.fromstring(styles_xml)
    half_points = str(font_size_pt * 2)

    doc_defaults = ensure_child(root, "docDefaults")
    rpr_default = ensure_child(doc_defaults, "rPrDefault")
    rpr = ensure_child(rpr_default, "rPr")
    fonts = ensure_child(rpr, "rFonts")
    for attr in ("ascii", "hAnsi", "cs"):
        set_attr(fonts, attr, font)
    set_attr(ensure_child(rpr, "sz"), "val", half_points)
    set_attr(ensure_child(rpr, "szCs"), "val", half_points)

    ppr_default = ensure_child(doc_defaults, "pPrDefault")
    ppr = ensure_child(ppr_default, "pPr")
    set_paragraph_defaults(ppr, line_twips=line_twips, after="0", justify="both")

    for style in root.findall("w:style", NS):
        style_id = style.get(qn("styleId"))
        if style_id in {"Normal", "BodyText", "FirstParagraph"}:
            set_style_font(style, font=font, half_points=half_points)
            style_ppr = ensure_child(style, "pPr")
            first_line = 0 if style_id == "FirstParagraph" else 360
            set_paragraph_defaults(
                style_ppr,
                line_twips=line_twips,
                after="0",
                justify="both",
                first_line_twips=first_line,
            )
            continue

        heading_sizes = {
            "Heading1": "28",
            "Heading2": "26",
            "Heading3": "24",
            "Heading4": "24",
        }
        if style_id in heading_sizes:
            set_style_font(style, font=font, half_points=heading_sizes[style_id], bold=True)
            style_ppr = ensure_child(style, "pPr")
            set_paragraph_defaults(style_ppr, after="120", justify="left", first_line_twips=0)
            continue

        if style_id in {"Caption", "TableCaption", "ImageCaption"}:
            set_style_font(style, font=font, half_points="20", bold=False, italic=False)
            style_ppr = ensure_child(style, "pPr")
            set_paragraph_defaults(style_ppr, after="120", justify="both", first_line_twips=0)
            continue

        if style_id == "Bibliography":
            set_style_font(style, font=font, half_points=half_points)
            style_ppr = ensure_child(style, "pPr")
            set_paragraph_defaults(
                style_ppr,
                line_twips=line_twips,
                after="0",
                justify="both",
                left_twips=720,
                hanging_twips=720,
            )
            continue

        if style_id == "Title":
            set_style_font(style, font=font, half_points="28", bold=True)
            style_ppr = ensure_child(style, "pPr")
            set_paragraph_defaults(style_ppr, after="120", justify="center", first_line_twips=0)
            continue

        if style_id == "Author":
            set_style_font(style, font=font, half_points="24")
            style_ppr = ensure_child(style, "pPr")
            set_paragraph_defaults(style_ppr, after="60", justify="center", first_line_twips=0)
            continue

        if style_id == "Abstract":
            set_style_font(style, font=font, half_points=half_points)
            style_ppr = ensure_child(style, "pPr")
            set_paragraph_defaults(
                style_ppr,
                line_twips=line_twips,
                after="120",
                justify="both",
                first_line_twips=0,
            )
            continue

    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def patch_document(
    document_xml: bytes,
    *,
    margin_twips: int,
    font_size_pt: int = 12,
    table_font_size_pt: int = 10,
) -> bytes:
    root = ET.fromstring(document_xml)
    body = root.find("w:body", NS)
    if body is None:
        return document_xml
    sect_pr = body.find("w:sectPr", NS)
    if sect_pr is None:
        sect_pr = ET.SubElement(body, qn("sectPr"))
    page_margin = sect_pr.find("w:pgMar", NS)
    if page_margin is None:
        page_margin = ET.SubElement(sect_pr, qn("pgMar"))
    for side in ("top", "right", "bottom", "left"):
        set_attr(page_margin, side, str(margin_twips))
    patch_tables(root, font_size_pt=table_font_size_pt)
    patch_table_notes(root, body_font_size_pt=font_size_pt)
    patch_pandoc_underbraces(root)
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def border_element(name: str, value: str = "single", size: str = "8") -> ET.Element:
    border = ET.Element(qn(name))
    set_attr(border, "val", value)
    set_attr(border, "sz", size)
    set_attr(border, "space", "0")
    set_attr(border, "color", "000000")
    return border


def patch_pandoc_underbraces(root: ET.Element) -> int:
    """Turn Pandoc's literal underbrace limit into Word's native groupChr."""
    replaced = 0
    for outer in root.findall(".//m:limLow", NS):
        outer_base = outer.find("m:e", NS)
        if outer_base is None or len(outer_base) != 1:
            continue
        inner = outer_base[0]
        if inner.tag != mqn("limLow"):
            continue
        inner_children = list(inner)
        if [child.tag for child in inner_children] != [mqn("e"), mqn("lim")]:
            continue
        operand, limit = inner_children
        if len(limit) != 1 or limit[0].tag != mqn("r"):
            continue
        limit_run = limit[0]
        if any(child.tag not in {mqn("rPr"), mqn("t")} for child in limit_run):
            continue
        limit_text = limit_run.findall("m:t", NS)
        if len(limit_text) != 1 or (limit_text[0].text or "").strip() != "⏟":
            continue

        group = ET.Element(mqn("groupChr"))
        ET.SubElement(group, mqn("groupChrPr"))
        inner.remove(operand)
        group.append(operand)
        outer_base.remove(inner)
        outer_base.append(group)
        replaced += 1
    return replaced


def patch_tables(root: ET.Element, *, font_size_pt: int = 10) -> None:
    """Give Pandoc tables a restrained booktabs-like Word treatment."""
    half_points = str(font_size_pt * 2)
    for table in root.findall(".//w:tbl", NS):
        tbl_pr = table.find("w:tblPr", NS)
        if tbl_pr is None:
            tbl_pr = ET.Element(qn("tblPr"))
            table.insert(0, tbl_pr)

        jc = tbl_pr.find("w:jc", NS)
        if jc is None:
            jc = ET.SubElement(tbl_pr, qn("jc"))
        set_attr(jc, "val", "center")

        width = tbl_pr.find("w:tblW", NS)
        if width is None:
            width = ET.SubElement(tbl_pr, qn("tblW"))
        set_attr(width, "w", "5000")
        set_attr(width, "type", "pct")

        borders = tbl_pr.find("w:tblBorders", NS)
        if borders is not None:
            tbl_pr.remove(borders)
        borders = ET.SubElement(tbl_pr, qn("tblBorders"))
        borders.extend(
            [
                border_element("top", size="12"),
                border_element("left", value="nil"),
                border_element("bottom", size="12"),
                border_element("right", value="nil"),
                border_element("insideH", value="nil"),
                border_element("insideV", value="nil"),
            ]
        )

        rows = table.findall("w:tr", NS)
        if rows:
            first_row_pr = rows[0].find("w:trPr", NS)
            if first_row_pr is None:
                first_row_pr = ET.Element(qn("trPr"))
                rows[0].insert(0, first_row_pr)
            cant_split = first_row_pr.find("w:cantSplit", NS)
            if cant_split is None:
                ET.SubElement(first_row_pr, qn("cantSplit"))
            for cell in rows[0].findall("w:tc", NS):
                cell_pr = ensure_child(cell, "tcPr")
                cell_borders = cell_pr.find("w:tcBorders", NS)
                if cell_borders is None:
                    cell_borders = ET.SubElement(cell_pr, qn("tcBorders"))
                bottom = cell_borders.find("w:bottom", NS)
                if bottom is not None:
                    cell_borders.remove(bottom)
                cell_borders.append(border_element("bottom", size="8"))

        for paragraph in table.findall(".//w:p", NS):
            ppr = ensure_child(paragraph, "pPr")
            set_attr(ensure_child(ppr, "ind"), "firstLine", "0")
            spacing = ensure_child(ppr, "spacing")
            set_attr(spacing, "line", "240")
            set_attr(spacing, "lineRule", "auto")
            set_attr(spacing, "after", "0")
            for run in paragraph.findall("w:r", NS):
                rpr = ensure_child(run, "rPr")
                set_attr(ensure_child(rpr, "sz"), "val", half_points)
                set_attr(ensure_child(rpr, "szCs"), "val", half_points)


def remove_paragraph_marker(paragraph: ET.Element, marker: str) -> bool:
    """Remove a marker even when Word has split it across text runs."""
    nodes = paragraph.findall(".//w:t", NS)
    full_text = "".join(node.text or "" for node in nodes)
    marker_start = full_text.find(marker)
    if marker_start < 0:
        return False
    marker_end = marker_start + len(marker)
    if marker_start > 0 and full_text[marker_start - 1] == " ":
        marker_start -= 1
    if marker_end < len(full_text) and full_text[marker_end] == " ":
        marker_end += 1
    offset = 0
    for node in nodes:
        node_text = node.text or ""
        node_end = offset + len(node_text)
        overlap_start = max(marker_start, offset)
        overlap_end = min(marker_end, node_end)
        if overlap_start < overlap_end:
            local_start = overlap_start - offset
            local_end = overlap_end - offset
            node.text = node_text[:local_start] + node_text[local_end:]
        offset = node_end
    return True


def patch_table_notes(root: ET.Element, *, body_font_size_pt: int) -> None:
    """Remove table-note sentinels and preserve their LaTeX relative sizes."""
    point_sizes = {
        "TINY": max(1, body_font_size_pt - 5),
        "SCRIPTSIZE": max(1, body_font_size_pt - 4),
        "FOOTNOTESIZE": max(1, body_font_size_pt - 2),
        "SMALL": max(1, body_font_size_pt - 1),
        "NORMALSIZE": body_font_size_pt,
    }
    active_size: str | None = None
    for paragraph in root.findall(".//w:p", NS):
        text = "".join(node.text or "" for node in paragraph.findall(".//w:t", NS))
        marker_match = TABLE_NOTE_MARKER_RE.search(text)
        if marker_match is not None:
            active_size = marker_match.group("size")
            remove_paragraph_marker(paragraph, marker_match.group(0))
        has_end_marker = TABLE_NOTE_END_MARKER in text
        if has_end_marker:
            remove_paragraph_marker(paragraph, TABLE_NOTE_END_MARKER)
        if active_size is None:
            continue
        ppr = ensure_child(paragraph, "pPr")
        set_attr(ensure_child(ppr, "ind"), "firstLine", "0")
        spacing = ensure_child(ppr, "spacing")
        set_attr(spacing, "line", "240")
        set_attr(spacing, "lineRule", "auto")
        set_attr(spacing, "after", "0")
        half_points = str(point_sizes[active_size] * 2)
        for run in paragraph.findall(".//w:r", NS):
            rpr = ensure_child(run, "rPr")
            set_attr(ensure_child(rpr, "sz"), "val", half_points)
            set_attr(ensure_child(rpr, "szCs"), "val", half_points)
        if has_end_marker:
            active_size = None


def patch_docx_layout(
    docx_path: Path,
    *,
    font: str = "Times New Roman",
    font_size_pt: int = 12,
    margin_inches: float = 1.0,
    line_spacing: float = 1.5,
    table_font_size_pt: int = 10,
) -> None:
    """Patch Normal-style typography and page margins in a DOCX archive."""
    margin_twips = int(round(margin_inches * 1440))
    line_twips = int(round(line_spacing * 240))

    patched = docx_path.with_name(f"_{docx_path.stem}.patched{docx_path.suffix}")
    with zipfile.ZipFile(docx_path, "r") as zin, zipfile.ZipFile(patched, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "word/styles.xml":
                data = patch_styles(data, font=font, font_size_pt=font_size_pt, line_twips=line_twips)
            elif item.filename == "word/document.xml":
                data = patch_document(
                    data,
                    margin_twips=margin_twips,
                    font_size_pt=font_size_pt,
                    table_font_size_pt=table_font_size_pt,
                )
            zout.writestr(item, data)
    shutil.move(str(patched), docx_path)


def count_source_items(flattened_tex: str) -> dict[str, int]:
    return {
        "tables": len(TABLE_RE.findall(flattened_tex)),
        "figures": len(FIGURE_RE.findall(flattened_tex)),
        "footnotes": len(FOOTNOTE_RE.findall(flattened_tex)),
    }


def count_docx_items(docx_path: Path) -> dict[str, int]:
    with zipfile.ZipFile(docx_path, "r") as zfile:
        document = ET.fromstring(zfile.read("word/document.xml"))
        tables = len(document.findall(".//w:tbl", NS))
        figures = sum(name.startswith("word/media/") for name in zfile.namelist())
        footnotes = 0
        unresolved = len(UNRESOLVED_CITATION_RE.findall("".join(document.itertext())))
        if "word/footnotes.xml" in zfile.namelist():
            footnote_doc = ET.fromstring(zfile.read("word/footnotes.xml"))
            for footnote in footnote_doc.findall("w:footnote", NS):
                if footnote.get(qn("type")) is None:
                    footnotes += 1
                unresolved += len(UNRESOLVED_CITATION_RE.findall("".join(footnote.itertext())))
        return {
            "tables": tables,
            "figures": figures,
            "footnotes": footnotes,
            "unresolved_citations": unresolved,
        }


def validate_docx(source_counts: dict[str, int], docx_counts: dict[str, int]) -> None:
    print(
        "[tex_to_docx] validation "
        f"source={source_counts} docx={docx_counts}"
    )
    problems = {
        key: source_counts[key] - docx_counts[key]
        for key in source_counts
        if docx_counts[key] < source_counts[key]
    }
    details = [f"{key}: missing {value}" for key, value in problems.items()]
    unresolved = docx_counts.get("unresolved_citations", 0)
    if unresolved:
        details.append(
            f"unresolved citations: {unresolved} raw [@key] markers left in the DOCX "
            "(no bibliography found? pass --bibliography)"
        )
    if details:
        raise SystemExit(f"DOCX validation failed ({', '.join(details)}).")


def pandoc_command(
    tex_path: Path,
    output_path: Path,
    reference_docx: Path,
    bibliographies: list[Path],
    resource_paths: list[Path],
    *,
    standalone: bool,
) -> list[str]:
    command = [
        "pandoc",
        tex_path.name,
        "--from",
        "latex+raw_tex",
        "--to",
        "docx",
        "--output",
        str(output_path.resolve()),
        "--reference-doc",
        str(reference_docx.resolve()),
    ]
    if standalone:
        command.append("--standalone")
    command.append("--number-sections")
    if bibliographies:
        command.append("--citeproc")
        for bibliography in bibliographies:
            command.extend(["--bibliography", str(bibliography.resolve())])
    for resource_path in resource_paths:
        command.extend(["--resource-path", str(resource_path.resolve())])
    return command


def pandoc_latex_to_markdown_command(
    tex_path: Path,
    markdown_path: Path,
    resource_paths: list[Path],
) -> list[str]:
    command = [
        "pandoc",
        tex_path.name,
        "--from",
        "latex+raw_tex",
        "--to",
        "markdown+pipe_tables+grid_tables+fenced_divs+footnotes+tex_math_dollars",
        "--wrap",
        "none",
        "--output",
        str(markdown_path.resolve()),
    ]
    for resource_path in resource_paths:
        command.extend(["--resource-path", str(resource_path.resolve())])
    return command


def pandoc_markdown_to_docx_command(
    markdown_path: Path,
    output_path: Path,
    reference_docx: Path,
    bibliographies: list[Path],
    resource_paths: list[Path],
    *,
    standalone: bool,
) -> list[str]:
    command = [
        "pandoc",
        str(markdown_path.resolve()),
        "--from",
        "markdown+pipe_tables+grid_tables+fenced_divs+footnotes+tex_math_dollars",
        "--to",
        "docx",
        "--output",
        str(output_path.resolve()),
        "--reference-doc",
        str(reference_docx.resolve()),
    ]
    if standalone:
        command.append("--standalone")
    command.append("--number-sections")
    if bibliographies:
        command.append("--citeproc")
        for bibliography in bibliographies:
            command.extend(["--bibliography", str(bibliography.resolve())])
    for resource_path in resource_paths:
        command.extend(["--resource-path", str(resource_path.resolve())])
    return command


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Convert a LaTeX paper to a styled, editable DOCX with Pandoc."
    )
    parser.add_argument("tex", help="Path to the root .tex file.")
    parser.add_argument("-o", "--output", help="Output .docx path. Defaults beside the .tex file.")
    parser.add_argument(
        "--bibliography",
        help="Bibliography .bib path. Defaults to the file declared by \\bibliography{...} in the source.",
    )
    parser.add_argument(
        "--resource-path",
        action="append",
        default=[],
        help="Extra path for figures/resources. Can be repeated.",
    )
    parser.add_argument(
        "--reference-doc",
        help="Reference DOCX. Defaults to reference.docx beside the .tex file, created if missing.",
    )
    parser.add_argument("--font", default="Times New Roman", help="Word body font.")
    parser.add_argument("--font-size", type=int, default=12, help="Word body font size in points.")
    parser.add_argument(
        "--table-font-size",
        type=int,
        default=10,
        help="Word table-body font size in points.",
    )
    parser.add_argument("--margin", type=float, default=1.0, help="Page margin in inches.")
    parser.add_argument("--line-spacing", type=float, default=1.5, help="Body line spacing.")
    parser.add_argument("--rebuild-reference", action="store_true", help="Recreate the reference DOCX.")
    parser.add_argument("--no-standalone", action="store_true", help="Do not pass --standalone to Pandoc.")
    parser.add_argument("--keep-intermediate", action="store_true", help="Keep the flattened LaTeX file.")
    parser.add_argument("--no-validate", action="store_true", help="Skip source-vs-DOCX count validation.")
    parser.add_argument(
        "--direct",
        action="store_true",
        help="Use Pandoc's direct LaTeX-to-DOCX path instead of the safer LaTeX-to-Markdown-to-DOCX path.",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    require_tool("pandoc")

    cwd = Path.cwd()
    tex_path = (cwd / args.tex).resolve()
    if not tex_path.exists():
        raise SystemExit(f"Input .tex file not found: {tex_path}")

    repo_root = find_repo_root(cwd)
    output_path = Path(args.output).resolve() if args.output else tex_path.with_suffix(".docx")
    reference_docx = (
        Path(args.reference_doc).resolve() if args.reference_doc else tex_path.with_name("reference.docx")
    )

    resource_paths = [tex_path.parent, repo_root / "Figures"]
    resource_paths.extend(Path(path).resolve() for path in args.resource_path)

    if args.rebuild_reference or not reference_docx.exists():
        print(f"[tex_to_docx] creating reference DOCX: {reference_docx}")
        build_reference_docx(reference_docx, font=args.font, font_size_pt=args.font_size)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    flattened_path = tex_path.with_name(f"_{tex_path.stem}_flattened.tex")
    flattened_tex = flatten_tex(tex_path)

    if args.bibliography:
        explicit = Path(args.bibliography).resolve()
        if not explicit.exists():
            raise SystemExit(f"Bibliography not found: {explicit}")
        bibliographies = [explicit]
    else:
        bibliographies = find_bibliographies(flattened_tex, tex_path.parent)
    if bibliographies:
        print("[tex_to_docx] bibliography: " + ", ".join(str(p) for p in bibliographies))
    elif ANY_CITE_RE.search(flattened_tex):
        print(
            "[tex_to_docx] warning: the source contains \\cite commands but no "
            "bibliography was found; citations will stay unresolved."
        )

    flattened_tex = rewrite_figure_extensions(flattened_tex, tex_path.parent)
    front_matter, flattened_tex = extract_front_matter(flattened_tex)
    labels, equation_numbers = build_label_map(flattened_tex)
    flattened_tex = tag_display_equations(flattened_tex, equation_numbers)
    flattened_tex = resolve_crossrefs(flattened_tex, labels)
    flattened_tex = normalize_latex_for_pandoc(flattened_tex)
    source_counts = count_source_items(flattened_tex)
    flattened_path.write_text(flattened_tex, encoding="utf-8")
    markdown_path = tex_path.with_name(f"_{tex_path.stem}_flattened.md")
    citeproc_temp_dir = None
    try:
        citeproc_bibliographies = bibliographies
        if bibliographies:
            citeproc_temp_dir = tempfile.TemporaryDirectory(
                prefix=f"_{tex_path.stem}_citeproc_",
            )
            citeproc_bibliographies = prepare_citeproc_bibliographies(
                bibliographies,
                Path(citeproc_temp_dir.name),
            )
        if args.direct:
            command = pandoc_command(
                flattened_path,
                output_path,
                reference_docx,
                citeproc_bibliographies,
                resource_paths,
                standalone=not args.no_standalone,
            )
            run(command, cwd=tex_path.parent)
        else:
            run(
                pandoc_latex_to_markdown_command(flattened_path, markdown_path, resource_paths),
                cwd=tex_path.parent,
            )
            markdown_path.write_text(
                normalize_markdown_for_docx(
                    markdown_path.read_text(encoding="utf-8"),
                    front_matter=front_matter,
                ),
                encoding="utf-8",
            )
            run(
                pandoc_markdown_to_docx_command(
                    markdown_path,
                    output_path,
                    reference_docx,
                    citeproc_bibliographies,
                    resource_paths,
                    standalone=not args.no_standalone,
                ),
                cwd=tex_path.parent,
            )
        patch_docx_layout(
            output_path,
            font=args.font,
            font_size_pt=args.font_size,
            margin_inches=args.margin,
            line_spacing=args.line_spacing,
            table_font_size_pt=args.table_font_size,
        )
        if not args.no_validate:
            validate_docx(source_counts, count_docx_items(output_path))
    finally:
        if not args.keep_intermediate:
            flattened_path.unlink(missing_ok=True)
            markdown_path.unlink(missing_ok=True)
        if citeproc_temp_dir is not None:
            citeproc_temp_dir.cleanup()
    print(f"[tex_to_docx] wrote {output_path}")


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        sys.exit(130)
