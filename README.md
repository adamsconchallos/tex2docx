# tex2docx

Convert an article-style LaTeX paper into an editable, well-formatted Word
document. Point it at your root `.tex` file and it writes a `.docx` next to it.

```
tex2docx paper.tex
# -> paper.docx in the same folder
```

Under the hood it flattens the LaTeX sources, normalizes constructs that
Pandoc handles poorly, runs Pandoc (LaTeX → Markdown → DOCX), and then patches
the resulting DOCX (fonts, margins, line spacing, booktabs-style tables) so it
reads like a rendered LaTeX article. It finishes with a validation pass that
compares table, figure, and footnote counts against the source and fails if
citations were left unresolved.

## Requirements

- Python 3.10+
- [Pandoc](https://pandoc.org/installing.html) on your PATH (tested with 3.x)

## Install

With [pipx](https://pipx.pypa.io/) (recommended, isolates the tool):

```
pipx install git+https://github.com/adamsconchallos/tex2docx
```

Or with pip:

```
pip install git+https://github.com/adamsconchallos/tex2docx
```

Both give you a `tex2docx` command in the terminal.

## Usage

```
tex2docx path/to/main.tex
```

The Word file lands next to the `.tex` (`main.docx`). Useful options:

| Option | Effect |
|---|---|
| `-o out.docx` | Write the output somewhere else. |
| `--bibliography refs.bib` | Override the auto-detected `.bib` file. |
| `--resource-path DIR` | Extra folder to search for figures (repeatable). |
| `--font NAME` | Body font (default Times New Roman). |
| `--font-size N` | Body font size in points (default 12). |
| `--table-font-size N` | Table-body font size in points (default 10). |
| `--margin N` | Page margin in inches (default 1.0). |
| `--line-spacing N` | Body line spacing (default 1.5). |
| `--no-validate` | Skip the source-vs-DOCX validation. |
| `--keep-intermediate` | Keep the flattened `.tex`/`.md` for debugging. |

Run `tex2docx --help` for the full list.

## What it understands

The converter targets article-style papers (`\documentclass{article}` and
friends) and knows how to handle:

- **Multi-file documents** — `\input` and `\include` are flattened recursively.
- **Citations** — natbib commands (`\citep`, `\citet`, ...) are resolved with
  Pandoc's citeproc. The `.bib` file is auto-detected from
  `\bibliography{...}` in your sources, relative to the root `.tex`. Multiple
  undated works by the same author receive citeproc's `n.d.a`, `n.d.b`, ...
  suffixes.
- **Tables** — booktabs, threeparttable, and longtable, restyled in Word with
  a restrained booktabs look (top/bottom rules, header rule, no interior or
  vertical lines). Table notes preserve `\small` and `\footnotesize` sizing.
- **Appendices** — `\appendix` switches section numbering to letters
  (A, B, ...) and prefixes table/figure/equation numbers accordingly
  (Table A.1, Figure B.2), matching standard LaTeX behavior.
- **Figures** — `\includegraphics`, including PDF figures: Word cannot display
  embedded PDFs, so the tool substitutes a same-named `.png` when one exists
  next to the `.pdf` (and warns when it does not).
- **Math** — inline and display math become native Word equations; numbered
  equations keep their numbers, and `\eqref`/`\ref` cross-references are
  resolved to plain numbers.
- **Front matter** — `\title`, `\author`, and the `abstract` environment are
  rendered as styled title/author/abstract blocks.

Documents that lack these constructs still convert; every rewrite is a no-op
when its construct is absent.

## Fidelity checks

After writing the DOCX the tool counts tables, figures, and footnotes in both
the source and the output and aborts with a nonzero exit code if anything went
missing, or if raw `[@key]` citation markers survived (usually a sign the
`.bib` file was not found). You always find out when a conversion is not
faithful, instead of discovering it inside Word.

## Notes

- A `reference.docx` (Pandoc style template) is created next to your `.tex`
  the first time you convert it. Delete it or pass `--rebuild-reference` to
  regenerate after changing font options; pass `--reference-doc` to use your
  own.
- Equations convert to editable Word equations (OMML), not images, so minor
  spacing differences from the PDF are expected.
