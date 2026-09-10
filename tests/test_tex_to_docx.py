import json
import shutil
import subprocess
import tempfile
import unittest
from pathlib import Path
from xml.etree import ElementTree as ET

from tex_to_docx import (
    NS,
    M_NS,
    TABLE_NOTE_END_MARKER,
    W_NS,
    build_label_map,
    csl_date_is_empty,
    normalize_latex_for_pandoc,
    patch_table_notes,
    patch_tables,
    patch_pandoc_underbraces,
    prepare_citeproc_bibliographies,
    qn,
    strip_empty_issued_dates,
)


class LatexNormalizationTests(unittest.TestCase):
    def test_appendix_caption_numbers_match_label_map(self) -> None:
        source = r"""
\begin{figure}\caption{Body figure}\label{fig:body}\end{figure}
\begin{table}\caption{Body table}\label{tab:body}\end{table}
\appendix
\section*{Appendices}
\section{First appendix}
\begin{figure}\caption{First appendix figure}\label{fig:a}\end{figure}
\begin{table}\caption{First appendix table}\label{tab:a}\end{table}
\section{Second appendix}
\begin{figure}\caption{Second appendix figure}\label{fig:b}\end{figure}
"""
        labels, _ = build_label_map(source)
        normalized = normalize_latex_for_pandoc(source)

        self.assertEqual(labels["fig:body"], "1")
        self.assertEqual(labels["tab:body"], "1")
        self.assertEqual(labels["fig:a"], "A.1")
        self.assertEqual(labels["tab:a"], "A.1")
        self.assertEqual(labels["fig:b"], "B.1")
        for caption in (
            r"\textbf{Figure 1.}",
            r"\textbf{Table 1.}",
            r"\textbf{Figure A.1.}",
            r"\textbf{Table A.1.}",
            r"\textbf{Figure B.1.}",
        ):
            self.assertIn(caption, normalized)
        self.assertIn(r"\section*{A. First appendix}", normalized)
        self.assertIn(r"\section*{B. Second appendix}", normalized)

    def test_table_artifacts_are_removed_but_panel_row_survives(self) -> None:
        source = r"""
\addlinespace[4pt]\multicolumn{4}{l}{\textit{Panel B}} \\
\begin{tablenotes}[flushleft]\footnotesize
\item Note text.
\end{tablenotes}
"""
        normalized = normalize_latex_for_pandoc(source)

        self.assertNotIn("flushleft", normalized)
        self.assertNotIn(r"\addlinespace", normalized)
        self.assertIn(r"\multicolumn{4}{l}{\textit{Panel B}}", normalized)
        self.assertIn("TEX2DOCX_TABLE_NOTE_FOOTNOTESIZE", normalized)
        self.assertIn(TABLE_NOTE_END_MARKER, normalized)


class CslDateTests(unittest.TestCase):
    def test_only_structurally_empty_dates_are_empty(self) -> None:
        for value in ({}, {"date-parts": []}, {"date-parts": [[]]}):
            with self.subTest(value=value):
                self.assertTrue(csl_date_is_empty(value))
        for value in (
            {"date-parts": [[2024]]},
            {"raw": "forthcoming"},
            None,
            "n.d.",
        ):
            with self.subTest(value=value):
                self.assertFalse(csl_date_is_empty(value))

    def test_strip_empty_issued_dates_preserves_valid_dates(self) -> None:
        entries = [
            {"id": "a", "issued": {"date-parts": []}},
            {"id": "b", "issued": {"date-parts": [[2024]]}},
            {"id": "c"},
        ]
        self.assertEqual(strip_empty_issued_dates(entries), 1)
        self.assertNotIn("issued", entries[0])
        self.assertEqual(entries[1]["issued"], {"date-parts": [[2024]]})

    @unittest.skipUnless(shutil.which("pandoc"), "Pandoc is required")
    def test_prepared_bibliography_disambiguates_undated_works(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            bibliography = root / "references.bib"
            bibliography.write_text(
                """
@misc{a,
  author = {{Example Agency}},
  title = {Alpha},
  publisher = {College of Arts and Sciences and Example Consortium},
  year = {n.d.}
}
@misc{b,
  author = {{Example Agency}},
  title = {Beta},
  year = {n.d.}
}
""",
                encoding="utf-8",
            )
            prepared = prepare_citeproc_bibliographies([bibliography], root)
            entries = json.loads(prepared[0].read_text(encoding="utf-8"))
            self.assertEqual(
                entries[0]["publisher"],
                "College of Arts and Sciences and Example Consortium",
            )
            markdown = root / "input.md"
            output = root / "output.txt"
            markdown.write_text("Citations [@a; @b].", encoding="utf-8")
            subprocess.run(
                [
                    "pandoc",
                    str(markdown),
                    "--to",
                    "plain",
                    "--citeproc",
                    "--bibliography",
                    str(prepared[0]),
                    "--output",
                    str(output),
                ],
                check=True,
                cwd=root,
            )
            rendered = output.read_text(encoding="utf-8")
            self.assertIn("n.d.a", rendered)
            self.assertIn("n.d.b", rendered)


class TableLayoutTests(unittest.TestCase):
    def make_document(self) -> ET.Element:
        return ET.fromstring(
            f"""
<w:document xmlns:w="{W_NS}">
  <w:body>
    <w:tbl>
      <w:tblPr />
      <w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/></w:tblGrid>
      <w:tr>
        <w:tc><w:tcPr/><w:p><w:r><w:t>Header 1</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr/><w:p><w:r><w:t>Header 2</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:pPr><w:ind w:firstLine="360"/></w:pPr><w:r><w:t>Body</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:p><w:r><w:t>TEX2DOCX_TABLE_</w:t></w:r><w:r><w:t>NOTE_FOOTNOTESIZE First note paragraph.</w:t></w:r></w:p>
    <w:p><w:r><w:t>Second note paragraph. TEX2DOCX_TABLE_</w:t></w:r><w:r><w:t>NOTE_END</w:t></w:r></w:p>
    <w:p><w:r><w:t>Ordinary paragraph.</w:t></w:r></w:p>
  </w:body>
</w:document>
"""
        )

    def test_patch_tables_uses_booktabs_borders_and_zero_indents(self) -> None:
        root = self.make_document()
        grid_before = ET.tostring(root.find(".//w:tblGrid", NS))
        span_before = ET.tostring(root.find(".//w:gridSpan", NS))

        patch_tables(root, font_size_pt=11)

        inside_h = root.find(".//w:tblBorders/w:insideH", NS)
        self.assertEqual(inside_h.get(qn("val")), "nil")
        self.assertEqual(root.find(".//w:tblBorders/w:top", NS).get(qn("val")), "single")
        self.assertEqual(root.find(".//w:tblBorders/w:bottom", NS).get(qn("val")), "single")
        for paragraph in root.findall(".//w:tbl//w:p", NS):
            self.assertEqual(paragraph.find("w:pPr/w:ind", NS).get(qn("firstLine")), "0")
        for size in root.findall(".//w:tbl//w:rPr/w:sz", NS):
            self.assertEqual(size.get(qn("val")), "22")
        self.assertEqual(ET.tostring(root.find(".//w:tblGrid", NS)), grid_before)
        self.assertEqual(ET.tostring(root.find(".//w:gridSpan", NS)), span_before)

    def test_patch_table_notes_removes_marker_and_sizes_only_note(self) -> None:
        root = self.make_document()
        patch_table_notes(root, body_font_size_pt=12)
        paragraphs = root.findall(".//w:body/w:p", NS)

        note_texts = [
            "".join(node.text or "" for node in paragraph.findall(".//w:t", NS))
            for paragraph in paragraphs[:2]
        ]
        self.assertEqual(note_texts, ["First note paragraph.", "Second note paragraph."])
        for paragraph in paragraphs[:2]:
            for size in paragraph.findall(".//w:rPr/w:sz", NS):
                self.assertEqual(size.get(qn("val")), "20")
        self.assertIsNone(paragraphs[2].find(".//w:rPr/w:sz", NS))


class MathLayoutTests(unittest.TestCase):
    def test_nested_pandoc_underbrace_becomes_native_group_character(self) -> None:
        root = ET.fromstring(
            f"""
<w:document xmlns:w="{W_NS}" xmlns:m="{M_NS}">
  <w:body><w:p><m:oMath>
    <m:limLow>
      <m:e><m:limLow>
        <m:e><m:r><m:t>x</m:t></m:r></m:e>
        <m:lim><m:r><m:rPr/><m:t>⏟</m:t></m:r></m:lim>
      </m:limLow></m:e>
      <m:lim><m:r><m:t>label</m:t></m:r></m:lim>
    </m:limLow>
    <m:r><m:t>(17)</m:t></m:r>
  </m:oMath></w:p></w:body>
</w:document>
"""
        )

        self.assertEqual(patch_pandoc_underbraces(root), 1)
        self.assertEqual(len(root.findall(".//m:groupChr", NS)), 1)
        self.assertEqual(len(root.findall(".//m:t[.='⏟']", NS)), 0)
        texts = [node.text for node in root.findall(".//m:t", NS)]
        self.assertIn("x", texts)
        self.assertIn("label", texts)
        self.assertEqual(texts.count("(17)"), 1)

    def test_near_miss_limit_is_unchanged(self) -> None:
        root = ET.fromstring(
            f"""
<w:document xmlns:w="{W_NS}" xmlns:m="{M_NS}">
  <w:body><w:p><m:oMath>
    <m:limLow>
      <m:e><m:r><m:t>x</m:t></m:r></m:e>
      <m:lim><m:r><m:t>⏟ extra</m:t></m:r></m:lim>
    </m:limLow>
    <m:r><m:t>(A.1)</m:t></m:r>
  </m:oMath></w:p></w:body>
</w:document>
"""
        )
        before = ET.tostring(root)

        self.assertEqual(patch_pandoc_underbraces(root), 0)
        self.assertEqual(ET.tostring(root), before)
        self.assertEqual(
            [node.text for node in root.findall(".//m:t", NS)].count("(A.1)"),
            1,
        )


if __name__ == "__main__":
    unittest.main()
