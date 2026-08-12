from __future__ import annotations

import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile

from lxml import etree

from docx2md import NS, W, convert_docx_to_md, convert_md_to_docx


ROOT = Path(__file__).parent


def document_xml(path: Path) -> etree._Element:
    with ZipFile(path) as archive:
        return etree.fromstring(archive.read("word/document.xml"))


def highlight_values(root: etree._Element) -> list[str]:
    return [
        node.get(f"{W}val", "")
        for node in root.xpath("//w:highlight", namespaces=NS)
    ]


class RoundTripTests(unittest.TestCase):
    @unittest.skipUnless((ROOT / "author_response_letter_test.docx").is_file(), "author DOCX fixture is absent")
    def test_author_docx_round_trip_preserves_highlights_scripts_and_table_math(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            work = Path(directory)
            markdown = work / "author.md"
            roundtrip_docx = work / "author.docx"
            roundtrip_markdown = work / "author_roundtrip.md"

            convert_docx_to_md(ROOT / "author_response_letter_test.docx", markdown)
            first_markdown = markdown.read_text(encoding="utf-8")
            self.assertIn('<mark data-color="yellow" style="background-color: #FFFF00">highlighted in yellow</mark>', first_markdown)
            self.assertIn('<mark data-color="green" style="background-color: #90EE90">Test for highlighted in green.</mark>', first_markdown)
            self.assertIn("Λ<sub>w</sub> ≈ 1.235", first_markdown)
            self.assertIn("m<sup>-1</sup> K<sup>-1</sup>", first_markdown)
            self.assertIn(r"$\frac{(F_{g}+F_{a})}{πR_{c}^{2}}$", first_markdown)

            report = convert_md_to_docx(markdown, roundtrip_docx)
            self.assertNotIn("formula Unicode fallback", report.counts)
            root = document_xml(roundtrip_docx)
            self.assertTrue({"yellow", "green"}.issubset(highlight_values(root)))
            self.assertGreater(len(root.xpath('//w:vertAlign[@w:val="subscript"]', namespaces=NS)), 0)
            self.assertGreater(len(root.xpath('//w:vertAlign[@w:val="superscript"]', namespaces=NS)), 0)
            self.assertGreater(len(root.xpath("//w:tbl//m:oMath", namespaces=NS)), 0)

            convert_docx_to_md(roundtrip_docx, roundtrip_markdown)
            second_markdown = roundtrip_markdown.read_text(encoding="utf-8")
            self.assertIn("Λ<sub>w</sub> ≈ 1.235 W m<sup>-1</sup> K<sup>-1</sup>", second_markdown)

    @unittest.skipUnless((ROOT / "THEORY_test.md").is_file(), "theory Markdown fixture is absent")
    def test_theory_markdown_round_trip_preserves_highlights_and_table_math(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            work = Path(directory)
            docx = work / "theory.docx"
            markdown = work / "theory_roundtrip.md"

            report = convert_md_to_docx(ROOT / "THEORY_test.md", docx)
            self.assertNotIn("formula Unicode fallback", report.counts)
            root = document_xml(docx)
            self.assertTrue({"yellow", "green"}.issubset(highlight_values(root)))
            self.assertGreaterEqual(len(root.xpath("//w:tbl//m:oMath", namespaces=NS)), 20)

            convert_docx_to_md(docx, markdown)
            value = markdown.read_text(encoding="utf-8")
            self.assertIn('<mark data-color="yellow" style="background-color: #FFFF00">This document defines', value)
            self.assertIn('<mark data-color="green" style="background-color: #90EE90">Liquid motion', value)
            self.assertIn("| Droplet diameter, $D$ | $2.6 mm$ |", value)
            self.assertIn("| Impact speed, $U_{0}$ | $0.80 m s^{-1}$ |", value)

    def test_plain_text_script_shorthand_becomes_real_word_scripts(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            work = Path(directory)
            source = work / "scripts.md"
            docx = work / "scripts.docx"
            markdown = work / "scripts_roundtrip.md"
            source.write_text("Λ_w ≈ 1.235 W m^(-1) K^(-1)\n", encoding="utf-8")

            convert_md_to_docx(source, docx)
            root = document_xml(docx)
            self.assertEqual(len(root.xpath('//w:vertAlign[@w:val="subscript"]', namespaces=NS)), 1)
            self.assertEqual(len(root.xpath('//w:vertAlign[@w:val="superscript"]', namespaces=NS)), 2)

            convert_docx_to_md(docx, markdown)
            self.assertEqual(
                markdown.read_text(encoding="utf-8").strip(),
                "Λ<sub>w</sub> ≈ 1.235 W m<sup>-1</sup> K<sup>-1</sup>",
            )

    def test_word_highlight_palette_round_trip(self) -> None:
        colors = [
            "black", "blue", "cyan", "darkBlue", "darkCyan", "darkGray",
            "darkGreen", "darkMagenta", "darkRed", "darkYellow", "green",
            "lightGray", "magenta", "red", "white", "yellow",
        ]
        with tempfile.TemporaryDirectory() as directory:
            work = Path(directory)
            source = work / "colors.md"
            docx = work / "colors.docx"
            markdown = work / "colors_roundtrip.md"
            source.write_text(
                " ".join(f'<mark data-color="{color}">{color}</mark>' for color in colors) + "\n",
                encoding="utf-8",
            )

            convert_md_to_docx(source, docx)
            self.assertEqual(set(highlight_values(document_xml(docx))), set(colors))

            convert_docx_to_md(docx, markdown)
            value = markdown.read_text(encoding="utf-8")
            for color in colors:
                self.assertRegex(
                    value,
                    rf'<mark data-color="{color}" style="background-color: #[0-9A-F]{{6}}">{color}</mark>',
                )
            self.assertIn('<mark data-color="green" style="background-color: #90EE90">green</mark>', value)


if __name__ == "__main__":
    unittest.main()
