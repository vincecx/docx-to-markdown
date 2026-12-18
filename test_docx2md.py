from __future__ import annotations

import struct
import sys
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from docx.shared import Inches, Twips
from lxml import etree

from docx2md import (
    LatexToOmml, NS, W, OmmlToLatex, Report, convert_docx_to_md, convert_md_to_docx,
    insert_emf_picture, read_picture,
)


ROOT = Path(__file__).parent
EXAMPLE_PICTURE = ROOT / "assets" / "example-figure.png"


def document_xml(path: Path) -> etree._Element:
    with ZipFile(path) as archive:
        return etree.fromstring(archive.read("word/document.xml"))


def embedded_pictures(path: Path) -> list[bytes]:
    with ZipFile(path) as archive:
        return [archive.read(name) for name in archive.namelist() if name.startswith("word/media/")]


def rectangle_emf() -> bytes:
    rectangle = struct.pack("<II4i", 43, 24, 10, 10, 90, 40)
    end = struct.pack("<5I", 14, 20, 0, 0, 20)
    header = struct.pack(
        "<II8iIIIIHHIII4i",
        1, 88,                   # Header record type and size
        0, 0, 100, 50,           # Device bounds in pixels
        0, 0, 2540, 1270,        # Frame in hundredths of a millimeter
        0x464D4520, 0x10000, 88 + len(rectangle) + len(end), 3,
        1, 0, 0, 0, 0,           # Handle count and optional description/palette fields
        100, 50, 25, 12,         # Reference device dimensions in pixels and millimeters
    )
    return header + rectangle + end


def highlight_values(root: etree._Element) -> list[str]:
    return [
        node.get(f"{W}val", "")
        for node in root.xpath("//w:highlight", namespaces=NS)
    ]


class RoundTripTests(unittest.TestCase):
    def test_omml_accents_use_unicode_only_for_single_characters(self) -> None:
        def formula(body: str) -> etree._Element:
            return etree.fromstring(
                f'<m:oMath xmlns:m="{NS["m"]}">{body}</m:oMath>'.encode("utf-8")
            )

        cases = [
            (
                '<m:acc><m:accPr><m:chr m:val="&#x0303;"/></m:accPr>'
                "<m:e><m:r><m:t>w</m:t></m:r></m:e></m:acc>",
                "w\u0303",
            ),
            (
                '<m:acc><m:accPr><m:chr m:val="&#x0307;"/></m:accPr>'
                "<m:e><m:r><m:t>m</m:t></m:r></m:e></m:acc>",
                "m\u0307",
            ),
            (
                '<m:bar><m:barPr><m:pos m:val="top"/></m:barPr>'
                "<m:e><m:r><m:t>q</m:t></m:r></m:e></m:bar>",
                "q\u0304",
            ),
            (
                '<m:bar><m:barPr><m:pos m:val="bot"/></m:barPr>'
                "<m:e><m:r><m:t>q</m:t></m:r></m:e></m:bar>",
                "q\u0332",
            ),
            (
                '<m:acc><m:accPr><m:chr m:val="&#x0303;"/></m:accPr>'
                "<m:e><m:r><m:t>xy</m:t></m:r></m:e></m:acc>",
                r"\tilde{xy}",
            ),
            (
                '<m:bar><m:barPr><m:pos m:val="top"/></m:barPr>'
                "<m:e><m:r><m:t>xy</m:t></m:r></m:e></m:bar>",
                r"\bar{xy}",
            ),
            (
                '<m:acc><m:accPr><m:chr m:val="&#x0307;"/></m:accPr>'
                "<m:e><m:sSub><m:e><m:r><m:t>x</m:t></m:r></m:e>"
                "<m:sub><m:r><m:t>i</m:t></m:r></m:sub></m:sSub></m:e></m:acc>",
                r"\dot{x_{i}}",
            ),
        ]

        for body, expected in cases:
            with self.subTest(expected=expected):
                self.assertEqual(OmmlToLatex(Report()).convert(formula(body)), expected)

    def test_latex_accent_macros_create_native_omml(self) -> None:
        cases = [(r"\tilde{w}", "acc"), (r"\bar{xy}", "acc"), (r"\underline{xy}", "bar")]
        for source, expected_tag in cases:
            with self.subTest(source=source):
                nodes = LatexToOmml(source).parse()
                self.assertEqual(etree.QName(nodes[0]).localname, expected_tag)

    def test_square_root_hides_unused_degree(self) -> None:
        radical = LatexToOmml(r"\sqrt{x}").parse()[0]
        self.assertEqual(etree.QName(radical).localname, "rad")
        self.assertEqual(
            radical.xpath("./m:radPr/m:degHide/@m:val", namespaces=NS),
            ["1"],
        )

    def test_standalone_superscript_creates_native_omml(self) -> None:
        superscript = LatexToOmml(r"^{-1}").parse()[0]
        self.assertEqual(etree.QName(superscript).localname, "sSup")
        self.assertEqual(superscript.xpath("./m:e/*", namespaces=NS), [])
        self.assertEqual(
            "".join(superscript.xpath("./m:sup//m:t/text()", namespaces=NS)),
            "-1",
        )

    def test_table_text_and_html_superscript_are_separate(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            work = Path(directory)
            source = work / "units.md"
            docx = work / "units.docx"
            markdown = work / "units_roundtrip.md"
            source.write_text("| Unit |\n| --- |\n| m s<sup>-1</sup> |\n", encoding="utf-8")

            convert_md_to_docx(source, docx)
            cell = document_xml(docx).xpath("//w:tbl//w:tc", namespaces=NS)[1]
            self.assertEqual(
                "".join(cell.xpath("./w:p/w:r[not(w:rPr/w:vertAlign)]/w:t/text()", namespaces=NS)),
                "m s",
            )
            self.assertEqual(
                cell.xpath("./w:p/w:r/w:rPr/w:vertAlign/@w:val", namespaces=NS),
                ["superscript"],
            )
            self.assertEqual(
                "".join(cell.xpath("./w:p/w:r[w:rPr/w:vertAlign]/w:t/text()", namespaces=NS)),
                "-1",
            )
            self.assertEqual(cell.xpath("./w:p/m:oMath", namespaces=NS), [])

            convert_docx_to_md(docx, markdown)
            self.assertIn("m s<sup>-1</sup>", markdown.read_text(encoding="utf-8"))

    def test_markdown_math_with_scripts_survives_commonmark_tokenization(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            work = Path(directory)
            source = work / "math.md"
            docx = work / "math.docx"
            markdown = work / "math_roundtrip.md"
            source.write_text(
                "Inline: $\\tilde{w}_{i}$ and $\\frac{\\tilde{w}_{i}}{\\bar{q}_{in}}$.\n",
                encoding="utf-8",
            )

            report = convert_md_to_docx(source, docx)
            self.assertNotIn("formula Unicode fallback", report.counts)
            self.assertEqual(len(document_xml(docx).xpath("//m:oMath", namespaces=NS)), 2)

            convert_docx_to_md(docx, markdown)
            value = markdown.read_text(encoding="utf-8")
            self.assertIn("$w\u0303_{i}$", value)
            self.assertIn("$\\frac{w\u0303_{i}}{q\u0304_{in}}$", value)

    @unittest.skipUnless((ROOT / "example_md.md").is_file(), "example Markdown document is absent")
    def test_example_document_round_trip_has_no_formula_fallbacks(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            work = Path(directory)
            docx = work / "example.docx"
            markdown = work / "example_roundtrip.md"

            report = convert_md_to_docx(ROOT / "example_md.md", docx)
            self.assertNotIn("formula Unicode fallback", report.counts)
            self.assertEqual(report.counts["images omitted"], 0)
            self.assertEqual(embedded_pictures(docx), [EXAMPLE_PICTURE.read_bytes()])
            convert_docx_to_md(docx, markdown)
            value = markdown.read_text(encoding="utf-8")
            self.assertIn("![Example figure](example_roundtrip.assets/", value)
            self.assertIn("$w\u0303_{i}$", value)
            self.assertIn("$\\tilde{xy}$", value)
            self.assertIn("$\\dot{\\frac{a}{b}}$", value)
            self.assertIn("$\\bar{x+y}$", value)

    @unittest.skipUnless((ROOT / "example_docx.docx").is_file(), "example DOCX document is absent")
    def test_example_docx_picture_survives_round_trip(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            work = Path(directory)
            original = ROOT / "example_docx.docx"
            markdown = work / "example.md"
            roundtrip = work / "example.docx"
            report = convert_docx_to_md(original, markdown)
            self.assertEqual(report.counts["images omitted"], 0)
            assets = list((work / "example.assets").glob("*.png"))
            self.assertEqual([asset.read_bytes() for asset in assets], embedded_pictures(original))
            self.assertIn(f"![](example.assets/{assets[0].name})", markdown.read_text(encoding="utf-8"))
            report = convert_md_to_docx(markdown, roundtrip)
            self.assertEqual(report.counts["images omitted"], 0)
            self.assertEqual(embedded_pictures(roundtrip), embedded_pictures(original))

    def test_repeated_picture_in_text_and_table_preserves_alt_and_fits(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            work = Path(directory)
            images = work / "图片 folder"
            images.mkdir()
            (images / "示意 图.png").write_bytes(EXAMPLE_PICTURE.read_bytes())
            source = work / "source.md"
            source.write_text(
                "Before ![**图** `A`][figure] after.\n\n"
                "| Figure | Note |\n| --- | --- |\n"
                "| ![图 &#124; &#42; &#91;x&#93; $T$][figure] | Caption |\n\n"
                "[figure]: <图片 folder/示意 图.png>\n",
                encoding="utf-8",
            )
            output = work / "output"
            output.mkdir()
            docx = output / "picture.docx"
            convert_md_to_docx(source, docx)
            root = document_xml(docx)
            self.assertEqual(root.xpath("//wp:docPr/@descr", namespaces=NS), ["图 A", "图 | * [x] $T$"])
            self.assertEqual(embedded_pictures(docx), [EXAMPLE_PICTURE.read_bytes()])
            paragraph = root.xpath("//w:body/w:p[1]/w:r/*[self::w:t or self::w:drawing]", namespaces=NS)
            self.assertEqual([node.tag for node in paragraph], [f"{W}t", f"{W}drawing", f"{W}t"])
            extents = root.xpath("//wp:extent", namespaces=NS)
            self.assertEqual(int(extents[0].get("cx")), Inches(6.5))
            self.assertEqual(int(extents[1].get("cx")), Twips(4680 - 240))
            for extent in extents:
                self.assertAlmostEqual(int(extent.get("cx")) / int(extent.get("cy")), 659 / 110, places=4)

            markdown = output / "往返 copy.md"
            convert_docx_to_md(docx, markdown)
            self.assertEqual(len(list((output / "往返 copy.assets").glob("*.png"))), 1)
            self.assertEqual(markdown.read_text(encoding="utf-8").count("%E5%BE%80%E8%BF%94%20copy.assets/"), 2)
            roundtrip = output / "roundtrip.docx"
            self.assertEqual(convert_md_to_docx(markdown, roundtrip).counts["images omitted"], 0)
            self.assertEqual(document_xml(roundtrip).xpath("//wp:docPr/@descr", namespaces=NS), ["图 A", "图 | * [x] $T$"])

    def test_unavailable_markdown_pictures_report_fallbacks(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            work = Path(directory)
            (work / "corrupt.png").write_bytes(b"\x89PNG\r\n\x1a\n")
            markdown = work / "unavailable.md"
            markdown.write_text(
                "![missing](absent.png) ![broken](corrupt.png) ![remote](https://example.test/image.png)\n"
                "\nKeep this caption.\n",
                encoding="utf-8",
            )
            docx = work / "unavailable.docx"
            report = convert_md_to_docx(markdown, docx)
            self.assertEqual(report.counts["images omitted"], 3)
            self.assertIn("not a readable PNG or JPEG", report.notes[1])
            self.assertIn("only local image paths are supported", report.notes[2])
            root = document_xml(docx)
            text = "".join(root.xpath("//w:t/text()", namespaces=NS))
            self.assertEqual(text.count("[Image omitted ("), 3)
            self.assertIn("Keep this caption.", text)

    def test_direct_emf_image_uses_native_word_part(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            work = Path(directory)
            original = rectangle_emf()
            (work / "rectangle.emf").write_bytes(original)
            markdown = work / "direct.md"
            markdown.write_text("![Rectangle](rectangle.emf)\n", encoding="utf-8")
            docx = work / "direct.docx"
            self.assertEqual(convert_md_to_docx(markdown, docx).counts, {})
            self.assertEqual(embedded_pictures(docx), [original])
            root = document_xml(docx)
            self.assertEqual(root.xpath("//wp:docPr/@descr", namespaces=NS), ["Rectangle"])
            self.assertEqual(root.xpath("//wp:extent/@cx", namespaces=NS), [str(Inches(1))])

    @unittest.skipUnless(sys.platform == "win32", "EMF previews use Windows GDI+")
    def test_emf_preview_restores_original_and_respects_an_edited_png(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            work = Path(directory)
            original = rectangle_emf()
            source = work / "source.docx"
            document = Document()
            inline = insert_emf_picture(document.add_paragraph(), original, (Inches(2), Inches(1)), Inches(6))
            inline.docPr.set("descr", "Rectangle")
            document.save(source)

            markdown = work / "figure.md"
            self.assertEqual(convert_docx_to_md(source, markdown).counts, {})
            assets = work / "figure.assets"
            preview, = assets.glob("*.png")
            companion, = assets.glob("*.emf")
            self.assertEqual(companion.read_bytes(), original)
            image = read_picture(preview.read_bytes())
            self.assertEqual((image.px_width, image.px_height, image.horz_dpi, image.vert_dpi), (600, 300, 300, 300))
            self.assertIn(f"![Rectangle](figure.assets/{preview.name})", markdown.read_text(encoding="utf-8"))

            roundtrip = work / "roundtrip.docx"
            self.assertEqual(convert_md_to_docx(markdown, roundtrip).counts, {})
            self.assertEqual(embedded_pictures(roundtrip), [original])
            root = document_xml(roundtrip)
            self.assertEqual(root.xpath("//wp:docPr/@descr", namespaces=NS), ["Rectangle"])
            self.assertEqual(root.xpath("//wp:extent/@cx", namespaces=NS), [str(Inches(2))])

            replacement = EXAMPLE_PICTURE.read_bytes()
            preview.write_bytes(replacement)
            report = convert_md_to_docx(markdown, roundtrip)
            self.assertEqual(report.counts, {"EMF previews used in Word": 1})
            self.assertIn("PNG preview has changed", report.notes[0])
            self.assertEqual(embedded_pictures(roundtrip), [replacement])

    @unittest.skipUnless((ROOT / "author_response_letter_test.docx").is_file(), "author DOCX document is absent")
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

    @unittest.skipUnless((ROOT / "THEORY_test.md").is_file(), "theory Markdown document is absent")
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
