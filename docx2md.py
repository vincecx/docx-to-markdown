#!/usr/bin/env python3
"""Convert technical manuscripts between DOCX and Markdown.

The implementation uses OOXML where python-docx has no high-level API, notably
for extracting Word equations and inserting native OMML equations.
"""

from __future__ import annotations

import argparse
import base64
import colorsys
import json
import os
import posixpath
import re
import struct
import subprocess
import sys
import unicodedata
from collections import Counter
from dataclasses import dataclass, field
from hashlib import sha256
from io import BytesIO
from pathlib import Path
from tempfile import NamedTemporaryFile
from urllib.parse import quote, unquote, urlsplit
from zipfile import BadZipFile, ZipFile

# The parser is intentionally installed with `uv pip --target .deps` so this
# script continues to use the desktop app's authoritative document runtime.
LOCAL_DEPS = Path(__file__).with_name(".deps")
if LOCAL_DEPS.is_dir():
    sys.path.insert(0, str(LOCAL_DEPS))

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.image.image import Image
from docx.opc.constants import CONTENT_TYPE as CT, RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.oxml.shape import CT_Inline
from docx.parts.image import ImagePart
from docx.shared import Emu, Inches, Pt, RGBColor, Twips
from lxml import etree
from markdown_it import MarkdownIt
from markdown_it.token import Token


W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
V = "{urn:schemas-microsoft-com:vml}"
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
NS = {"w": W[1:-1], "m": M[1:-1], "a": A[1:-1], "wp": WP[1:-1]}
IMAGE_EXTENSIONS = {"image/png": ".png", "image/jpeg": ".jpg"}
EMF_PREVIEW_DPI = 300
EMF_PREVIEW_NAME = re.compile(r"emf-[0-9a-f]{64}\.png")
TABLE_SIDE_MARGIN_TWIPS = 120


OMML_ACCENT_ALIASES = {
    "acute": "\u0301",
    "bar": "\u0304",
    "breve": "\u0306",
    "caron": "\u030c",
    "check": "\u030c",
    "circumflex": "\u0302",
    "ddot": "\u0308",
    "dot": "\u0307",
    "grave": "\u0300",
    "hat": "\u0302",
    "ring": "\u030a",
    "tilde": "\u0303",
    "vec": "\u20d7",
}
OMML_ACCENT_LATEX = {
    "\u0300": r"\grave",
    "\u0301": r"\acute",
    "\u0302": r"\hat",
    "\u0303": r"\tilde",
    "\u0304": r"\bar",
    "\u0306": r"\breve",
    "\u0307": r"\dot",
    "\u0308": r"\ddot",
    "\u030a": r"\mathring",
    "\u030c": r"\check",
    "\u20d7": r"\vec",
}


WORD_HIGHLIGHT_RGB = {
    "black": (0x00, 0x00, 0x00),
    "blue": (0x00, 0x00, 0xFF),
    "cyan": (0x00, 0xFF, 0xFF),
    "darkBlue": (0x00, 0x00, 0x80),
    "darkCyan": (0x00, 0x80, 0x80),
    "darkGray": (0x80, 0x80, 0x80),
    "darkGreen": (0x00, 0x80, 0x00),
    "darkMagenta": (0x80, 0x00, 0x80),
    "darkRed": (0x80, 0x00, 0x00),
    "darkYellow": (0x80, 0x80, 0x00),
    "green": (0x00, 0xFF, 0x00),
    "lightGray": (0xC0, 0xC0, 0xC0),
    "magenta": (0xFF, 0x00, 0xFF),
    "red": (0xFF, 0x00, 0x00),
    "white": (0xFF, 0xFF, 0xFF),
    "yellow": (0xFF, 0xFF, 0x00),
}
WORD_HIGHLIGHT_CSS = {
    name: "#{:02X}{:02X}{:02X}".format(*rgb)
    for name, rgb in WORD_HIGHLIGHT_RGB.items()
}
# Word's pure green is visually harsh in Markdown previews. The data-color
# attribute remains authoritative for round-tripping; this softer CSS color is
# only the portable preview representation.
WORD_HIGHLIGHT_CSS["green"] = "#90EE90"
HIGHLIGHT_NAME_LOOKUP = {name.lower(): name for name in WORD_HIGHLIGHT_RGB}
CSS_HIGHLIGHT_NAMES = {
    "aqua": "cyan",
    "cyan": "cyan",
    "fuchsia": "magenta",
    "lime": "green",
    "navy": "darkBlue",
    "olive": "darkYellow",
    "pink": "magenta",
    "purple": "darkMagenta",
    "silver": "lightGray",
    "teal": "darkCyan",
}
HTML_ATTRIBUTE = re.compile(
    r"([:\w-]+)\s*=\s*(?:\"([^\"]*)\"|'([^']*)'|([^\s>]+))",
    re.DOTALL,
)


@dataclass
class Report:
    counts: Counter = field(default_factory=Counter)
    notes: list[str] = field(default_factory=list)

    def add(self, kind: str, note: str | None = None) -> None:
        self.counts[kind] += 1
        if note:
            self.notes.append(note)

    def print(self) -> None:
        if not self.counts:
            print("Conversion report: no fallbacks.")
            return
        print("Conversion report:")
        for name, count in sorted(self.counts.items()):
            print(f"  - {name}: {count}")
        for note in self.notes:
            print(f"  - {note}")


def text_of(node: etree._Element) -> str:
    return "".join(node.xpath(".//m:t/text()", namespaces=NS))


def _is_simple_math_character(node: etree._Element, value: str) -> bool:
    """Return whether an OMML expression is exactly one plain math character."""
    if len(value) != 1 or unicodedata.combining(value) != 0:
        return False
    meaningful_children = [
        child for child in node if not etree.QName(child).localname.endswith("Pr")
    ]
    return len(meaningful_children) == 1 and etree.QName(meaningful_children[0]).localname == "r"


def _omml_accent_value(value: str) -> str:
    return OMML_ACCENT_ALIASES.get(value, value)


def _is_unicode_mark(value: str) -> bool:
    return len(value) == 1 and unicodedata.category(value).startswith("M")


def _accent_latex(value: str) -> str:
    return OMML_ACCENT_LATEX.get(value, rf"\overset{{{latex_escape_text(value)}}}")


def latex_escape_text(value: str) -> str:
    return value.replace("\\", r"\textbackslash{}").replace("{", r"\{").replace("}", r"\}")


def _xml_boolean(properties: etree._Element | None, name: str) -> bool:
    if properties is None:
        return False
    value = properties.find(f"{W}{name}")
    return value is not None and value.get(f"{W}val", "1").lower() not in {"0", "false", "off", "none"}


def _parse_css_rgb(value: str) -> tuple[int, int, int] | None:
    value = value.strip().lower()
    match = re.fullmatch(r"#([0-9a-f]{3}|[0-9a-f]{6})", value)
    if match:
        digits = match.group(1)
        if len(digits) == 3:
            digits = "".join(char * 2 for char in digits)
        return tuple(int(digits[index : index + 2], 16) for index in (0, 2, 4))
    match = re.fullmatch(r"rgb\(\s*(\d{1,3})\s*,\s*(\d{1,3})\s*,\s*(\d{1,3})\s*\)", value)
    if match:
        rgb = tuple(int(component) for component in match.groups())
        return rgb if all(0 <= component <= 255 for component in rgb) else None
    return None


def word_highlight_color(value: str | None, default: str | None = None) -> str | None:
    """Map a Word name or CSS color to the nearest semantic Word highlight."""
    if not value:
        return default
    normalized = value.strip().lower()
    if normalized in {"none", "transparent", "initial", "inherit"}:
        return None
    if normalized in HIGHLIGHT_NAME_LOOKUP:
        return HIGHLIGHT_NAME_LOOKUP[normalized]
    if normalized in CSS_HIGHLIGHT_NAMES:
        return CSS_HIGHLIGHT_NAMES[normalized]
    rgb = _parse_css_rgb(normalized)
    if rgb is None:
        return default
    red, green, blue = rgb
    maximum, minimum = max(rgb), min(rgb)
    if maximum - minimum < 20:
        if maximum < 64:
            return "black"
        if maximum < 160:
            return "darkGray"
        if maximum < 232:
            return "lightGray"
        return "white"
    hue = colorsys.rgb_to_hsv(red / 255, green / 255, blue / 255)[0] * 360
    dark = maximum < 176
    if hue < 30 or hue >= 345:
        return "darkRed" if dark else "red"
    if hue < 75:
        return "darkYellow" if dark else "yellow"
    if hue < 165:
        return "darkGreen" if dark else "green"
    if hue < 205:
        return "darkCyan" if dark else "cyan"
    if hue < 265:
        return "darkBlue" if dark else "blue"
    return "darkMagenta" if dark else "magenta"


def _html_tag(value: str) -> tuple[bool, str, dict[str, str]] | None:
    match = re.fullmatch(r"\s*<\s*(/?)\s*([A-Za-z][\w:-]*)(.*?)>\s*", value, re.DOTALL)
    if not match:
        return None
    attributes: dict[str, str] = {}
    for attr in HTML_ATTRIBUTE.finditer(match.group(3)):
        attributes[attr.group(1).lower()] = next(group for group in attr.groups()[1:] if group is not None)
    return bool(match.group(1)), match.group(2).lower(), attributes


def _html_highlight(attributes: dict[str, str], default: str | None = None) -> str | None:
    if "data-color" in attributes:
        return word_highlight_color(attributes["data-color"], default)
    style = attributes.get("style", "")
    match = re.search(r"(?:background-color|background)\s*:\s*([^;]+)", style, re.IGNORECASE)
    return word_highlight_color(match.group(1), default) if match else default


def sequence_field_info(node: etree._Element) -> tuple[str, tuple[int, int] | None] | None:
    """Return a visible `SEQ eq` label and, when present, its direct-run span."""
    children = list(node)
    for begin, child in enumerate(children):
        if etree.QName(child).localname != "r":
            continue
        field = child.find(f"{W}fldChar")
        if field is None or field.get(f"{W}fldCharType") != "begin":
            continue
        separate = end = None
        for index in range(begin + 1, len(children)):
            run = children[index]
            if etree.QName(run).localname != "r":
                break
            marker = run.find(f"{W}fldChar")
            marker_type = marker.get(f"{W}fldCharType") if marker is not None else None
            if marker_type == "separate":
                separate = index
            elif marker_type == "end":
                end = index
                break
        if separate is None or end is None:
            continue
        instruction = "".join(text_of(run) for run in children[begin + 1 : separate])
        if not re.search(r"\bSEQ\s+eq\b", instruction, re.IGNORECASE):
            continue

        first = begin
        while first > 0 and etree.QName(children[first - 1]).localname == "r":
            first -= 1
        prefix = "".join(text_of(run) for run in children[first:begin])
        suffix_end = end + 1
        while suffix_end < len(children) and etree.QName(children[suffix_end]).localname == "r":
            suffix_end += 1
        suffix = "".join(text_of(run) for run in children[end + 1 : suffix_end])
        result = "".join(text_of(run) for run in children[separate + 1 : end])

        # A number at equation level is normally prefixed with `#` or `#(`.
        # Without it, this is the compact field nested inside a delimiter.
        marker = prefix.rfind("#")
        label_prefix = prefix[marker + 1 :] if marker >= 0 else prefix
        label = (label_prefix + result + suffix).strip().strip("()")
        if label:
            return label, (first, suffix_end) if marker >= 0 else None
    return None


class OmmlToLatex:
    """Translate the portable subset of OMML used by Word's equation editor."""

    def __init__(self, report: Report):
        self.report = report

    @staticmethod
    def _is_equation_number(node: etree._Element) -> bool:
        """Return whether a delimiter contains a Word SEQ equation field."""
        return etree.QName(node).localname == "d" and bool(
            node.xpath('.//w:fldChar[@w:fldCharType="begin"]', namespaces=NS)
        )

    def _children(self, node: etree._Element) -> str:
        """Convert children while dropping an adjacent Word equation label."""
        pieces: list[str] = []
        field_info = sequence_field_info(node)
        span = field_info[1] if field_info is not None else None
        for index, child in enumerate(node):
            if span is not None and span[0] <= index < span[1]:
                continue
            if self._is_equation_number(child):
                # Word writes display labels as `#(S SEQ eq 5a)`.  The label
                # is emitted outside the math fence by display_math_markdown.
                if pieces and pieces[-1].endswith("#"):
                    pieces[-1] = pieces[-1][:-1]
                continue
            pieces.append(self.convert(child))
        return "".join(pieces)

    def convert(self, node: etree._Element) -> str:
        name = etree.QName(node).localname
        if name in {"oMath", "oMathPara", "e", "num", "den", "sub", "sup", "deg", "fName", "lim", "limLow", "limUpp"}:
            return self._children(node)
        if name == "r":
            value = text_of(node)
            # Word stores prose within an equation (such as `for pure water`)
            # in ordinary math runs.  TeX discards its spaces unless it is
            # explicitly typeset as text.
            is_prose = bool(re.search(r"[A-Za-z]{2,}(?:[- ][A-Za-z]{2,})+", value))
            return rf"\text{{{latex_escape_text(value)}}}" if is_prose else value
        if name == "f":
            num = node.find(f"{M}num")
            den = node.find(f"{M}den")
            return rf"\frac{{{self.convert(num) if num is not None else ''}}}{{{self.convert(den) if den is not None else ''}}}"
        if name in {"sSub", "sSup", "sSubSup"}:
            base = node.find(f"{M}e")
            sub = node.find(f"{M}sub")
            sup = node.find(f"{M}sup")
            value = self.convert(base) if base is not None else ""
            if sub is not None:
                value += rf"_{{{self.convert(sub)}}}"
            if sup is not None:
                value += rf"^{{{self.convert(sup)}}}"
            return value
        if name == "rad":
            degree = node.find(f"{M}deg")
            base = node.find(f"{M}e")
            inside = self.convert(base) if base is not None else ""
            has_degree = degree is not None and bool(self.convert(degree))
            return rf"\sqrt[{self.convert(degree)}]{{{inside}}}" if has_degree else rf"\sqrt{{{inside}}}"
        if name == "nary":
            props = node.find(f"{M}naryPr")
            char = props.find(f"{M}chr") if props is not None else None
            symbol = (char.get(f"{M}val") if char is not None else "∑")
            macros = {"∑": r"\sum", "∏": r"\prod", "∫": r"\int", "∮": r"\oint", "⋃": r"\bigcup", "⋂": r"\bigcap"}
            value = macros.get(symbol, symbol)
            sub = node.find(f"{M}sub")
            sup = node.find(f"{M}sup")
            body = node.find(f"{M}e")
            if sub is not None:
                value += rf"_{{{self.convert(sub)}}}"
            if sup is not None:
                value += rf"^{{{self.convert(sup)}}}"
            return value + (" " + self.convert(body) if body is not None else "")
        if name == "func":
            fn = node.find(f"{M}fName")
            body = node.find(f"{M}e")
            return rf"\operatorname{{{self.convert(fn)}}}{self.convert(body) if body is not None else ''}"
        if name == "d":
            props = node.find(f"{M}dPr")
            begin = props.find(f"{M}begChr") if props is not None else None
            end = props.find(f"{M}endChr") if props is not None else None
            left = begin.get(f"{M}val") if begin is not None else "("
            right = end.get(f"{M}val") if end is not None else ")"
            body = "".join(self.convert(e) for e in node.findall(f"{M}e"))
            # Word can use a delimiter with only an opening brace for a
            # cases-like expression.  A literal `{` opens a TeX group and
            # causes an EOF error, so write an explicit invisible right side.
            if left and not right:
                escaped_left = r"\{" if left == "{" else left
                return rf"\left{escaped_left}{body}\right."
            if right and not left:
                escaped_right = r"\}" if right == "}" else right
                return rf"\left.{body}\right{escaped_right}"
            return left + body + right
        if name == "m":
            rows = []
            for row in node.findall(f"{M}mr"):
                rows.append(" & ".join(self.convert(e) for e in row.findall(f"{M}e")))
            return r"\begin{matrix}" + r" \\ ".join(rows) + r"\end{matrix}"
        if name == "eqArr":
            rows = [self.convert(row) for row in node.findall(f"{M}e")]
            return r"\begin{aligned}" + r" \\ ".join(rows) + r"\end{aligned}"
        if name == "acc":
            body = node.find(f"{M}e")
            if body is None:
                return ""
            value = self.convert(body)
            properties = node.find(f"{M}accPr")
            character = properties.find(f"{M}chr") if properties is not None else None
            accent = _omml_accent_value(character.get(f"{M}val", "") if character is not None else "")
            if not accent:
                return value
            if _is_simple_math_character(body, value) and _is_unicode_mark(accent):
                return value + accent
            return rf"{_accent_latex(accent)}{{{value}}}"
        if name == "bar":
            body = node.find(f"{M}e")
            if body is None:
                return ""
            value = self.convert(body)
            properties = node.find(f"{M}barPr")
            position = properties.find(f"{M}pos") if properties is not None else None
            is_bottom = position is not None and position.get(f"{M}val") == "bot"
            mark = "\u0332" if is_bottom else "\u0304"
            if _is_simple_math_character(body, value):
                return value + mark
            macro = r"\underline" if is_bottom else r"\bar"
            return rf"{macro}{{{value}}}"
        if name in {"groupChr", "box", "borderBox", "phant"}:
            body = node.find(f"{M}e")
            if body is not None:
                return self.convert(body)
        # Properties are deliberately ignored: they control visual layout, not meaning.
        if name.endswith("Pr") or name in {"ctrlPr", "argPr", "bookmarkStart", "bookmarkEnd"}:
            return ""
        raw = text_of(node)
        self.report.add("unsupported OMML", f"Unsupported OMML node <m:{name}> was emitted as Unicode math: {raw!r}")
        return raw


def equation_number(node: etree._Element) -> str | None:
    """Extract a Word `SEQ eq` field result from an OMML display equation.

    Word keeps the visible equation label split between normal math runs and a
    field result, for example `S`, `SEQ eq`, `5`, `a`.  Markdown renderers
    cannot parse that field code inside TeX, so retain its displayed value as
    text outside the equation instead.
    """
    for container in node.xpath(".//m:e", namespaces=NS):
        field_info = sequence_field_info(container)
        if field_info is not None:
            return field_info[0]
    return None


def display_math_markdown(node: etree._Element, converter: OmmlToLatex) -> str:
    latex = converter.convert(node).strip()
    label = equation_number(node)
    if label:
        return f"\n$$\n{latex}\n$$\n\nEquation ({label})\n"
    return f"\n$$\n{latex}\n$$\n"


def read_picture(data: bytes) -> Image:
    """Parse headers with python-docx, which can raise on malformed image data."""
    try:
        image = Image.from_blob(data)
    except Exception as error:
        raise ValueError("not a readable PNG or JPEG") from error
    if image.content_type not in IMAGE_EXTENSIONS:
        raise ValueError(f"unsupported image format ({image.content_type})")
    if min(image.px_width, image.px_height, image.horz_dpi, image.vert_dpi) <= 0:
        raise ValueError("invalid image dimensions or resolution")
    if min(image.width, image.height) <= 0:
        raise ValueError("invalid physical image size")
    return image


def emf_dimensions(data: bytes) -> tuple[int, int]:
    if len(data) < 88 or data[:4] != b"\x01\x00\x00\x00" or data[40:44] != b" EMF":
        raise ValueError("not a readable EMF header")
    left, top, right, bottom = struct.unpack_from("<4i", data, 24)
    # EMF frame coordinates are in hundredths of a millimeter.
    width, height = (right - left) * 360, (bottom - top) * 360
    if min(width, height) <= 0:
        raise ValueError("invalid EMF frame dimensions")
    return width, height


def render_emf_preview(data: bytes, dimensions: tuple[int, int]) -> bytes:
    if sys.platform != "win32":
        raise ValueError("EMF preview generation requires Windows GDI+")
    width, height = (max(1, round(Emu(value).inches * EMF_PREVIEW_DPI)) for value in dimensions)
    # Use binary pipes so paths and image bytes never become part of the command.
    command = f"$width = {width}\n$height = {height}\n$dpi = {EMF_PREVIEW_DPI}\n" + r"""
$ErrorActionPreference = 'Stop'
try {
    Add-Type -AssemblyName System.Drawing
    $source = [System.IO.MemoryStream]::new()
    [Console]::OpenStandardInput().CopyTo($source)
    $source.Position = 0
    $image = [System.Drawing.Imaging.Metafile]::new($source)
    $canvas = [System.Drawing.Bitmap]::new($width, $height)
    $canvas.SetResolution($dpi, $dpi)
    $graphics = [System.Drawing.Graphics]::FromImage($canvas)
    $graphics.Clear([System.Drawing.Color]::White)
    $graphics.DrawImage($image, 0, 0, $width, $height)
    $png = [System.IO.MemoryStream]::new()
    $canvas.Save($png, [System.Drawing.Imaging.ImageFormat]::Png)
    $png.Position = 0
    $png.CopyTo([Console]::OpenStandardOutput())
} catch {
    [Console]::Error.WriteLine($_.Exception.Message)
    exit 1
} finally {
    if ($graphics) { $graphics.Dispose() }
    if ($canvas) { $canvas.Dispose() }
    if ($image) { $image.Dispose() }
    if ($source) { $source.Dispose() }
    if ($png) { $png.Dispose() }
}
"""
    powershell = Path(os.environ.get("SystemRoot", r"C:\Windows")) / "System32/WindowsPowerShell/v1.0/powershell.exe"
    encoded = base64.b64encode(command.encode("utf-16-le")).decode("ascii")
    try:
        result = subprocess.run(
            [str(powershell), "-NoLogo", "-NoProfile", "-NonInteractive", "-EncodedCommand", encoded],
            input=data, capture_output=True, timeout=60, creationflags=subprocess.CREATE_NO_WINDOW,
        )
    except subprocess.TimeoutExpired as error:
        raise ValueError("Windows GDI+ preview timed out") from error
    if result.returncode:
        message = result.stderr.decode(errors="replace").strip()
        raise ValueError(f"Windows GDI+ preview failed ({message or result.returncode})")
    preview = read_picture(result.stdout)
    if (preview.content_type != "image/png" or (preview.px_width, preview.px_height) != (width, height)
            or (preview.horz_dpi, preview.vert_dpi) != (EMF_PREVIEW_DPI, EMF_PREVIEW_DPI)):
        raise ValueError("Windows GDI+ returned an invalid 300 dpi PNG preview")
    return result.stdout


def write_picture_asset(path: Path, data: bytes) -> None:
    path.parent.mkdir(exist_ok=True)
    if path.is_file() and path.read_bytes() == data:
        return
    # Publish a complete file even if another conversion uses the same directory.
    temporary = None
    try:
        with NamedTemporaryFile(dir=path.parent, delete=False) as output:
            temporary = Path(output.name)
            output.write(data)
        temporary.replace(path)
    finally:
        if temporary is not None:
            temporary.unlink(missing_ok=True)


class DocxPictures:
    def __init__(self, archive: ZipFile, target: Path, report: Report) -> None:
        self.archive = archive
        self.directory = target.with_name(f"{target.stem}.assets")
        self.report = report
        try:
            relationships = etree.fromstring(archive.read("word/_rels/document.xml.rels"))
        except KeyError:
            relationships = []
        self.relationships = {
            rel.get("Id"): rel for rel in relationships
            if rel.get("Type", "").endswith("/image")
        }
        self.paths: dict[tuple[str, tuple[int, int] | None], str] = {}

    def markdown(self, drawing: etree._Element) -> str:
        blip = drawing.find(f".//{A}blip")
        properties = drawing.find(f"./*/{WP}docPr")
        alt = properties.get("descr", "") if properties is not None else ""
        relationship_id = None
        if blip is not None:
            relationship_id = blip.get(f"{R}embed") or blip.get(f"{R}link")
        elif drawing.tag == f"{W}pict":
            image_data = drawing.find(f".//{V}imagedata")
            if image_data is not None:
                relationship_id = image_data.get(f"{R}id")
                alt = image_data.getparent().get("alt", "")

        rel = self.relationships.get(relationship_id)
        source = rel.get("Target", "") if rel is not None else ""
        try:
            if not source:
                raise ValueError("missing image relationship")
            if rel.get("TargetMode", "Internal") != "Internal":
                raise ValueError("external image link")
            dimensions = None
            if Path(unquote(urlsplit(source).path)).suffix.lower() == ".emf":
                extent = drawing.find(f"./*/{WP}extent")
                if extent is not None:
                    width, height = int(extent.get("cx", 0)), int(extent.get("cy", 0))
                    if min(width, height) > 0:
                        dimensions = (width, height)
            key = (relationship_id, dimensions)
            if key not in self.paths:
                self.paths[key] = self.extract(source, dimensions)
        except (BadZipFile, KeyError, OSError, ValueError) as error:
            self.report.add("images omitted", f"DOCX image {source or relationship_id or '(drawing)'}: {error}")
            return "[Image omitted]"

        # Entities keep literal alt text intact in headings, tables and math preprocessing.
        alt = re.sub(r"[\[\]\\`*_&<>|~$]", lambda match: f"&#{ord(match[0])};", " ".join(alt.splitlines()))
        return f"![{alt}]({self.paths[key]})"

    def extract(self, source: str, dimensions: tuple[int, int] | None) -> str:
        part = unquote(urlsplit(source).path)
        member = posixpath.normpath(part.lstrip("/") if part.startswith("/") else f"word/{part}")
        data = self.archive.read(member)
        digest = sha256(data).hexdigest()
        if Path(member).suffix.lower() == ".emf" or data[40:44] == b" EMF":
            frame = emf_dimensions(data)
            filename = f"image-{digest}.emf"
            write_picture_asset(self.directory / filename, data)
            try:
                filename = self.write_emf_preview(data, digest, dimensions or frame)
            except (OSError, ValueError) as error:
                self.report.add("EMF previews unavailable", f"DOCX image {source}: {error}")
        else:
            image = read_picture(data)
            filename = f"image-{digest}{IMAGE_EXTENSIONS[image.content_type]}"
            write_picture_asset(self.directory / filename, data)
        return quote(f"{self.directory.name}/{filename}")

    def write_emf_preview(self, data: bytes, original_hash: str, dimensions: tuple[int, int]) -> str:
        preview = render_emf_preview(data, dimensions)
        metadata = json.dumps({
            "original_sha256": original_hash,
            "preview_sha256": sha256(preview).hexdigest(),
            "display_emu": dimensions,
        }, indent=2).encode("utf-8") + b"\n"
        path = self.directory / f"emf-{sha256(metadata).hexdigest()}.png"
        write_picture_asset(path.with_suffix(".json"), metadata)
        write_picture_asset(path, preview)
        return path.name


def inline_markdown(node: etree._Element, report: Report, pictures: DocxPictures) -> str:
    pieces: list[str] = []
    converter = OmmlToLatex(report)

    pending_value: list[str] = []
    pending_style: tuple[bool, bool, str | None, str | None] | None = None

    def flush_text() -> None:
        nonlocal pending_style
        if pending_style is not None and pending_value:
            pieces.append(apply_markdown_format("".join(pending_value), *pending_style))
        pending_value.clear()
        pending_style = None

    for child in node:
        tag = etree.QName(child).localname
        if tag == "r":
            rpr = child.find(f"{W}rPr")
            bold = _xml_boolean(rpr, "b")
            italic = _xml_boolean(rpr, "i")
            highlight_node = rpr.find(f"{W}highlight") if rpr is not None else None
            highlight = word_highlight_color(highlight_node.get(f"{W}val")) if highlight_node is not None else None
            vertical_node = rpr.find(f"{W}vertAlign") if rpr is not None else None
            vertical = vertical_node.get(f"{W}val") if vertical_node is not None else None
            if vertical not in {"subscript", "superscript"}:
                vertical = None
            style = (bold, italic, highlight, vertical)
            for run_child in child:
                if run_child.tag in {f"{W}drawing", f"{W}pict", f"{MC}AlternateContent"}:
                    flush_text()
                    pieces.append(render_word_picture(run_child, report, pictures))
                elif run_child.tag in {f"{W}t", f"{W}tab", f"{W}br", f"{W}cr"}:
                    value = (run_child.text or "") if run_child.tag == f"{W}t" else " "
                    if value:
                        if pending_style is not None and pending_style != style:
                            flush_text()
                        pending_style = style
                        pending_value.append(value)
        elif tag == "hyperlink":
            flush_text()
            pieces.append(inline_markdown(child, report, pictures))
        elif tag == "oMath":
            flush_text()
            pieces.append(f"${converter.convert(child)}$")
        elif tag == "oMathPara":
            flush_text()
            pieces.append(display_math_markdown(child, converter))
        elif tag in {"drawing", "pict", "AlternateContent"}:
            flush_text()
            pieces.append(render_word_picture(child, report, pictures))
        elif tag in {"bookmarkStart", "bookmarkEnd", "proofErr", "fldChar", "instrText", "commentRangeStart", "commentRangeEnd"}:
            continue
        else:
            flush_text()
            pieces.append(inline_markdown(child, report, pictures))
    flush_text()
    return "".join(pieces)


def render_word_picture(node: etree._Element, report: Report, pictures: DocxPictures) -> str:
    if node.tag == f"{MC}AlternateContent":
        # Choice and Fallback describe the same content. Render a single branch.
        return inline_markdown(node[0], report, pictures) if len(node) else ""
    return pictures.markdown(node)


def style_heading(style: str) -> int | None:
    match = re.fullmatch(r"Heading ?([1-6])", style, re.IGNORECASE)
    return int(match.group(1)) if match else None


def outline_heading(paragraph_properties: etree._Element | None) -> int | None:
    """Map Word's zero-based outline level to Markdown's one-based headings."""
    if paragraph_properties is None:
        return None
    outline = paragraph_properties.find(f"{W}outlineLvl")
    if outline is None:
        return None
    try:
        level = int(outline.get(f"{W}val", "")) + 1
    except ValueError:
        return None
    return level if 1 <= level <= 6 else None


def apply_markdown_format(
    value: str,
    bold: bool,
    italic: bool,
    highlight: str | None = None,
    vertical: str | None = None,
) -> str:
    """Keep whitespace outside Markdown emphasis delimiters.

    Word commonly stores a space at the start of an italic run. Wrapping that
    space in `*…*` creates malformed Markdown such as `diameter* D*0`.
    """
    leading = value[: len(value) - len(value.lstrip())]
    trailing = value[len(value.rstrip()) :]
    core = value.strip()
    if not core:
        return value
    if vertical is None:
        core = canonical_text_scripts(core)
    if bold and italic:
        # Adjacent bold and bold-italic Word runs otherwise concatenate into
        # ambiguous star sequences such as `***c*****p**` in table headers.
        core = f"<strong><em>{core}</em></strong>"
    elif bold:
        core = f"**{core}**"
    elif italic:
        core = f"*{core}*"
    if vertical == "subscript":
        core = f"<sub>{core}</sub>"
    elif vertical == "superscript":
        core = f"<sup>{core}</sup>"
    if highlight:
        css_color = WORD_HIGHLIGHT_CSS[highlight]
        core = f'<mark data-color="{highlight}" style="background-color: {css_color}">{core}</mark>'
    return leading + core + trailing


def heading_text(value: str) -> str:
    """Headings already carry emphasis semantically, so avoid redundant markers."""
    return value.replace("**", "").replace("*", "")


def convert_docx_to_md(source: Path, target: Path) -> Report:
    with ZipFile(source) as archive:
        return _write_markdown(archive, target)


def _write_markdown(archive: ZipFile, target: Path) -> Report:
    report = Report()
    pictures = DocxPictures(archive, target, report)
    root = etree.fromstring(archive.read("word/document.xml"))
    style_names: dict[str, str] = {}
    if "word/styles.xml" in archive.namelist():
        styles = etree.fromstring(archive.read("word/styles.xml"))
        for style in styles.findall(f"{W}style"):
            name = style.find(f"{W}name")
            if name is not None:
                style_names[style.get(f"{W}styleId", "")] = name.get(f"{W}val", "")
    bullet_num_ids: set[str] = set()
    if "word/numbering.xml" in archive.namelist():
        numbering = etree.fromstring(archive.read("word/numbering.xml"))
        abstract_for_num = {
            n.get(f"{W}numId"): n.find(f"{W}abstractNumId").get(f"{W}val")
            for n in numbering.findall(f"{W}num") if n.find(f"{W}abstractNumId") is not None
        }
        for num_id, abstract_id in abstract_for_num.items():
            abstract = next((a for a in numbering.findall(f"{W}abstractNum") if a.get(f"{W}abstractNumId") == abstract_id), None)
            lvl_text = abstract.find(f"{W}lvl/{W}lvlText") if abstract is not None else None
            if lvl_text is not None and not (lvl_text.get(f"{W}val") or "").startswith("%"):
                bullet_num_ids.add(num_id)
    body = root.find(f"{W}body")
    if body is None:
        raise ValueError("DOCX has no document body")
    output: list[str] = []
    for child in body:
        tag = etree.QName(child).localname
        if tag == "p":
            ppr = child.find(f"{W}pPr")
            style_node = ppr.find(f"{W}pStyle") if ppr is not None else None
            style_id = style_node.get(f"{W}val", "") if style_node is not None else ""
            style = style_names.get(style_id, style_id)
            text = inline_markdown(child, report, pictures).strip()
            if not text:
                continue
            heading = style_heading(style) or outline_heading(ppr)
            numpr = ppr.find(f"{W}numPr") if ppr is not None else None
            if heading:
                output.append("#" * heading + " " + heading_text(text))
            elif numpr is not None:
                num_id = numpr.find(f"{W}numId")
                is_bullet = num_id is None or num_id.get(f"{W}val") in bullet_num_ids
                output.append(("- " if is_bullet else "1. ") + text)
            else:
                output.append(text)
        elif tag == "tbl":
            rows = []
            for tr in child.findall(f"{W}tr"):
                cells = []
                for tc in tr.findall(f"{W}tc"):
                    cells.append(" ".join(inline_markdown(p, report, pictures).strip() for p in tc.findall(f"{W}p")).replace("|", r"\|"))
                rows.append(cells)
            if rows:
                width = max(len(row) for row in rows)
                rows = [row + [""] * (width - len(row)) for row in rows]
                table_lines = [
                    "| " + " | ".join(rows[0]) + " |",
                    "| " + " | ".join(["---"] * width) + " |",
                    *("| " + " | ".join(row) + " |" for row in rows[1:]),
                ]
                # Keep the rows within one output block.  The final join adds
                # blank lines only *around* the table, as required by GFM.
                output.append("\n".join(table_lines))
        elif tag in {"sectPr", "bookmarkStart", "bookmarkEnd"}:
            continue
        else:
            report.add("unsupported DOCX block", f"Unsupported Word block <w:{tag}> was skipped.")
    target.write_text("\n\n".join(output).strip() + "\n", encoding="utf-8")
    return report


GREEK = {
    "alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ", "epsilon": "ε", "theta": "θ", "lambda": "λ", "mu": "μ", "pi": "π", "rho": "ρ", "sigma": "σ", "tau": "τ", "phi": "φ", "omega": "ω",
    "Gamma": "Γ", "Delta": "Δ", "Theta": "Θ", "Lambda": "Λ", "Pi": "Π", "Sigma": "Σ", "Phi": "Φ", "Omega": "Ω",
}
OPERATORS = {"times": "×", "cdot": "·", "pm": "±", "le": "≤", "ge": "≥", "neq": "≠", "approx": "≈", "in": "∈", "partial": "∂", "nabla": "∇", "sum": "∑", "prod": "∏", "int": "∫", "infty": "∞", "rightarrow": "→", "to": "→", "leftarrow": "←"}
OPERATORS["propto"] = "∝"
OPERATORS.update({"leq": "≤", "geq": "≥", "ne": "≠"})


LATEX_ACCENTS = {
    "acute": ("\u0301", "acc"),
    "bar": ("\u0304", "acc"),
    "breve": ("\u0306", "acc"),
    "caron": ("\u030c", "acc"),
    "check": ("\u030c", "acc"),
    "circumflex": ("\u0302", "acc"),
    "ddot": ("\u0308", "acc"),
    "dot": ("\u0307", "acc"),
    "grave": ("\u0300", "acc"),
    "hat": ("\u0302", "acc"),
    "mathring": ("\u030a", "acc"),
    "overline": ("\u0304", "acc"),
    "ring": ("\u030a", "acc"),
    "tilde": ("\u0303", "acc"),
    "vec": ("\u20d7", "acc"),
    "underline": ("\u0332", "bar"),
    "widehat": ("\u0302", "acc"),
    "widetilde": ("\u0303", "acc"),
}


def _math_run(text: str, plain: bool = False) -> OxmlElement:
    run = OxmlElement("m:r")
    if plain:
        props = OxmlElement("m:rPr")
        style = OxmlElement("m:sty")
        style.set(qn("m:val"), "p")
        props.append(style)
        run.append(props)
    t = OxmlElement("m:t")
    t.text = text
    if text[:1].isspace() or text[-1:].isspace():
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    run.append(t)
    return run


def _container(tag: str, children: list[OxmlElement]) -> OxmlElement:
    node = OxmlElement(tag)
    for child in children:
        node.append(child)
    return node


def _omml_accent_node(body: list[OxmlElement], character: str) -> OxmlElement:
    node = OxmlElement("m:acc")
    properties = OxmlElement("m:accPr")
    accent = OxmlElement("m:chr")
    accent.set(qn("m:val"), character)
    properties.append(accent)
    node.append(properties)
    node.append(_container("m:e", body))
    return node


def _omml_bar_node(body: list[OxmlElement], position: str) -> OxmlElement:
    node = OxmlElement("m:bar")
    properties = OxmlElement("m:barPr")
    bar_position = OxmlElement("m:pos")
    bar_position.set(qn("m:val"), position)
    properties.append(bar_position)
    node.append(properties)
    node.append(_container("m:e", body))
    return node


class LatexToOmml:
    """Conservative parser for a useful LaTeX equation subset.

    It intentionally rejects unknown macros.  The caller then emits readable
    Unicode text, which is safer than manufacturing an incorrect equation.
    """

    def __init__(self, source: str):
        self.source, self.i = source.strip(), 0

    def parse(self) -> list[OxmlElement]:
        nodes = self._sequence(stop=None)
        if self.i != len(self.source):
            raise ValueError("unparsed formula suffix")
        return nodes

    def _sequence(self, stop: str | None) -> list[OxmlElement]:
        nodes: list[OxmlElement] = []
        while self.i < len(self.source) and (stop is None or self.source[self.i] != stop):
            if self.source[self.i].isspace():
                self.i += 1
                continue
            if self.source[self.i] in "_^":
                marker = self.source[self.i]
                self.i += 1
                value = self._group_or_atom()
                tag = "m:sSub" if marker == "_" else "m:sSup"
                scripted = OxmlElement(tag)
                scripted.append(_container("m:e", []))
                scripted.append(
                    _container("m:sub" if marker == "_" else "m:sup", self._plainify(value))
                )
                nodes.append(scripted)
                continue
            atom = self._atom()
            sub = sup = None
            while self.i < len(self.source) and self.source[self.i] in "_^":
                marker = self.source[self.i]
                self.i += 1
                value = self._group_or_atom()
                if marker == "_":
                    sub = value
                else:
                    sup = value
            if sub is not None and sup is not None:
                scripted = OxmlElement("m:sSubSup")
                scripted.append(_container("m:e", atom))
                scripted.append(_container("m:sub", self._plainify(sub)))
                scripted.append(_container("m:sup", self._plainify(sup)))
                nodes.append(scripted)
            elif sub is not None:
                scripted = OxmlElement("m:sSub")
                scripted.append(_container("m:e", atom))
                scripted.append(_container("m:sub", self._plainify(sub)))
                nodes.append(scripted)
            elif sup is not None:
                scripted = OxmlElement("m:sSup")
                scripted.append(_container("m:e", atom))
                scripted.append(_container("m:sup", self._plainify(sup)))
                nodes.append(scripted)
            else:
                nodes.extend(atom)
        if stop is not None:
            if self.i >= len(self.source) or self.source[self.i] != stop:
                raise ValueError(f"missing closing {stop}")
            self.i += 1
        return nodes

    def _plainify(self, nodes: list[OxmlElement]) -> list[OxmlElement]:
        for node in nodes:
            for run in node.iter():
                if etree.QName(run).localname == "r":
                    props = run.find(f"{M}rPr")
                    if props is None:
                        props = OxmlElement("m:rPr")
                        run.insert(0, props)
                    if props.find(f"{M}sty") is None:
                        style = OxmlElement("m:sty")
                        style.set(qn("m:val"), "p")
                        props.append(style)
        return nodes

    def _atom(self) -> list[OxmlElement]:
        if self.i >= len(self.source):
            raise ValueError("expected atom")
        char = self.source[self.i]
        if char == "{":
            self.i += 1
            return self._sequence("}")
        if char == "(":
            self.i += 1
            value = self._sequence(")")
            return [_math_run("(", True), *value, _math_run(")", True)]
        if char == "\\":
            return self._command()
        self.i += 1
        return [_math_run(char, plain=not char.isalpha())]

    def _group_or_atom(self) -> list[OxmlElement]:
        return self._atom()

    def _command(self) -> list[OxmlElement]:
        self.i += 1
        match = re.match(r"[A-Za-z]+", self.source[self.i:])
        if not match:
            if self.i >= len(self.source):
                raise ValueError("dangling backslash")
            char = self.source[self.i]
            self.i += 1
            if char in {",", ";", ":", "!", " "}:
                return [_math_run(" ", True)]
            return [_math_run(char, True)]
        name = match.group(0)
        self.i += len(name)
        if name == "frac":
            numerator, denominator = self._required_group(), self._required_group()
            fraction = OxmlElement("m:f")
            fraction.append(_container("m:num", numerator))
            fraction.append(_container("m:den", denominator))
            return [fraction]
        if name == "sqrt":
            body = self._required_group()
            radical = OxmlElement("m:rad")
            radical_properties = OxmlElement("m:radPr")
            degree_hide = OxmlElement("m:degHide")
            degree_hide.set(qn("m:val"), "1")
            radical_properties.append(degree_hide)
            radical.append(radical_properties)
            radical.append(_container("m:deg", []))
            radical.append(_container("m:e", body))
            return [radical]
        if name in LATEX_ACCENTS:
            body = self._required_group()
            character, node_type = LATEX_ACCENTS[name]
            if node_type == "bar":
                return [_omml_bar_node(body, "bot")]
            return [_omml_accent_node(body, character)]
        if name in {"mathrm", "text", "operatorname"}:
            body = self._required_group()
            return self._plainify(body)
        if name in GREEK:
            return [_math_run(GREEK[name])]
        if name in OPERATORS:
            return [_math_run(OPERATORS[name], True)]
        if name in {"sin", "cos", "tan", "log", "ln", "exp", "lim", "max", "min"}:
            return [_math_run(name, True)]
        if name in {"thinspace", "medspace", "thickspace", "negthinspace", "quad", "qquad"}:
            return [_math_run(" ", True)]
        if name in {"left", "right"}:
            return []
        raise ValueError(f"unsupported LaTex macro \\{name}")

    def _required_group(self) -> list[OxmlElement]:
        while self.i < len(self.source) and self.source[self.i].isspace():
            self.i += 1
        if self.i >= len(self.source) or self.source[self.i] != "{":
            raise ValueError("expected braced command argument")
        return self._atom()


def append_formula(paragraph, latex: str, display: bool, report: Report) -> None:
    try:
        nodes = LatexToOmml(latex).parse()
    except ValueError as error:
        paragraph.add_run(unicode_math(latex)).font.name = "Cambria Math"
        report.add("formula Unicode fallback", f"Formula {latex!r}: {error}")
        return
    math = OxmlElement("m:oMath")
    for node in nodes:
        math.append(node)
    if display:
        wrapper = OxmlElement("m:oMathPara")
        wrapper.append(math)
        paragraph._p.append(wrapper)
    else:
        paragraph._p.append(math)


def unicode_math(value: str) -> str:
    replacements = {rf"\{key}": symbol for key, symbol in {**GREEK, **OPERATORS}.items()}
    for needle, replacement in replacements.items():
        value = value.replace(needle, replacement)
    value = re.sub(r"\\(?:mathrm|text|operatorname)\{([^{}]*)\}", r"\1", value)
    value = re.sub(r"\\frac\{([^{}]*)\}\{([^{}]*)\}", r"(\1)/(\2)", value)
    value = re.sub(r"\\sqrt\{([^{}]*)\}", r"√(\1)", value)
    value = re.sub(r"\\[,;:! ]", " ", value)
    return value.replace("{", "").replace("}", "")


MATH_SPLIT = re.compile(r"(\$\$.*?\$\$|(?<!\\)\$(?!\$)(?:\\.|[^$\\])+?(?<!\\)\$)", re.DOTALL)
INLINE_MATH_TOKEN = re.compile(r"DOCX2MDMATH\d+END")
TEXT_SCRIPT = re.compile(
    r"(?<!\w)([^\W\d_])(?:_\{([^{}]+)\}|_([A-Za-z0-9∞])(?=\W|$)|\^\(([^()\n]+)\)|\^\{([^{}]+)\})"
)


def protect_inline_math(value: str) -> tuple[str, dict[str, str]]:
    protected: dict[str, str] = {}

    def replace(match: re.Match[str]) -> str:
        token = f"DOCX2MDMATH{len(protected)}END"
        protected[token] = match.group(0)
        return token

    return MATH_SPLIT.sub(replace, value), protected


def canonical_text_scripts(value: str) -> str:
    pieces: list[str] = []
    cursor = 0
    for match in TEXT_SCRIPT.finditer(value):
        pieces.append(value[cursor : match.start()])
        pieces.append(match.group(1))
        subscript = match.group(2) or match.group(3)
        if subscript is not None:
            pieces.append(f"<sub>{subscript}</sub>")
        else:
            pieces.append(f"<sup>{match.group(4) or match.group(5)}</sup>")
        cursor = match.end()
    pieces.append(value[cursor:])
    return "".join(pieces)


def _add_text_with_scripts(paragraph, value: str) -> None:
    cursor = 0
    for match in TEXT_SCRIPT.finditer(value):
        if match.start() > cursor:
            paragraph.add_run(value[cursor : match.start()])
        paragraph.add_run(match.group(1))
        subscript = match.group(2) or match.group(3)
        run = paragraph.add_run(subscript or match.group(4) or match.group(5))
        if subscript is not None:
            run.font.subscript = True
        else:
            run.font.superscript = True
        cursor = match.end()
    if cursor < len(value):
        paragraph.add_run(value[cursor:])


def add_inline(
    paragraph,
    content: str,
    report: Report,
    protected_math: dict[str, str] | None = None,
) -> None:
    def append_part(part: str) -> None:
        if not part:
            return
        if part.startswith("$$") and part.endswith("$$"):
            append_formula(paragraph, part[2:-2].strip(), False, report)
        elif part.startswith("$") and part.endswith("$"):
            append_formula(paragraph, part[1:-1].strip(), False, report)
        else:
            _add_text_with_scripts(paragraph, part.replace("\\$", "$"))

    if not protected_math:
        for part in MATH_SPLIT.split(content):
            append_part(part)
        return
    cursor = 0
    for match in INLINE_MATH_TOKEN.finditer(content):
        append_part(content[cursor : match.start()])
        append_part(protected_math.get(match.group(0), match.group(0)))
        cursor = match.end()
    append_part(content[cursor:])


def image_alt_text(children: list[Token] | None) -> str:
    parts: list[str] = []
    for child in children or []:
        if child.type in {"text", "text_special", "code_inline"}:
            parts.append(child.content)
        elif child.type in {"softbreak", "hardbreak"}:
            parts.append(" ")
        elif child.type == "image":
            parts.append(image_alt_text(child.children))
    return "".join(parts)


def read_emf_companion(path: Path, preview: bytes) -> tuple[bytes, tuple[int, int]]:
    metadata = path.with_suffix(".json").read_bytes()
    if path.stem != f"emf-{sha256(metadata).hexdigest()}":
        raise ValueError("EMF preview metadata has changed")
    record = json.loads(metadata)
    if not isinstance(record, dict) or record.get("preview_sha256") != sha256(preview).hexdigest():
        raise ValueError("the PNG preview has changed")
    original_hash = record.get("original_sha256")
    dimensions = record.get("display_emu")
    if (not isinstance(original_hash, str) or not re.fullmatch(r"[0-9a-f]{64}", original_hash)
            or not isinstance(dimensions, list) or len(dimensions) != 2
            or any(type(value) is not int or value <= 0 for value in dimensions)):
        raise ValueError("invalid EMF preview metadata")
    original = path.with_name(f"image-{original_hash}.emf").read_bytes()
    if sha256(original).hexdigest() != original_hash:
        raise ValueError("the original EMF has changed")
    emf_dimensions(original)
    return original, (dimensions[0], dimensions[1])


def insert_emf_picture(paragraph, data: bytes, dimensions: tuple[int, int], max_width: int) -> CT_Inline:
    # python-docx does not parse EMF. Use a native OOXML image part and DrawingML picture.
    partname = PackURI(f"/word/media/image-{sha256(data).hexdigest()}.emf")
    pictures = paragraph.part.package.image_parts
    part = next((picture for picture in pictures if picture.partname == partname), None)
    if part is None:
        part = ImagePart(partname, CT.X_EMF, data)
        pictures.append(part)
    rel_id = paragraph.part.relate_to(part, RT.IMAGE)
    native_width, native_height = dimensions
    width = min(native_width, max_width)
    height = max(1, round(native_height * width / native_width))
    inline = CT_Inline.new_pic_inline(paragraph.part.next_id, rel_id, part.filename, Emu(width), Emu(height))
    paragraph.add_run()._r.add_drawing(inline)
    return inline


def insert_markdown_picture(paragraph, source: str, alt: str, directory: Path, max_width: int, report: Report) -> None:
    url = urlsplit(source)
    path = unquote(url.path)
    # A drive-letter path on Windows also has a scheme according to urlsplit.
    if len(url.scheme) == 1 and Path(f"{url.scheme}:{path}").is_absolute():
        path = f"{url.scheme}:{path}"
    elif url.scheme or url.netloc:
        raise ValueError("only local image paths are supported")
    if path.replace("\\", "/").startswith("//"):
        raise ValueError("network image paths are not supported")
    if not path:
        raise ValueError("missing image path")
    file = directory / path
    data = file.read_bytes()
    inline = None
    if file.suffix.lower() == ".emf" or data[40:44] == b" EMF":
        inline = insert_emf_picture(paragraph, data, emf_dimensions(data), max_width)
    elif EMF_PREVIEW_NAME.fullmatch(file.name):
        try:
            original, dimensions = read_emf_companion(file, data)
        except (OSError, ValueError) as error:
            report.add("EMF previews used in Word", f"Markdown image {source}: {error}")
        else:
            inline = insert_emf_picture(paragraph, original, dimensions, max_width)
    if inline is None:
        image = read_picture(data)
        width, height = image.scaled_dimensions(min(image.width, max_width))
        inline = paragraph.add_run().add_picture(BytesIO(image.blob), width, max(1, height))._inline
    if alt:
        inline.docPr.set("descr", alt)


def _set_run_highlight(run, color: str | None) -> None:
    properties = run._r.get_or_add_rPr()
    existing = properties.find(qn("w:highlight"))
    if existing is not None:
        properties.remove(existing)
    if color:
        highlight = OxmlElement("w:highlight")
        highlight.set(qn("w:val"), color)
        properties.append(highlight)


def _format_run(run, *, bold: bool, italic: bool, highlight: str | None, vertical: str | None) -> None:
    run.bold = bold or None
    run.italic = italic or None
    if vertical == "subscript":
        run.font.subscript = True
    elif vertical == "superscript":
        run.font.superscript = True
    _set_run_highlight(run, highlight)


def add_markdown_inline(
    paragraph,
    children: list[Token] | None,
    report: Report,
    protected_math: dict[str, str],
    *,
    image_directory: Path,
    image_width: int,
) -> None:
    children = children or []
    state: dict[str, bool | str | None] = {
        "bold": False,
        "italic": False,
        "highlight": None,
        "vertical": None,
    }
    highlight_stack: list[str | None] = []
    vertical_stack: list[str | None] = []
    shorthand_markers = sum(
        len(re.findall(r"(?<!\\)==", child.content))
        for child in children
        if child.type == "text"
    )
    shorthand_enabled = shorthand_markers >= 2 and shorthand_markers % 2 == 0
    shorthand_highlight = False

    def append_text(value: str, override_highlight: str | None = None) -> None:
        if not value:
            return
        start = len(paragraph.runs)
        add_inline(
            paragraph,
            value.replace("\n", " ").replace(r"\==", "=="),
            report,
            protected_math,
        )
        highlight = override_highlight if override_highlight is not None else state["highlight"]
        for run in paragraph.runs[start:]:
            _format_run(
                run,
                bold=bool(state["bold"]),
                italic=bool(state["italic"]),
                highlight=highlight if isinstance(highlight, str) else None,
                vertical=state["vertical"] if isinstance(state["vertical"], str) else None,
            )

    for child in children:
        if child.type == "text":
            if shorthand_enabled:
                pieces = re.split(r"(?<!\\)==", child.content)
                for index, piece in enumerate(pieces):
                    append_text(piece, "yellow" if shorthand_highlight else None)
                    if index < len(pieces) - 1:
                        shorthand_highlight = not shorthand_highlight
            else:
                append_text(child.content)
        elif child.type == "code_inline":
            run = paragraph.add_run(child.content)
            run.font.name = "Consolas"
            _format_run(
                run,
                bold=bool(state["bold"]),
                italic=bool(state["italic"]),
                highlight="yellow" if shorthand_highlight else (state["highlight"] if isinstance(state["highlight"], str) else None),
                vertical=state["vertical"] if isinstance(state["vertical"], str) else None,
            )
        elif child.type in {"softbreak", "hardbreak"}:
            append_text(" ", "yellow" if shorthand_highlight else None)
        elif child.type == "image":
            source = INLINE_MATH_TOKEN.sub(
                lambda match: protected_math.get(match[0], match[0]), child.attrGet("src") or ""
            )
            alt = INLINE_MATH_TOKEN.sub(
                lambda match: protected_math.get(match[0], match[0]), image_alt_text(child.children)
            )
            try:
                insert_markdown_picture(paragraph, source, alt, image_directory, image_width, report)
            except (OSError, ValueError) as error:
                paragraph.add_run(f"[Image omitted ({source})]")
                report.add("images omitted", f"Markdown image {source or '(empty path)'}: {error}")
        elif child.type == "strong_open":
            state["bold"] = True
        elif child.type == "strong_close":
            state["bold"] = False
        elif child.type == "em_open":
            state["italic"] = True
        elif child.type == "em_close":
            state["italic"] = False
        elif child.type == "html_inline":
            tag = _html_tag(child.content)
            if tag is None:
                continue
            closing, name, attributes = tag
            if name in {"mark", "span"}:
                if closing:
                    if highlight_stack:
                        state["highlight"] = highlight_stack.pop()
                else:
                    previous = state["highlight"] if isinstance(state["highlight"], str) else None
                    highlight_stack.append(previous)
                    default = "yellow" if name == "mark" else previous
                    state["highlight"] = _html_highlight(attributes, default)
            elif name in {"sub", "sup"}:
                if closing:
                    if vertical_stack:
                        state["vertical"] = vertical_stack.pop()
                else:
                    previous = state["vertical"] if isinstance(state["vertical"], str) else None
                    vertical_stack.append(previous)
                    state["vertical"] = "subscript" if name == "sub" else "superscript"
        elif child.type in {"link_open", "link_close"}:
            continue


def _configure_docx_styles(doc: Document) -> None:
    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.top_margin = Inches(1)
    section.right_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.header_distance = Inches(0.492)
    section.footer_distance = Inches(0.492)

    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(11)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.25

    heading_tokens = {
        "Heading 1": (16, "2E74B5", 18, 10),
        "Heading 2": (13, "2E74B5", 14, 7),
        "Heading 3": (12, "1F4D78", 10, 5),
    }
    for name, (size, color, before, after) in heading_tokens.items():
        style = doc.styles[name]
        style.font.name = "Calibri"
        style.font.size = Pt(size)
        style.font.color.rgb = RGBColor.from_string(color)
        style.paragraph_format.space_before = Pt(before)
        style.paragraph_format.space_after = Pt(after)
        style.paragraph_format.line_spacing = 1.25

    for name in ("List Bullet", "List Number"):
        style = doc.styles[name]
        style.font.name = "Calibri"
        style.font.size = Pt(11)
        style.paragraph_format.left_indent = Inches(0.375)
        style.paragraph_format.first_line_indent = Inches(-0.188)
        style.paragraph_format.space_after = Pt(4)
        style.paragraph_format.line_spacing = 1.25


def _set_table_geometry(table) -> None:
    width = 9360
    column_count = len(table.columns)
    base, remainder = divmod(width, column_count)
    widths = [base + (1 if index < remainder else 0) for index in range(column_count)]
    table.autofit = False

    table_properties = table._tbl.tblPr
    table_width = table_properties.find(qn("w:tblW"))
    if table_width is None:
        table_width = OxmlElement("w:tblW")
        table_properties.insert(0, table_width)
    table_width.set(qn("w:type"), "dxa")
    table_width.set(qn("w:w"), str(width))

    table_indent = table_properties.find(qn("w:tblInd"))
    if table_indent is None:
        table_indent = OxmlElement("w:tblInd")
        table_properties.append(table_indent)
    table_indent.set(qn("w:type"), "dxa")
    table_indent.set(qn("w:w"), "120")

    layout = table_properties.find(qn("w:tblLayout"))
    if layout is None:
        layout = OxmlElement("w:tblLayout")
        table_properties.append(layout)
    layout.set(qn("w:type"), "fixed")

    cell_margins = table_properties.find(qn("w:tblCellMar"))
    if cell_margins is None:
        cell_margins = OxmlElement("w:tblCellMar")
        table_properties.append(cell_margins)
    for side, value in (("top", 80), ("bottom", 80), ("start", TABLE_SIDE_MARGIN_TWIPS), ("end", TABLE_SIDE_MARGIN_TWIPS)):
        margin = cell_margins.find(qn(f"w:{side}"))
        if margin is None:
            margin = OxmlElement(f"w:{side}")
            cell_margins.append(margin)
        margin.set(qn("w:w"), str(value))
        margin.set(qn("w:type"), "dxa")

    grid = table._tbl.tblGrid
    for child in list(grid):
        grid.remove(child)
    for value in widths:
        column = OxmlElement("w:gridCol")
        column.set(qn("w:w"), str(value))
        grid.append(column)

    for row_index, row in enumerate(table.rows):
        if row_index == 0:
            row_properties = row._tr.get_or_add_trPr()
            header = OxmlElement("w:tblHeader")
            header.set(qn("w:val"), "true")
            row_properties.append(header)
        for column_index, cell in enumerate(row.cells):
            cell_properties = cell._tc.get_or_add_tcPr()
            cell_width = cell_properties.find(qn("w:tcW"))
            if cell_width is None:
                cell_width = OxmlElement("w:tcW")
                cell_properties.insert(0, cell_width)
            cell_width.set(qn("w:type"), "dxa")
            cell_width.set(qn("w:w"), str(widths[column_index]))
            if row_index == 0:
                shading = OxmlElement("w:shd")
                shading.set(qn("w:fill"), "E8EEF5")
                cell_properties.append(shading)


def convert_md_to_docx(source: Path, target: Path) -> Report:
    report = Report()
    markdown = source.read_text(encoding="utf-8")
    # CommonMark does not define LaTeX \[...\] or \(...\) delimiters and
    # otherwise consumes their backslashes as escapes. Normalize both forms
    # before parsing so equations remain native OMML, including inside tables.
    markdown = re.sub(
        r"(?ms)^\\\[\s*\n(.*?)\n\\\]\s*$",
        lambda match: "```math\n" + match.group(1).strip() + "\n```",
        markdown,
    )
    markdown = re.sub(
        r"(?s)(?<!\\)\\\((.+?)(?<!\\)\\\)",
        lambda match: "$" + match.group(1) + "$",
        markdown,
    )
    # Backslash punctuation is consumed by CommonMark before the converter's
    # math parser sees it. Protect TeX spacing commands with letter-only names.
    markdown = MATH_SPLIT.sub(
        lambda match: re.sub(
            r"\\([,;:!])",
            lambda spacing: {
                ",": r"\thinspace ",
                ";": r"\thickspace ",
                ":": r"\medspace ",
                "!": r"\negthinspace ",
            }[spacing.group(1)],
            match.group(0),
        ),
        markdown,
    )
    markdown, protected_math = protect_inline_math(markdown)
    tokens = MarkdownIt("commonmark", {"breaks": False}).enable("table").parse(markdown)
    doc = Document()
    _configure_docx_styles(doc)
    section = doc.sections[0]
    page_text_width = section.page_width - section.left_margin - section.right_margin
    i = 0
    list_style: str | None = None
    while i < len(tokens):
        token = tokens[i]
        if token.type == "heading_open":
            level = int(token.tag[1])
            inline = tokens[i + 1]
            paragraph = doc.add_paragraph(style=f"Heading {min(level, 3)}")
            add_markdown_inline(
                paragraph, inline.children, report, protected_math,
                image_directory=source.parent, image_width=page_text_width,
            )
            i += 3
            continue
        if token.type == "paragraph_open":
            inline = tokens[i + 1]
            paragraph = doc.add_paragraph(style=list_style) if list_style else doc.add_paragraph()
            add_markdown_inline(
                paragraph, inline.children, report, protected_math,
                image_directory=source.parent, image_width=page_text_width,
            )
            i += 3
            continue
        if token.type == "bullet_list_open":
            list_style = "List Bullet"
        elif token.type == "ordered_list_open":
            list_style = "List Number"
        elif token.type in {"bullet_list_close", "ordered_list_close"}:
            list_style = None
        elif token.type == "fence":
            paragraph = doc.add_paragraph()
            if token.info.strip().lower() in {"math", "latex", "tex"}:
                append_formula(paragraph, token.content.strip(), True, report)
            else:
                run = paragraph.add_run(token.content.rstrip("\n"))
                run.font.name = "Consolas"
        elif token.type == "blockquote_open":
            list_style = "Quote"
        elif token.type == "blockquote_close":
            list_style = None
        elif token.type == "table_open":
            end = next(j for j in range(i, len(tokens)) if tokens[j].type == "table_close")
            rows: list[list[Token]] = []
            current: list[Token] | None = None
            for table_token in tokens[i:end]:
                if table_token.type == "tr_open":
                    current = []
                elif table_token.type == "inline" and current is not None:
                    current.append(table_token)
                elif table_token.type == "tr_close" and current is not None:
                    rows.append(current)
            if rows:
                width = max(len(row) for row in rows)
                table = doc.add_table(rows=len(rows), cols=width)
                table.style = "Table Grid"
                _set_table_geometry(table)
                for row_idx, row in enumerate(rows):
                    for col_idx, inline in enumerate(row):
                        cell = table.cell(row_idx, col_idx)
                        cell_text_width = max(1, cell.width - 2 * Twips(TABLE_SIDE_MARGIN_TWIPS))
                        add_markdown_inline(
                            cell.paragraphs[0], inline.children, report, protected_math,
                            image_directory=source.parent, image_width=cell_text_width,
                        )
            i = end + 1
            continue
        i += 1
    doc.save(target)
    return report


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "paths",
        nargs="+",
        type=Path,
        metavar="INPUT [OUTPUT]",
        help="input file, optionally followed by an output file; prefix with to-md or to-docx to force a direction",
    )
    args = parser.parse_args()
    raw_paths = args.paths
    command = None
    if str(raw_paths[0]) in {"to-md", "to-docx"}:
        command = str(raw_paths.pop(0))
    if not raw_paths:
        parser.error("provide an input file after the conversion direction")
    if len(raw_paths) > 2:
        parser.error("provide one input file and, optionally, one output file")
    source = raw_paths[0]
    if not source.is_file():
        parser.error(f"input file does not exist: {source}")
    if command is None:
        suffix = source.suffix.lower()
        if suffix == ".docx":
            command = "to-md"
        elif suffix in {".md", ".markdown"}:
            command = "to-docx"
        else:
            parser.error("cannot infer direction; use to-md or to-docx for this file type")
    target = raw_paths[1] if len(raw_paths) == 2 else source.with_suffix(".md" if command == "to-md" else ".docx")
    if source.resolve() == target.resolve():
        parser.error("input and output paths must be different")
    if command == "to-md":
        report = convert_docx_to_md(source, target)
    else:
        report = convert_md_to_docx(source, target)
    print(f"Wrote {target}")
    report.print()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
