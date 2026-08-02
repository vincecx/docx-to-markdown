#!/usr/bin/env python3
"""Convert technical manuscripts between DOCX and Markdown without images.

The implementation uses OOXML where python-docx has no high-level API, notably
for extracting Word equations and inserting native OMML equations.
"""

from __future__ import annotations

import argparse
import re
import sys
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path
from zipfile import ZipFile

# The parser is intentionally installed with `uv pip --target .deps` so this
# script continues to use the desktop app's authoritative document runtime.
LOCAL_DEPS = Path(__file__).with_name(".deps")
if LOCAL_DEPS.is_dir():
    sys.path.insert(0, str(LOCAL_DEPS))

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml import etree
from markdown_it import MarkdownIt


W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
NS = {"w": W[1:-1], "m": M[1:-1], "a": A[1:-1], "wp": WP[1:-1]}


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


def latex_escape_text(value: str) -> str:
    return value.replace("\\", r"\textbackslash{}").replace("{", r"\{").replace("}", r"\}")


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
            return rf"\sqrt[{self.convert(degree)}]{{{inside}}}" if degree is not None else rf"\sqrt{{{inside}}}"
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
        if name in {"bar", "acc", "groupChr", "box", "borderBox", "phant"}:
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


def inline_markdown(node: etree._Element, report: Report) -> str:
    pieces: list[str] = []
    converter = OmmlToLatex(report)

    pending_value: list[str] = []
    pending_style: tuple[bool, bool] | None = None

    def flush_text() -> None:
        nonlocal pending_style
        if pending_style is not None and pending_value:
            pieces.append(apply_markdown_emphasis("".join(pending_value), *pending_style))
        pending_value.clear()
        pending_style = None

    for child in node:
        tag = etree.QName(child).localname
        if tag == "r":
            parts: list[str] = []
            for run_child in child:
                run_tag = etree.QName(run_child).localname
                if run_tag == "t":
                    parts.append(run_child.text or "")
                elif run_tag in {"tab", "br", "cr"}:
                    parts.append(" ")
                elif run_tag == "drawing":
                    parts.append(image_placeholder())
                    report.add("images omitted")
            value = "".join(parts)
            if not value:
                continue
            rpr = child.find(f"{W}rPr")
            bold = rpr is not None and rpr.find(f"{W}b") is not None
            italic = rpr is not None and rpr.find(f"{W}i") is not None
            style = (bold, italic)
            if pending_style is not None and pending_style != style:
                flush_text()
            pending_style = style
            pending_value.append(value)
        elif tag == "hyperlink":
            flush_text()
            pieces.append(inline_markdown(child, report))
        elif tag == "oMath":
            flush_text()
            pieces.append(f"${converter.convert(child)}$")
        elif tag == "oMathPara":
            flush_text()
            pieces.append(display_math_markdown(child, converter))
        elif tag == "drawing":
            flush_text()
            pieces.append(image_placeholder())
            report.add("images omitted")
        elif tag in {"bookmarkStart", "bookmarkEnd", "proofErr", "fldChar", "instrText", "commentRangeStart", "commentRangeEnd"}:
            continue
        else:
            flush_text()
            pieces.append(inline_markdown(child, report))
    flush_text()
    return "".join(pieces)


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


def apply_markdown_emphasis(value: str, bold: bool, italic: bool) -> str:
    """Keep whitespace outside Markdown emphasis delimiters.

    Word commonly stores a space at the start of an italic run. Wrapping that
    space in `*…*` creates malformed Markdown such as `diameter* D*0`.
    """
    leading = value[: len(value) - len(value.lstrip())]
    trailing = value[len(value.rstrip()) :]
    core = value.strip()
    if not core:
        return value
    if bold and italic:
        # Adjacent bold and bold-italic Word runs otherwise concatenate into
        # ambiguous star sequences such as `***c*****p**` in table headers.
        core = f"<strong><em>{core}</em></strong>"
    elif bold:
        core = f"**{core}**"
    elif italic:
        core = f"*{core}*"
    return leading + core + trailing


def heading_text(value: str) -> str:
    """Headings already carry emphasis semantically, so avoid redundant markers."""
    return value.replace("**", "").replace("*", "")


def image_placeholder() -> str:
    return "[Image omitted]"


def convert_docx_to_md(source: Path, target: Path) -> Report:
    report = Report()
    with ZipFile(source) as archive:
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
            text = inline_markdown(child, report).strip()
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
                    cells.append(" ".join(inline_markdown(p, report).strip() for p in tc.findall(f"{W}p")).replace("|", r"\|"))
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
    run.append(t)
    return run


def _container(tag: str, children: list[OxmlElement]) -> OxmlElement:
    node = OxmlElement(tag)
    for child in children:
        node.append(child)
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
            radical.append(_container("m:deg", []))
            radical.append(_container("m:e", body))
            return [radical]
        if name in {"mathrm", "text", "operatorname"}:
            body = self._required_group()
            return self._plainify(body)
        if name in GREEK:
            return [_math_run(GREEK[name])]
        if name in OPERATORS:
            return [_math_run(OPERATORS[name], True)]
        if name in {"sin", "cos", "tan", "log", "ln", "exp", "lim", "max", "min"}:
            return [_math_run(name, True)]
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
    return value.replace("{", "").replace("}", "")


MATH_SPLIT = re.compile(r"(\$\$.*?\$\$|(?<!\\)\$(?!\$)(?:\\.|[^$\\])+?(?<!\\)\$)", re.DOTALL)


def add_inline(paragraph, content: str, report: Report) -> None:
    for part in MATH_SPLIT.split(content):
        if not part:
            continue
        if part.startswith("$$") and part.endswith("$$"):
            append_formula(paragraph, part[2:-2].strip(), False, report)
        elif part.startswith("$") and part.endswith("$"):
            append_formula(paragraph, part[1:-1].strip(), False, report)
        else:
            paragraph.add_run(part.replace("\\$", "$"))


def add_inline_children(paragraph, children, report: Report) -> None:
    for child in children or []:
        if child.type == "text":
            add_inline(paragraph, child.content.replace("\n", " "), report)
        elif child.type == "code_inline":
            run = paragraph.add_run(child.content)
            run.font.name = "Consolas"
        elif child.type == "softbreak" or child.type == "hardbreak":
            paragraph.add_run(" ")
        elif child.type == "image":
            paragraph.add_run(markdown_image_placeholder(child))
            report.add("images omitted")
        elif child.type in {"em", "strong"}:
            # markdown-it represents the delimiters as tokens, so recurse through
            # a small state machine below instead of treating them as literal text.
            continue


def add_markdown_inline(paragraph, children, report: Report) -> None:
    bold = italic = False
    for child in children or []:
        if child.type == "text":
            start = len(paragraph.runs)
            add_inline(paragraph, child.content.replace("\n", " "), report)
            for run in paragraph.runs[start:]:
                run.bold, run.italic = bold or None, italic or None
        elif child.type == "code_inline":
            run = paragraph.add_run(child.content)
            run.font.name = "Consolas"
        elif child.type in {"softbreak", "hardbreak"}:
            paragraph.add_run(" ")
        elif child.type == "image":
            paragraph.add_run(markdown_image_placeholder(child))
            report.add("images omitted")
        elif child.type == "strong_open":
            bold = True
        elif child.type == "strong_close":
            bold = False
        elif child.type == "em_open":
            italic = True
        elif child.type == "em_close":
            italic = False
        elif child.type in {"link_open", "link_close"}:
            continue


def set_cell_text(cell, content: str, report: Report) -> None:
    cell.text = ""
    inline = MarkdownIt("commonmark").parseInline(content)[0]
    add_markdown_inline(cell.paragraphs[0], inline.children, report)


def markdown_image_placeholder(token) -> str:
    """Emit only the image source path; never inspect metadata or content."""
    return f"[Image omitted ({token.attrGet('src') or ''})]"


def convert_md_to_docx(source: Path, target: Path) -> Report:
    report = Report()
    markdown = source.read_text(encoding="utf-8")
    # CommonMark does not define LaTex display delimiters.  Normalize them to
    # fenced math before parsing, while leaving ordinary backslashes untouched.
    markdown = re.sub(
        r"(?ms)^\\\[\s*\n(.*?)\n\\\]\s*$",
        lambda match: "```math\n" + match.group(1).strip() + "\n```",
        markdown,
    )
    tokens = MarkdownIt("commonmark", {"breaks": False}).enable("table").parse(markdown)
    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name, normal.font.size = "Calibri", None
    for name, size in [("Heading 1", 16), ("Heading 2", 14), ("Heading 3", 12)]:
        doc.styles[name].font.name = "Calibri"
        doc.styles[name].font.size = None
    i = 0
    list_style: str | None = None
    while i < len(tokens):
        token = tokens[i]
        if token.type == "heading_open":
            level = int(token.tag[1])
            inline = tokens[i + 1]
            paragraph = doc.add_paragraph(style=f"Heading {min(level, 3)}")
            add_markdown_inline(paragraph, inline.children, report)
            i += 3
            continue
        if token.type == "paragraph_open":
            inline = tokens[i + 1]
            paragraph = doc.add_paragraph(style=list_style) if list_style else doc.add_paragraph()
            add_markdown_inline(paragraph, inline.children, report)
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
            rows: list[list[str]] = []
            current: list[str] | None = None
            for table_token in tokens[i:end]:
                if table_token.type == "tr_open":
                    current = []
                elif table_token.type == "inline" and current is not None:
                    current.append(table_token.content)
                elif table_token.type == "tr_close" and current is not None:
                    rows.append(current)
            if rows:
                width = max(len(row) for row in rows)
                table = doc.add_table(rows=len(rows), cols=width)
                table.style = "Table Grid"
                for row_idx, row in enumerate(rows):
                    for col_idx in range(width):
                        set_cell_text(table.cell(row_idx, col_idx), row[col_idx] if col_idx < len(row) else "", report)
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
