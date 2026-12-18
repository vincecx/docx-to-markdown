# DOCX ↔ Markdown converter

`docx2md.py` is a loss-aware converter for technical manuscripts. It is
deliberately optimized for readable Markdown and editable Word equations, not
pixel-identical layout restoration.

## Install

```bash
uv sync
```

## Use

```bash
# The direction and same-name output are inferred from the input suffix.
uv run python docx2md.py example_docx.docx  # writes example_docx.md
uv run python docx2md.py example_md.md      # writes example_md.docx

# An explicit direction and/or destination remains available.
uv run python docx2md.py to-md example_docx.docx example_docx.md
uv run python docx2md.py to-docx example_md.md example_md.docx
```

The script reports every Markdown formula that it could not safely express as
a native Word equation. Such a formula is written as Cambria Math Unicode text
instead of silently changing its meaning.

## Images

- DOCX → Markdown copies embedded PNG and JPEG pictures from the document body
  to a sibling `<output-name>.assets/` directory and links to them with
  `![alt](relative/path)`. Keep the directory with the Markdown file when sharing
  it. Repeated images share a file, and floating pictures appear at their anchors.
- Markdown → DOCX embeds local PNG and JPEG images from standard Markdown image
  syntax. Relative paths are evaluated from the source Markdown file. Images
  that exceed the text or table cell width are scaled proportionally, and the
  output DOCX contains the image data.
- Alternative text is preserved in both directions. Captions remain ordinary
  text. Markdown uses the image's intrinsic size, with exact Word display sizes,
  cropping, and text wrapping outside the supported round trip.
- A missing, unreadable, or unsupported picture produces an image placeholder
  and a conversion report entry. Remote images are outside the supported scope.

## Reversible inline formatting

- Word highlight colors preserve their original Word name and also include
  portable preview CSS, for example `<mark data-color="green"
  style="background-color: #90EE90">...</mark>`. Markdown input also accepts
  `==yellow==`, plain `<mark>...</mark>`, and
  `<span style="background-color:...">...</span>`.
- Plain-text subscripts and superscripts are written as `<sub>...</sub>` and
  `<sup>...</sup>`. Compact scientific input such as `Λ_w` and `m^(-1)` is also
  recognized when creating a DOCX.
- Both `$...$` and `\(...\)` create native inline Word equations. These forms
  work in table cells as well as ordinary paragraphs.

## Intentional fidelity limits

- DOCX comments, tracked changes, headers/footers, page layout, text boxes,
  and EndNote field metadata are not preserved. EndNote citations retain only
  their visible text.
- DOCX-to-Markdown converts common Word equation constructs (fractions,
  roots, scripts, limits, delimiters, matrices, accents and n-ary operators)
  to LaTeX-like Markdown. Accents on one plain character use Unicode combining
  marks; accents on multi-character or structured expressions use LaTeX such
  as `\tilde{xy}` or `\bar{x_{i}}`. Unrecognized OMML is emitted as a clearly
  marked Unicode-math fallback and counted in the conversion report.
- Markdown-to-DOCX natively supports normal symbols, Greek commands,
  `\\frac`, `\\sqrt`, `\\mathrm`, `\\text`, subscripts, superscripts, and
  parenthesized/braced grouping, plus common accent commands such as
  `\\tilde`, `\\dot`, `\\bar`, and `\\underline`. Other LaTeX macros fall back
  to Unicode text.
- Source line wrapping and Markdown hard breaks do not become Word manual line
  breaks; Markdown paragraphs remain Word paragraphs.
