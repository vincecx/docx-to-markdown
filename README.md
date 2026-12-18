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

DOCX → Markdown exports embedded PNG, JPEG, and EMF pictures from the document
body to a sibling `<output-name>.assets/` directory. Markdown uses standard
`![alt](relative/path)` links. Repeated pictures share assets, and floating
pictures appear at their anchors.

On Windows, each exported EMF has a **300 dpi PNG preview** rendered with GDI+
at its Word display size. The Markdown link points to the PNG. The assets
directory holds the original `.emf`, the preview, and a JSON file that links the
pair. Keep the entire directory with the Markdown file to preserve the EMF
round trip. When preview generation is unavailable or fails, Markdown links
directly to the original EMF and the conversion report explains the fallback.

Markdown → DOCX embeds local PNG, JPEG, and EMF files. Relative paths are
resolved from the source Markdown file. For an EMF preview with matching
metadata and original files, the script embeds the original EMF using its
recorded display size. If the PNG has been replaced or the original or its
metadata is missing or altered, the script embeds the PNG and reports the
fallback. Images wider than the paragraph or table cell are scaled proportionally.

Both directions preserve alternative text, and captions remain ordinary text.
Word cropping and text wrapping are outside the round trip. Missing, unreadable,
or unsupported images result in placeholders and conversion report entries.
Image links accept local files.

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
