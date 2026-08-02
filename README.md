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
uv run python docx2md.py LP.docx       # writes LP.md
uv run python docx2md.py ANALYSIS.md   # writes ANALYSIS.docx

# An explicit direction and/or destination remains available.
uv run python docx2md.py to-md LP.docx LP.md
uv run python docx2md.py to-docx ANALYSIS.md ANALYSIS.docx
```

The script reports every Markdown formula that it could not safely express as
a native Word equation. Such a formula is written as Cambria Math Unicode text
instead of silently changing its meaning.

## Intentional fidelity limits

- Images are never copied. DOCX images become `[Image omitted]`; Markdown
  images become `[Image omitted (image-path)]`. Captions remain ordinary text.
- DOCX comments, tracked changes, headers/footers, page layout, text boxes,
  and EndNote field metadata are not preserved. EndNote citations retain only
  their visible text.
- DOCX-to-Markdown converts common Word equation constructs (fractions,
  roots, scripts, limits, delimiters, matrices, accents and n-ary operators)
  to LaTeX-like Markdown. Unrecognized OMML is emitted as a clearly marked
  Unicode-math fallback and counted in the conversion report.
- Markdown-to-DOCX natively supports normal symbols, Greek commands,
  `\\frac`, `\\sqrt`, `\\mathrm`, `\\text`, subscripts, superscripts, and
  parenthesized/braced grouping. Other LaTeX macros fall back to Unicode text.
- Source line wrapping and Markdown hard breaks do not become Word manual line
  breaks; Markdown paragraphs remain Word paragraphs.
