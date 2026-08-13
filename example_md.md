# DOCX and Markdown conversion example

This document is a compact example covering structure, inline styling,
tables, images, and Word-native equations.

## Text formatting and structure

This paragraph contains **bold text**, *italic text*, `inline code`, a
[reference link](https://example.com/reference), and a yellow highlight using
==the Markdown shorthand==. It also contains
<mark data-color="green">a named green highlight</mark> and
<span style="background-color: #D9EAD3">a CSS green highlight</span>.

### Lists

- A bullet item with a subscript, $T_{s}$.
- A bullet item with a superscript, $m^{2}$.

1. An ordered item with an inline fraction, $\frac{a}{b}$.
2. An ordered item with a square root, $\sqrt{x}$.

## Equation coverage

Single-character accents should use Unicode combining marks in the Markdown
output: $\tilde{w}_{i}$, $\dot{m}_{vap}$, $\bar{q}_{in}$, $\acute{x}$,
$\hat{p}$, and $\ddot{T}$.

Accents on more than one character should remain explicit LaTeX: $\tilde{xy}$,
$\bar{P_{v}}$, $\underline{ab}$, and $\widetilde{x+y}$.

Structured expressions should also remain LaTeX: $\dot{\frac{a}{b}}$,
$\tilde{x_{g}}$, $\bar{x+y}$, and
$\frac{\tilde{w}_{i}}{\bar{q}_{in}}$.

Other common equation constructs are covered here:
$P_{r} \approx \frac{J_{vap}^{2}}{\rho_{v}} \propto P_{v}$,
$P_{v}(x_{g}, T_{d,base})$, $\Lambda_{w}$, $\Delta x$, and
$\mu_{g} = 9.71 \times 10^{-6}\,\mathrm{Pa\,s}$.

The display equation below combines a fraction, scripts, an accent, and a
unit expression.

\[
\beta(t) = \frac{\tilde{w}_{i} D_{\mathrm{lamella}}(t)}{\bar{q}_{in} D_{0}},
\qquad 0 \leq t \leq 20\,\mathrm{ms}.
\]

## Table with equations

| Quantity | Formula | Value | Unit |
| --- | --- | ---: | --- |
| Droplet diameter | $D$ | 2.6 | mm |
| Impact speed | $U_{0}$ | 0.80 | m s<sup>-1</sup> |
| Surface tension | $\sigma$ | 72.24 | mN m<sup>-1</sup> |
| Single-character tilde | $\tilde{w}_{i}$ | 0.42 | - |
| Single-character dot | $\dot{m}_{vap}$ | 1.8 | mg s<sup>-1</sup> |
| Single-character bar | $\bar{q}_{in}$ | 12.4 | W m<sup>-2</sup> |
| Multi-character tilde | $\tilde{xy}$ | - | LaTeX |
| Structured bar | $\bar{x_{g}}$ | - | LaTeX |
| Fraction | $\frac{(F_{g}+F_{a})}{\pi R_{c}^{2}}$ | 0.20 | Pa |

## Image and reference placeholders

Images are intentionally omitted by the converter but their captions remain
ordinary text.

![Example figure intentionally omitted](assets/example-figure.png)

Figure 1. Averaged heat influx rate $\bar{q}_{in}$ during local sensible
heating at $x_{g,1}=15\,\mathrm{mol\%}$.

## References

[1] Example, A. A reproducible conversion example. DOI:
[10.0000/example](https://doi.org/10.0000/example)
