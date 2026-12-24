---
version: alpha
name: Linexcel
description: Excel lineage tool. Dense, sober, sharp; a single brand colour, green, kept for actions and markers.
colors:
  ink: "#14241f"
  ink-2: "#384a44"
  muted: "#56685f"
  line: "#dfe5e2"
  line-strong: "#c4cfc9"
  line-contrast: "#748c80"
  canvas: "#f3f5f4"
  surface: "#ffffff"
  surface-2: "#eef2f0"
  accent: "#145b4b"
  accent-tint: "#e4f0ea"
  on-accent: "#ffffff"
  ok: "#1d6a4a"
  warn: "#87580b"
  danger: "#a3302a"
typography:
  ui: { fontFamily: "system-ui, -apple-system, 'Segoe UI', Roboto, sans-serif" }
  mono: { fontFamily: "ui-monospace, 'Cascadia Code', 'SF Mono', Menlo, Consolas, monospace" }
  meta: { fontSize: 12px }
  label: { fontSize: 13px }
  body: { fontSize: 14px }
  heading: { fontSize: 18px }
rounded: { xs: 4px, sm: 6px, md: 8px, lg: 10px }
---

# Linexcel

Taken from `frontend/src/app.css` on 14 December 2026, completed on 24 December
2026. The investigation report (`src/linexcel/assets/report.css`) uses the same
values; `tests/test_design_tokens.py` fails when the three drift apart. The data
view is Datasette in a frame, a document that cannot read these tokens: its
template (`src/linexcel/assets/datasette/base.html`) repeats `ink`, `accent` and
`on-accent`, and the same test holds them to these values.

- The ink is a near-black green, and the hairlines derive from it. The brand green
  serves the primary action, links, focus and selection, never decoration.
- Three hairlines. `line` separates. `line-strong` frames a button or a card.
  `line-contrast` draws what has to be seen to use the page, the edge of a field
  and a link of the graph: 3.6:1 on the surface, 3.3:1 on the canvas.
- White on the brand green is `on-accent`. Any other white is the surface.
- State colours only ever state a state, and never alone: a state has its words,
  and a mark without words changes shape with it (the connection is a disc, a
  ring when retrying, a square when unavailable).
- Formulas, identifiers and hashes are monospaced; numbers are tabular.
- Sharp geometry: radii from 4 to 10 px. A shadow only on what floats.
- System fonts: no external request.

## The stripe

One shape, two inks, two meanings:

- **Green: the choice.** The chosen row of a column (a view of the rail, a row of
  its lists, a section of the settings, a workbook, a cell of the list) has the
  green tint and a 3 px green stripe on its leading edge. The chosen one of a row
  (a segment, a tab of the reader, a view in the folded rail) has a 2 px green
  stripe under it.
- **Ink: the role.** A card of the graph has a 4 px bar of `ink-2` on the side its
  links come from: left for a source, right for a use, top for a sheet. The key
  of the graph shows the same bars.

A stripe is never decoration, and green is never a role. Under a Windows contrast
theme the tints and inset bars are gone: the `forced-colors` block of `app.css`
draws the choice as a bar of the theme's highlight colour and the role as a thick
edge.

## Short windows

The shell does not scroll: the header stays and each view scrolls on its own. Two
exceptions keep the record of a cell readable when the page is zoomed:

- under 600 px of height, the record scrolls as one piece, its heading included;
- under 420 px, the page scrolls as a document: the graph, the list that stands
  for it, then the record, each at its own height. The wheel then scrolls the
  page over the graph; Ctrl and the wheel, a pinch and the buttons zoom it.
