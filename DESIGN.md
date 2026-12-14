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
  canvas: "#f3f5f4"
  surface: "#ffffff"
  surface-2: "#eef2f0"
  accent: "#145b4b"
  accent-tint: "#e4f0ea"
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

Taken from `frontend/src/theme.css` on 14 December 2026. The investigation report
(`src/linexcel/assets/report.css`) uses the same values.

- The ink is a near-black green, and the hairlines derive from it. The brand green
  serves the primary action, links, focus and selection, never decoration.
- State colours only ever state a state.
- Formulas, identifiers and hashes are monospaced; numbers are tabular.
- Sharp geometry: radii from 4 to 10 px. A shadow only on what floats.
- System fonts: no external request.
