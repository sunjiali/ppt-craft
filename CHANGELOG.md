# Changelog

## v1.0.0 — 2026-12-08

Initial public release.

- `SKILL.md`: six-step production workflow (align → outline → layout → generate → verify → iterate), route selection table, hard design constraints.
- `scripts/deck_lib.py`: layout component library — cover, TOC, bullets with side panel, 3-card, native chart page, big-number page, closing; EA-font-safe text helper; fixed grid / type scale / palette.
- `scripts/check_pptx.py`: structural checker — slide count, 16:9 canvas, placeholder leftovers, out-of-bounds shapes, estimated text overflow, missing `a:ea` fonts.
- `references/`: six-route comparison, design spec, and an 11-item pitfalls list (plus chart data-label fix, §6.5).
- `examples/server-hardware-intro.pptx`: 7-slide example deck, generated and verified with the checker and render inspection (two iteration rounds).
