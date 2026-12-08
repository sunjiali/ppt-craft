# Changelog

## v1.1.0 — 2026-12-08

New layouts in `deck_lib.py` (now 10 components):

- `section_divider` — chapter divider page: dark primary background, oversized accent chapter number, 54 pt title; fixes the SKILL.md layout list, which promised a section divider that didn't exist in code.
- `table_page` — native python-pptx table page: primary header row, banded body rows, caller-supplied column widths (asserted to sum to the 12.0 in content width); no rectangle-assembled fake tables.
- `vs_page` — two-column comparison page: equal-width cards, secondary/accent headers, centered primary "VS" badge.
- `references/design-spec.md`: layout specs for the three new components (divider discipline, table rules — ≤8 rows, banding instead of borders; vs rules — equal point counts, same-dimension comparisons).
- Verified: a 3-slide deck using only the new layouts passes `check_pptx.py` (0 warnings) and LibreOffice render inspection; the v1.0.0 example deck still passes unchanged.

## v1.0.0 — 2026-12-08

Initial public release.

- `SKILL.md`: six-step production workflow (align → outline → layout → generate → verify → iterate), route selection table, hard design constraints.
- `scripts/deck_lib.py`: layout component library — cover, TOC, bullets with side panel, 3-card, native chart page, big-number page, closing; EA-font-safe text helper; fixed grid / type scale / palette.
- `scripts/check_pptx.py`: structural checker — slide count, 16:9 canvas, placeholder leftovers, out-of-bounds shapes, estimated text overflow, missing `a:ea` fonts.
- `references/`: six-route comparison, design spec, and an 11-item pitfalls list (plus chart data-label fix, §6.5).
- `examples/server-hardware-intro.pptx`: 7-slide example deck, generated and verified with the checker and render inspection (two iteration rounds).
