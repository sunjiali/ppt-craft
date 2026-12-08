# Changelog

## v1.3.0 — 2026-12-08

Second example + component tests:

- `examples/ai-tools-selection.pptx` — new 9-slide reading-style example (《AI 工具选型汇报》), built by `scripts/build_example2.py`; exercises all three v1.1.0 layouts (2 section dividers, native cost table, vs page) alongside cover/TOC/bullets/cards3/closing. Cost figures are labelled in the footer as internal illustrative estimates, not vendor quotes. Passes `check_pptx.py` with zero findings; render-inspected.
- `tests/test_deck_lib.py` — minimal pytest suite (13 tests): `set_font` writes both `a:ea` and `a:latin` typefaces; `new_deck` canvas is exactly 13.333 × 7.5 in; all 10 layout components build a slide without error; `table_page` produces a real native table object with header + data rows. All 13 pass.
- README gains an Examples section registering both decks and the test command.

## v1.2.0 — 2026-12-08

Stronger checker (`scripts/check_pptx.py`), three new check families:

- **Font-size floors**: any run with an explicit size < 12 pt → FAIL (footnote floor); a body-like paragraph (≥ 40 chars) whose largest run is < 18 pt → WARN. Runs inheriting theme sizes are skipped. Table-cell text is now covered by the text checks too.
- **Palette enforcement**: solid RGB fills / lines / font colors / table cell fills / chart series fills must be in `PALETTE_HEX` (kept in sync with `deck_lib.PALETTE`); anything else → WARN, deduplicated per slide+color.
- **Image integrity**: picture blobs that are empty or fail Pillow decoding → FAIL; unfilled picture placeholders → FAIL.
- Spec alignment fix: `deck_lib.FS_FOOT` 11 → 12 pt (SKILL.md already specified footnotes at 12–14 pt; design-spec footnote row aligned to 12–14 pt as well). Example deck regenerated.
- Test evidence: 6 purpose-built cases all hit as designed — a fully compliant deck (incl. a real picture) passes with zero findings; 14 pt body text warns and 9 pt text fails; off-palette #FF0000/#00FF00 warn; a zip-corrupted image fails decode; an unfilled picture placeholder fails; the v1.0.0 example and v1.1.0 layout decks still PASS with zero findings under the new checker.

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
