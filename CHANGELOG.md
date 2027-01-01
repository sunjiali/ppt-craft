# Changelog

## v1.32.0 — 2027-01-01

Text-box overlap WARN (BACKLOG item 1): `check_pptx` now warns when
two text-bearing shapes on a slide overlap by more than 30% of the
smaller box — the top render defect was previously invisible to the
checker (density union actually *drops* when boxes overlap).

- Threshold calibrated on all-layout decks (25 pages × 3 themes,
  geometry identical across themes): legitimate nominal-box overlap
  tops out at 25% (cover title/subtitle boxes — glyphs don't touch),
  then quote mark 20%, big_number size=150 16%, timeline end labels
  11%, toc 8%, kicker/title 6.7%. 30% = max + 5pt margin; half-height
  title collision (50%) and a label fully inside a text box (100%)
  both hit.
- Intentional overlays excluded by structure, not a shape-name
  allowlist: VS badge over cards, image_full title over the
  translucent bar and full-bleed image, card/header text over blank
  rectangles — the covered shape carries no text. Chart frames don't
  count as text-bearing (callouts over charts are deliberate);
  tables do (cells are real text). Group children use the §17 affine
  geometry. WARN only, reports page + both shape ids + overlap %.
- Synthetic counterexample hits exactly once (adjacent boxes, text
  over blank card, text over image all silent; group child over a
  top-level title hits at 100%); LibreOffice render confirms the hit
  page's glyphs really collide and the exempt surfaces render clean.
  Both examples PASS with zero WARN, rebuilt slide+chart XML
  byte-identical. pytest 125 → 130. See pitfalls §19.
- Residual: nominal overlap ≤30% stays silent even if glyphs already
  touch inside padded boxes (e.g. long timeline labels at 11%);
  render inspection remains the backstop.

## v1.31.0 — 2026-12-31

Stacked bars for composition (BACKLOG item 1):
`chart_page(..., kind="stacked_bar")` — the chart type design-spec
already recommended over pie charts (≤4 segments) is now in the API.

- Spike first (4 probe pages, LibreOffice render): category order
  defaults reversed exactly like `bar`, and the same
  `reverse_order` + valAx `crosses=max` fix restores input order
  with value labels below. The §6.6 legend inversion does **not**
  reproduce for stacked bars — legend reads in input/segment order.
  `OUTSIDE_END` has no outside for a stack (LibreOffice renders it
  in-segment), so labels are explicitly `CENTER`.
- In-segment label color is chosen per segment by WCAG contrast
  among `ink`/`on_deep`/`bg` (fixed ink on the primary segment
  measured 1.22:1, unreadable). The usual four fills
  (primary/secondary/accent/gray) measure ≥4.62:1 across all three
  themes; dark theme relies on `bg` (dark text on its light fills).
- Guard: more than 4 series raises before any slide is created.
  `value_format`/`axis_*` reuse the same semantics, and the
  checker's truncated-axis WARN covers stacked bars (bar length
  encodes the total) — pinned by a regression test.
- Default-kind output unchanged: both example decks' slide+chart
  XML hashes byte-identical after rebuild, examples check PASS
  zero WARN. Verification decks (4-segment %, 3-segment counts,
  3%-narrow-segment page, dark-theme page) check PASS zero WARN
  and render clean in LibreOffice — segment/label/legend order
  matches input. pytest 121 → 125. See pitfalls §6.8.
- Residual: a ~3% segment's label overflows the segment width
  (8% fits) — merge small items into "其他" or put the number in
  the notes; PowerPoint legend order not machine-verified.

## v1.30.1 — 2026-12-30

Research round (BACKLOG was empty after v1.30.0): queue refilled
with five acceptance-gated items, docs only — no code, layout, or
example changes.

1. `chart_page(kind="stacked_bar")` — design-spec recommends
   stacked bars (≤4 segments) for composition over pie charts, but
   the API only has column/bar/line. Spike first (category order,
   legend order, in-segment label position/color), series >4
   raises, truncated-axis WARN applies, default-kind output
   byte-identical.
2. `check_pptx` text-box overlap WARN — overlap is the top render
   defect yet the checker only measures density union, which
   overlap actually lowers. Threshold calibrated on all-layout
   decks ×3 themes with zero new WARN; intentional overlays
   (VS badge, image_full title bar) exempted by written rule,
   never by silent shape-name allowlist.
3. `check_pptx` table-cell text-overflow WARN — the main loop
   skips `est_overflow` for tables entirely, so long text in a
   narrow column warns nowhere. Same width model as
   `est_overflow`, merged cells handled or explicitly skipped,
   one hit page cross-checked against LibreOffice render.
4. Paragraph-level build (`p:bldLst`) spike → API decision —
   the last §14 residual; bullet-by-bullet reveal is the common
   presentation animation and `bullets` shapes give callers no
   handles to animate. Spike verdict gates the API; a negative
   spike closes the item with evidence only.
5. Group flip/rot checker geometry render verification — §17
   flip/rot branches are ECMA-376 semantics only, never
   render-measured. Probe deck (flipH/flipV/rot 90°/180°/
   flip+scale) measured against LibreOffice render; mismatched
   branches get fixed with regression tests, not documented away.

## v1.30.0 — 2026-12-29

Second entrance preset `appear` (BACKLOG item 1):
`add_entrance(slide, shape, kind="appear", ...)` joins `fade` as the
only two measured kinds; unknown kinds still raise.

- Spike first, per the one-preset-at-a-time rule: single shape,
  presetID=1, presetClass=entr, no animEffect (only the
  `set(style.visibility=visible)` node), checker PASS. Both duration
  spellings survived LibreOffice round-trip (presetID/presetClass/
  nodeType kept, spid renumbered in sync); shipped the one with
  `dur` on the preset cTn — `duration_ms` is the effect slot: the
  shape appears at slot start, the duration only paces
  `after_previous` chaining. (Fade keeps its duration on the
  animEffect cTn; the two spellings differ, do not mix.)
- All three triggers work for appear; a mixed fade+appear deck
  (5 effects) round-trips through LibreOffice with every
  presetID/nodeType/dur/filter intact and renders clean. Fade output
  is byte-identical to v1.23.0 (timing XML hash measured), and with
  no animation called both example decks' slide+chart XML hashes
  are unchanged.
- Checker: known-preset filter pairing — entr presetID=10 must carry
  exactly filter=fade, presetID=1 must carry no animEffect;
  mispairings FAIL (counterexamples: fade+wipe, fade without
  filter, appear with filter). Unknown presetIDs are structure-only,
  foreign decks are not false-flagged.
- pytest 119→121. PowerPoint playback still untested (no PowerPoint
  on this machine); evidence stays ECMA-376 structure + LibreOffice
  round-trip, see pitfalls §14.

## v1.29.0 — 2026-12-28

Text contrast check + `accent_text` palette role (BACKLOG item 1):
WCAG relative-luminance contrast for every text-color × background
combination the components actually use, measured across all three
themes (table in design-spec, guarded by
`test_theme_contrast_combos_pass`).

- Only one combination failed: light-theme accent orange on light
  backgrounds — default `#E8833A` on bg/card = 2.59/2.71:1,
  inkblue `#ED7D31` = 2.77/2.53:1, below the 3:1 large-text line
  (toc numbers, card big glyphs, big_number, timeline dates, vs
  right header). Darkening accent globally cannot fix inkblue:
  ≥3:1 on card needs luminance ≤0.270 while ≥3:1 on deep (section
  number) needs ≥0.306 — empty interval. So palettes gain an
  `accent_text` role (`#CE621F`, same hue darkened; dark theme
  equals accent): light-background accent text and the vs right
  header use it, accent itself keeps fills and large text on deep.
  Custom 11-key palettes without `accent_text` fall back to accent.
  Closest passing pair is default gray on bg at 4.62:1.
- Checker: per-run contrast WARN (never FAIL) with measured ratio
  and page — normal text <4.5:1, large text (≥18pt or ≥14pt bold)
  <3:1, deduplicated per page/color pair/threshold. Background is
  only judged when determinable: the shape's own solid fill, the
  nearest opaque shape fully under the text box (card faces, vs
  headers — page background alone would false-flag bg-colored text
  on an accent header as 1:1), or slide/layout/master `p:bg` solid.
  Pictures, gradients, alpha<100%, theme colors, and partial
  overlaps are skipped, never guessed; table cells only with
  explicit solid fill. Written exemptions: `image_full`'s
  translucent title bar over a photo (choose dark-bottom images)
  and chart-internal/layout-footer text (covered by the measured
  table, not the checker).
- Verification: synthetic counterexample hits exactly 3 WARNs
  (light-gray small text 1.74:1, old accent large 2.59:1, own-fill
  white/light-gray 1.82:1) with picture/alpha/partial-overlap skips
  and no underlay false positive; both example decks regenerated —
  the new checker first flagged 3 accent spots in each old artifact,
  regenerated decks PASS with zero WARN (slide XML diffs are the
  accent hex swaps, plus layout field UUID and the v1.25 theme
  hlink mapping the committed artifacts predated); all-layout decks
  in all three themes have zero contrast WARNs; LibreOffice render
  inspected (toc/cards/big-number/vs, inkblue vs, dark toc — no
  truncation/overlap, darker orange still reads as accent);
  pytest 110→119. See pitfalls §18.

## v1.28.0 — 2026-12-27

Chart number format + value-axis bounds (BACKLOG item 1):
`chart_page(..., value_format=None, axis_min=None, axis_max=None,
axis_major=None)`. All-default output is byte-identical (both example
decks regenerated, all 17 slide+chart XML hashes unchanged).

- `value_format` (Excel format string) is written to BOTH data labels
  and value-axis tick labels with `number_format_is_linked=False` —
  one without the other contradicts itself (label 35%, tick 0.5).
  Verified pages for `0%`, `#,##0`, `0.0,,"M"`: LibreOffice renders
  labels and ticks consistently (35%/50%, 35,000, 3.5M), XML readback
  shows matching formatCode in both places; bar (value axis is the
  horizontal axis, ticks below) and line behave the same.
- Guards run before any slide is created: `axis_min>=axis_max`,
  `axis_major<=0`, empty/non-string format, non-finite/non-numeric
  bounds raise ValueError with no slide added.
- Truncated axis: checker WARNs when a column/bar chart's value-axis
  minimum is >0 (bar length no longer proportional to value; must be
  a deliberate choice stated in notes — rule in design-spec). Line
  charts are exempt (position encoding). Only WARN, never FAIL;
  grouped charts included.
- Verification: 5-page format/kind deck check_pptx PASS, LibreOffice
  render inspected (no truncation/overlap); both examples PASS zero
  WARN; pytest 96→110. PowerPoint's format-string interpretation not
  verified on this machine (strings are standard Excel formats).
  See pitfalls §6.7.

## v1.27.0 — 2026-12-26

External hyperlink API (BACKLOG item 1): `deck_lib.add_link(run, url)`
attaches an external link to any run (source notes, references,
product links) via python-pptx `run.hyperlink.address` — external
rel (`.../hyperlink`, TargetMode=External) + action-less
`a:hlinkClick r:id` after latin/ea/cs in the run's rPr.

- Scheme guard runs before any XML is written: only http/https/mailto
  are accepted; `javascript:`/`file:`/local paths/empty/whitespace/
  hostless http(s) raise ValueError with the run and rels untouched.
  Re-linking a run replaces the existing hlinkClick (internal jump
  or external) instead of stacking two.
- Appearance keeps the v1.25.0 deliberate choice: `u="none"`, no
  underline, no Office blue (theme hlink/folHlink already mapped to
  palette primary/secondary by `new_deck`). Measured LibreOffice
  behaviour: LO renders the link run in theme hlink (primary),
  overriding the run's explicit color — a gray source-note link
  shows primary, a subtle affordance; exact same-color-as-text is
  not achievable on the LO side. Recorded in pitfalls §16.
- Checker: external-rel targets outside http/https/mailto FAIL
  (foreign decks carrying `javascript:` included), dead hlinkClick
  (no r:id, no action) FAILs; internal-jump rules unchanged; the
  summary line now counts internal jumps and external links
  separately.
- Verification: source-note deck (https with query + mailto)
  check_pptx PASS with correct counts; LibreOffice PDF `/URI` link
  annotations match the passed URLs verbatim; render inspected (no
  blue, no underline, no truncation/overlap); LO round-trip keeps
  both links, checker PASS. Both example decks regenerated with
  byte-identical slide XML (add_link unused), check PASS zero WARN.
  pytest 92→96. PowerPoint click-through not verified (no
  PowerPoint on this machine), same evidence level as §14/§16.

## v1.26.0 — 2026-12-25

`check_pptx` group-shape coverage (BACKLOG item 1): the main loop now
recurses into groups, so bounds, picture integrity/quality, text
(residue / a:ea / font floor / overflow), and table checks apply to
group children exactly as to top-level shapes, reporting page +
shape id. Density occupancy, key-page/title detection, and timing
`spTgt` resolution use the same geometry.

- Coordinate probe first, as the item required: grouping a picture
  (1,1, 2×2in) and a textbox (4,1, 3×1in), then doubling/halving
  only `grpSpPr/a:xfrm` ext in XML (chExt untouched), python-pptx
  still reports the children's original left/top/width/height —
  they are child-coordinate-space (chOff/chExt) values, not canvas
  coordinates. The old `_iter_shapes` comment claiming canvas
  coordinates was wrong; unscaled groups (chOff==off) mask it.
  Canvas geometry is `off + (child − chOff) × ext/chExt`, with
  flipH/flipV mirroring inside the ext rect, rot about the ext
  centre, nested groups composing — implemented as an affine
  transform (`_iter_shapes_transformed`); bounding boxes from
  transformed corners, picture display size from column norms.
- LibreOffice render confirms the formula: the probe picture
  renders 4×1in at x∈[1,5]in (checker: DPI 25 + 300% stretch,
  where child-coordinate math would have said DPI 50, no stretch),
  textbox centre lands at 10in. Font size does **not** scale with
  the group (8pt run renders same height at 0.5× vertical scale),
  so the font floor judges nominal size while overflow judges the
  transformed display box. Recorded in pitfalls §17.
- Correction to the BACKLOG premise: palette checking already
  recursed (`collect_colors`); this round only adds the shape id
  to its warning. Group's own fill and a shape's own `rot` remain
  unchecked, consistent with prior top-level behaviour.
- Counterexamples in pytest: grouped low-res picture (DPI WARN),
  grouped 8pt text (FAIL), grouped off-palette fill (WARN),
  out-of-bounds grouped shape (FAIL), grouped table 8pt cell
  (FAIL), scaled-group picture judged at converted display size;
  transform unit test covers scaling + nesting. Both example
  decks (no groups) produce byte-identical checker output to
  v1.25.1, zero WARN; regenerated examples PASS. pytest 89→92.
  flip/rot branches follow ECMA-376 semantics but are not
  render-verified; PowerPoint not available on this machine.

## v1.25.1 — 2026-12-24

Research round (docs only, no code change): the BACKLOG queue was
empty after v1.25.0, so this round refills it with five items, each
with hard acceptance criteria, derived from measured residual risks
and python-pptx capability boundaries:

1. `check_pptx` group-shape coverage — the v1.22.0 residual
   (grouped pictures skip quality checks) is wider than recorded:
   the main loop iterates top-level shapes only, so bounds, palette,
   picture, text, and table checks are all blind inside groups
   (only density and alt coverage recurse). Foreign decks almost
   always carry groups. First step is a coordinate probe: whether
   python-pptx reports group-child geometry in canvas or child
   coordinates under group scaling must be measured, not assumed
   from the `_iter_shapes` comment.
2. External hyperlink API — v1.25.0 shipped internal jumps only;
   source notes and references in reading decks still paste bare
   URLs. `run.hyperlink.address` exists but hits the measured
   link-recolor/underline trap and has no scheme validation
   (`javascript:`/local paths must never enter a delivered deck).
   The checker already resolves external rels; generation plus
   external-target scheme validation is the missing half.
3. `chart_page` number format and value-axis bounds — data labels
   and ticks are renderer-default today (0.35 instead of 35%, no
   thousands/万 scaling), and axis min/max/major unit are fully
   automatic, so truncated-axis misreading cannot be controlled
   at the component layer. python-pptx exposes the APIs; format
   string interpretation must be measured per renderer.
4. `check_pptx` text-contrast WARN — the accessibility line after
   alt text: palette is fixed, but text-on-card / text-on-deep /
   gray-on-card combinations were never measured. Background
   determination is the hard part; only determinable solid
   backgrounds are judged (prefer false negatives, same doctrine
   as the title-quality heuristic).
5. A second `add_entrance` preset — pitfalls §14's residual: only
   fade is measured. One tier at a time, probe first (appear
   presetID=1 vs fly-in presetID=5), no bulk-adding from the
   preset table; checker gains presetID↔filter pairing validation
   for known tiers without false-killing foreign decks.

Verified: docs-only diff (BACKLOG.md, CHANGELOG.md, SKILL.md
version); example decks `check_pptx` PASS and pytest re-run before
release (results in the release report). No layout, checker, or
library behaviour changes in this version.

## v1.25.0 — 2026-12-23

Clickable TOC internal jump links (BACKLOG item 1): `toc(...,
targets=[...])` with a list as long as `items` — each element a
slide object, a 1-based page number (resolved to slide identity at
call time), or `None` for an unlinked entry. The entry title run
gets `a:hlinkClick` with `action="ppaction://hlinksldjump"` and an
`r:id` rel to the target slide part (python-pptx has no internal
jump API; XML layer, placed after latin/ea/cs in rPr child order).
No `targets` → output byte-identical. Length mismatch / out-of-range
page / foreign slide / bool raise `ValueError` before any slide is
created. New `move_slide(prs, slide, to_index)` supports the build
order this requires: chapter slides first, TOC last, then move it
behind the cover — rels and jump targets are unaffected by the move.

- Measured trap: renderers recolor link runs. The template theme has
  `hlink=0000FF`/`folHlink=800080`; LibreOffice overrides the run's
  explicit color with it and adds an underline, and its round-trip
  writes `0000FF` back into the XML. Fix: `u="none"` on the link
  run, and `new_deck` now writes palette primary/secondary into the
  theme hlink/folHlink (theme part is a generic Part in python-pptx,
  rewritten at blob level; slide XML unaffected). Link entries now
  render identical to plain entries — no visual affordance, hover
  cursor only, a deliberate layout choice.
- Shape-level `cNvPr` links were probed and rejected: they render
  clean, but LibreOffice PDF export drops them (no link annotation),
  while run-level links produce `/Subtype/Link` annotations landing
  on the correct pages. Recorded in pitfalls §16.
- `check_pptx` gains a link check: dangling `r:id`, internal jump
  without `r:id` or targeting a non-slide part, and non-`ppaction://`
  action values FAIL (counterexample tests); other ppaction values
  from foreign decks only get r:id resolution. Link counts print in
  the summary when present.

Verified: five-slide deck (cover + 3 chapter pages + TOC with
slide-object / page-number / None targets, moved behind the cover)
— `check_pptx` PASS, zero WARN, both `r:id`s resolve to pages 3/4;
LibreOffice PDF carries 2 link annotations with Dest on pages 3/4
(Kids order checked); LO round-trip to PPTX keeps both jumps and
passes with zero WARN; LO render inspection of the TOC page clean
(primary color, no underline, no truncation/overlap); both example
decks rebuilt with slide+chart XML hashes identical to the v1.24.0
baseline (theme part differs only in hlink/folHlink), regression
PASS; pytest 84 → 89.
Residual: PowerPoint click-through unverified (no PowerPoint on this
machine) — ECMA-376 structure + checker resolution + LO PDF
annotation destinations is the strongest available evidence,
stated in SKILL.md/pitfalls §16.

## v1.24.0 — 2026-12-22

Alt text for pictures and charts (BACKLOG item 1): `alt=` on
`image_full` / `image_side` / `add_image_cover` / `chart_page`, and an
optional third tuple element `(image, caption, alt)` in `gallery4`.
Written to `p:cNvPr/@descr` — the attribute PowerPoint's accessibility
checker and screen readers read. Empty/whitespace alt raises
`ValueError` before any slide is created; `alt=None` (default) leaves
output byte-identical.

- `check_pptx` prints an alt coverage line (`alt 覆盖: c / t（图片+图表）`),
  statistics only, never a WARN — decorative images may legitimately
  have no alt, and old decks should not turn yellow overnight.
- Measured trap: python-pptx `add_picture` defaults `descr` to the
  source filename, so "descr non-empty" does not mean alt text exists.
  The coverage count treats filename-shaped descr (`*.png/jpg/...`) as
  uncovered. Chart graphicFrames have no such default.
- LibreOffice round-trip (measured): picture descr survives, chart
  descr is dropped (coverage 4/6 → 3/6 on the verification deck).
  Chart alt therefore holds on the PowerPoint side only; recorded in
  pitfalls §15 with the filename-default trap.

Verified: three-slide deck (image_full + mixed gallery4 + chart_page,
all with alt where intended) — `check_pptx` PASS, zero WARN, alt
coverage 4/6 as constructed; descr read back exactly for every shape;
LibreOffice render inspection clean (no truncation/overlap); both
example decks rebuilt with slide+chart XML hashes identical to the
pre-change baseline, regression PASS zero WARN; pytest 81 → 84.
Residual: PowerPoint screen-reader behaviour unverified (no
PowerPoint on this machine); chart alt lost through LibreOffice
conversion (above).

## v1.23.0 — 2026-12-21

`add_entrance` trigger modes (BACKLOG item 1): `trigger="click"`
(default, unchanged) / `"with_previous"` / `"after_previous"` —
pitfalls §14's remaining trigger gap. No new preset; fade only.

- Tree shape (ECMA-376): a click step's `childTnLst` holds one or
  more parallel groups (`par` → `cTn fill="hold"`, `stCond delay=0`);
  groups run in sequence, effects inside a group run together.
  `with_previous` appends its preset (`nodeType="withEffect"`) into
  the previous effect's group; `after_previous` opens a new group in
  the same click step (`nodeType="afterEffect"`), so one click can
  stage click → with → after without further clicks. A `with` after
  an `after` joins the after group. `with`/`after` with no preceding
  effect on the slide raise `ValueError` — no dangling trigger is
  ever generated, and the existing tree is left untouched.
- The preset subtree (set-visible + animEffect) is now shared by all
  three triggers, differing only in `nodeType`; click-mode output is
  byte-identical to v1.20.0 (verified against a pre-change baseline
  hash of the double-click slide XML).
- `check_pptx` timing check gains trigger-combination rules: a
  click step whose first preset is `withEffect`/`afterEffect`
  (dangling), a second `clickEffect` inside one click step, or a
  preset `nodeType` outside the three trigger values → FAIL, with
  counterexample tests. Missing `nodeType` is not judged (foreign
  decks may omit it).

Verified: three-shape click+with+after deck — `check_pptx` PASS,
zero WARN, 3 preset effects, cTn ids 1–14 sequential, one `onClick`
cond; LibreOffice round-trip to PPTX keeps all three effects
(nodeType click/with/after, presetID=10, filter=fade, durations
700/700/450, spids remapped in sync) and the round-tripped file
also passes the checker; LO render inspection clean (final state,
no truncation/overlap). Normalization as before (§14): LO drops
`evt="onClick"` keeping `delay="indefinite"`, and drops `delay` on
the seq prev/next conds keeping `evt`. Both example decks
regression PASS with zero new WARNs; pytest 78 → 81.
Residual: PowerPoint playback still unverified (no PowerPoint on
this machine) — ECMA-376 structure + LO round-trip remains the
strongest available evidence, stated in SKILL.md/pitfalls §14.

## v1.22.0 — 2026-12-20

`check_pptx` picture quality checks (BACKLOG item 1): pitfalls §8's
150 DPI / no-stretch rules now have machine enforcement — previously
the checker only verified that picture blobs decode.

- Effective DPI = crop-adjusted pixels ÷ display inches (smaller of
  the horizontal/vertical values); below 100 → WARN with the measured
  DPI, effective pixel size, display size, and page number. Display
  aspect vs crop-adjusted source aspect deviating by more than 2% →
  WARN (suspected non-uniform stretch). WARN only, never FAIL:
  blur/distortion is a quality judgment, not file corruption.
- Crop counts toward effective pixels (`srcRect` region is what
  renders): judging stretch by the whole-image aspect would flag
  every normal `add_image_cover` crop, and judging DPI by whole-image
  pixels would miss heavily cropped pictures that fall below the
  floor. Both traps have unit cases.
- Threshold relationship written down in pitfalls §8 and design-spec
  so the two numbers don't fight: **150 DPI is the production
  recommendation** (source images at that size), **100 DPI is the
  alarm threshold** (visibly blurry below it); 100–150 is
  "adequate but not generous" and does not warn, so existing decks
  don't turn yellow overnight. Exactly 100 DPI does not warn.

Verified: synthetic 3-slide deck (circle+grid test pattern) — p1
200×150 px at 4×3 in warns `有效 DPI 50` only, p2 1600×1200 at 6×3 in
warns aspect deviation 50.0% only, p3 `add_image_cover` 2400×800
panorama into the full-slide frame (≈107 effective DPI, cropped
aspect matching the frame) warns neither; deck still PASSes (WARN
does not block). LibreOffice render inspection agrees with the
verdicts: p1 circle round but soft, p2 circle stretched to an
ellipse, p3 circle stays round under cover-crop. Both example decks
regression PASS with zero new WARNs; pytest 75 → 78 (unit thresholds
incl. 100–150 no-warn band and heavy-crop DPI, end-to-end three
cases, example no-new-WARN regression). No layout code changed, so
no example deck was regenerated.
Residual: grouped pictures are not quality-checked (the integrity
check has always been top-level only; group scaling would need
child-coordinate handling) — noted here rather than silently
half-covered.

## v1.21.0 — 2026-12-19

`chart_page` chart kinds (BACKLOG item 1): `kind="column"` (default,
clustered column, unchanged) / `"bar"` (horizontal bars for long
category names) / `"line"` (markers line for time-series trends);
unknown kinds raise `ValueError` before any slide is created.

- Bar category order measured, not guessed: renderers draw the first
  category at the bottom by default; `category_axis.reverse_order`
  alone moves the value-axis labels to the top of the chart, so the
  value axis `c:crosses` is also set to `max` (XML layer, no
  python-pptx API) to bring them back below. LibreOffice render
  confirms input order top-to-bottom. Known residual: multi-series
  bar legends render in reverse series order (renderer behaviour,
  pitfalls §6.6).
- Line series colour goes through the line (2.75 pt) plus circle
  markers (7 pt, series fill, bg outline), `smooth=False`; data
  labels sit `ABOVE` (`OUTSIDE_END` is invalid for line charts).
  Labels can still collide when series values are close — noted in
  pitfalls §6.6.
- Theme internals (tick/legend/axis-title/data-label fonts incl.
  `a:ea`, axis/gridline colours) apply to all three kinds unchanged.

Verified: default-kind rebuild of both example decks is byte-identical
in every slide XML and the chart part vs v1.20.1; bar+line
verification deck `check_pptx` PASS with zero WARN, native chart
parts confirmed, LibreOffice render inspected clean (no truncation /
overlap); both example decks regression PASS; pytest 71 → 75.

## v1.20.1 — 2026-12-18

Research round (docs only, no code change): the BACKLOG queue was
empty after v1.20.0, so this round refills it with five items, each
with hard acceptance criteria, derived from measured residual risks
and python-pptx capability boundaries:

1. `chart_page` chart kinds (`bar` / `line` beside the hardcoded
   clustered column) — including the measured category-order trap
   for horizontal bars; default output must stay byte-identical.
2. `check_pptx` effective-DPI and aspect-distortion warnings for
   pictures — pitfalls §8's 150 DPI / no-stretch rules currently
   have no machine enforcement (the checker only verifies the blob
   decodes); crop must count toward effective pixels.
3. `add_entrance` with/after-previous triggers — the §14 residual;
   one tier at a time, no new presets, PowerPoint playback boundary
   kept explicit.
4. Alt text (`p:cNvPr/@descr`) for image layouts and charts, with
   a coverage summary line in the checker (counted, not warned, so
   old decks don't turn yellow overnight).
5. Clickable TOC internal slide-jump links (`a:hlinkClick` +
   `ppaction://hlinksldjump`), with checker validation of the
   relationship targets.

Verified: docs-only diff (BACKLOG.md, CHANGELOG.md, SKILL.md
version); example decks `check_pptx` PASS and pytest re-run before
release (results in the release report). No layout, checker, or
library behaviour changes in this version.

## v1.20.0 — 2026-12-17

Fade entrance animation enters `deck_lib` (BACKLOG item 1, closing the
v1.19.0 spike):

- `deck_lib.add_entrance(slide, shape, kind="fade", duration_ms=700,
  trigger="click")` hand-writes the `p:timing` tree (python-pptx has no
  animation API), node-for-node the spike's measured structure:
  `tmRoot → mainSeq → click par → hold par → preset par (presetID=10,
  presetClass=entr, nodeType=clickEffect) → set(style.visibility) +
  animEffect(transition=in, filter=fade)`, targeted via `p:spTgt spid`.
  Only the measured tier ships: unknown `kind`/`trigger`, non-positive
  or non-integer `duration_ms`, and shapes not on the slide all raise
  `ValueError` before anything is written.
- Same-slide calls merge into one timing tree: each call appends one
  click `par` to the existing `mainSeq` and continues `cTn` ids from
  the current maximum (skeleton 2 ids + 5 per effect), so ids stay
  unique per slide. A slide that already carries timing — from the
  spike or a foreign tool — is appended to, never rebuilt; a tree
  without `mainSeq` (or with illegal cTn ids) raises and leaves the
  original tree untouched rather than silently deleting someone's
  animation. Strictly opt-in: slides that never call it contain no
  timing element.
- SKILL.md gains the entrance-animation rule with the playback
  boundary stated; `references/pitfalls.md` §14 records the merge
  semantics and LibreOffice's round-trip normalization (below);
  README's stale "no animations or transitions" limitation corrected.

Verified: purpose-built two-shape/two-click deck `check_pptx` PASS
with zero WARNs (animation line reports 2 preset effects, cTn ids
1–12 sequential, spTgt pointing at the two boxes); LibreOffice 24.2
converts it to PDF (render-inspected: no truncation/overlap, both
boxes in final state as expected for static export) and back to PPTX
with both preset effects, `filter=fade`, and ids 1–12 preserved and
`spid` remapped to LibreOffice's renumbered shapes — the round-tripped
file also passes `check_pptx`. One normalization measured: LibreOffice
drops `evt="onClick"` from the click conditions on rewrite, keeping
`delay="indefinite"` (which in `mainSeq` itself means wait-for-click).
Regression is byte-level: both example decks rebuilt in a scratch copy
have slide XML SHA-256-identical to the committed v1.19.0 examples and
`check_pptx` PASS with zero WARNs. pytest 67 → 71 (double-click merge
+ id continuation + checker end-to-end, merge into spike-written
timing without rebuild, no-mainSeq refusal leaving the tree untouched,
kind/trigger/duration/foreign-shape guards, timing-after-transition
position).
Residual: PowerPoint itself is not available on this machine, so
playback is **not** verified — evidence stops at ECMA-376 structure +
checker + LibreOffice round-trip preservation, the same boundary as
transitions (pitfalls §11/§14). Only the fade preset with click
trigger is measured; other presets, paragraph builds (`p:bldLst`),
and with/after-previous triggers remain unverified and are rejected
by the API rather than guessed.

## v1.19.0 — 2026-12-16

Animation timing-XML feasibility spike (BACKLOG item 1):

- `prototypes/animation-timing/` builds a one-slide deck where a single
  text box carries a click-triggered fade entrance (700 ms) and
  everything else is static. python-pptx has no animation API at all,
  so `build_spike.py` hand-writes the whole `p:timing` tree:
  `tnLst → par(tmRoot) → seq(mainSeq) → par(onClick) → par →
  par(presetID=10, presetClass=entr, nodeType=clickEffect) →
  set(style.visibility=visible) + animEffect(transition=in,
  filter=fade)`, targeted via `p:spTgt spid`. The spike stays out of
  `deck_lib` — no animation API ships this round.
- `scripts/check_pptx.py` gains a timing structure check (the checker
  half of the spike): when a slide carries `p:timing` it validates
  element position order, exactly one `p:tnLst`, unique positive
  `p:cTn` ids, `dur` as indefinite-or-positive-ms,
  `presetClass`/`nodeType` enums, `animEffect transition` in/out, and
  every `p:spTgt` pointing at a shape on the same slide — violations
  FAIL; decks without animation are untouched and print nothing new.
  Animated decks get one summary line (`动画: N 个 preset 效果`).
- Verdict, written up in `references/pitfalls.md` §14: **doable**, with
  the minimal implementation path above. The follow-up (a `deck_lib`
  fade-entrance API with same-slide merge/id continuation) is queued
  at the top of BACKLOG.

Verified: spike deck `check_pptx` PASS with zero WARNs (animation line
reports 1 preset effect); LibreOffice 24.2 converts it to PDF and back
to PPTX without error, and the round-tripped file still carries the
timing tree (`presetID=10`, `filter=fade` preserved, `spid` updated to
LibreOffice's renumbered shape id) — it parses the tree as a real
animation rather than dropping it; the slide render-inspects clean (no
truncation/overlap; the animated box shows in its final state, as
expected for static export). Regression: both example decks
`check_pptx` PASS with unchanged output; pytest 65 → 67 (spike passes
the checker end-to-end; duplicate cTn id and dangling spTgt both FAIL
with the designed messages).
Residual: PowerPoint itself is not available on this machine, so
playback is **not** verified — evidence stops at ECMA-376 structure +
checker + LibreOffice round-trip preservation, the same boundary as
transitions (pitfalls §11). Only the fade preset is measured; other
presets' presetID/filter pairs, paragraph builds (`p:bldLst`), and
with/after-previous triggers remain unverified.

## v1.18.0 — 2026-12-15

PptxGenJS route prototype (BACKLOG item 1):

- `prototypes/pptxgenjs/` rebuilds example 1's exact 7-slide outline
  (same default palette/type scale) with PptxGenJS 4.0.1 on Node 24:
  `npm install && npm run build` emits
  `server-hardware-intro-pptxgenjs.pptx` (committed as evidence;
  `node_modules/` gitignored). `verify.py` opens the output with
  python-pptx and prints per-slide object statistics for both decks.
  The prototype stays out of the main component library.
- `references/routes.md` gains a measured PptxGenJS section. All three
  route-table claims verified true: native objects (81 shapes, 59 text
  shapes, 0 pictures, notes 7/7), native chart (series name/values
  200/550/3500/7000 and categories readable back via python-pptx),
  and no way to open an existing file (API surface measured:
  `load/open/read/readFile` are all `undefined`; interop is one-way —
  python-pptx opens its output, not vice versa).
- Measured differences vs the python-pptx deck: file size 155,647 vs
  60,022 bytes because all 66 zip parts are stored uncompressed
  (compress_type 0, incl. the embedded chart-data xlsx) where
  python-pptx deflates; `fontFace` writes both `a:latin` and `a:ea`
  (59/59 text shapes) so CJK font nodes are safe, but latin/ea cannot
  be set to different fonts; chart data labels carry thousand
  separators (`7,000` vs `7000`) and the value-axis title needs a
  separate `showValAxisTitle: true` flag (first build rendered without
  the MB/s axis title — caught by render inspection, then fixed).
  The prototype uses per-slide backgrounds and static page numbers
  (checker reports no master background/layout footer); whether
  `defineSlideMaster`'s slide-number field renders correctly in
  LibreOffice was not verified and is not claimed.

Verified: prototype deck `check_pptx --expect-pages 7` PASS (one WARN:
the prototype's TOC title is a topic phrase, a copy issue, not a route
issue); all 7 slides render-inspected side by side with the python
deck in LibreOffice — no truncation, overlap or deformation, chart
axis title present after the flag fix. Regression: both example decks
regenerated in a scratch copy and `check_pptx` PASS; pytest 65 passed (unchanged count; no library code touched). No `deck_lib`/`check_pptx` code
changed this round.
Residual: PowerPoint itself is not available on this machine, so the
prototype is verified in LibreOffice + python-pptx object statistics
only; SVG/HTML-to-PPTX/tableToSlides paths of PptxGenJS were out of
scope and remain unverified.

## v1.17.0 — 2026-12-14

Icon shape library (BACKLOG item 1):

- `deck_lib.icon(slide, name, x, y, size=0.34, color="secondary",
  cutout="bg")` draws 8 icons — `check` / `warning` / `arrow` /
  `gear` / `star` / `clock` / `info` / `cross` — from MSO autoshapes
  only (the check mark is a freeform polygon; MSO has no check
  autoshape), colored exclusively from `PALETTE`, no external images.
  Icons therefore follow the theme and stay editable in PowerPoint,
  unlike icon fonts (missing font = tofu boxes) or pasted PNGs.
  Composite icons fake their cutouts with a `cutout`-colored shape on
  top: pass `cutout="card"` on cards, `cutout="deep"` on deep pages.
  Shapes are named `ppt-craft-icon-<name>` (`-part` for composite
  pieces) so tests/checkers can locate them.
- `bullets(..., icons=[...])` replaces the plain square markers
  per point (a single string applies to every point, `None` elements
  fall back to the square); `cards3(..., icons=[...])` puts an icon
  in each card's top-right corner, colored to match the card's top
  strip with the title box narrowed to avoid overlap.
  `warning`/`cross` are always accent-colored (alert semantics);
  other icons follow the layout marker color. Without `icons`,
  both layouts emit exactly the old shapes.
- `references/design-spec.md` gains an icon section (semantics-first
  usage discipline); `references/pitfalls.md` §13 records the measured
  autoshape-adjustment semantics (star inner-radius ratio: default
  0.191 too skinny, 0.25 chunky and legible, ≥0.38 collapses into a
  pentagon — caught by render inspection, not by reading values;
  cross via MATH_MULTIPLY instead of a rotated CROSS whose bounding
  box overflows 1.41×).

Verified: purpose-built 3-slide decks in both default and dark themes
(icon sheet at 1.1in and 0.32in, bullets with icons, cards3 with
icons) — `check_pptx` PASS with zero WARNs in both themes; all 8
icons render-inspected in LibreOffice at both sizes in both themes
(recognizable, undistorted; bullets/cards pages no truncation or
overlap). Regression: both example decks regenerated in a scratch
copy — `check_pptx` PASS, per-slide shape counts and extracted text
identical to the committed v1.16.0 examples (default behavior
unchanged). pytest 59 → 65 (all icons generate with palette-only
fills in default+dark, checker zero palette WARN end-to-end in both
themes, bullets/cards3 wiring incl. alert color and card cutout,
unknown-name/size/length guards).
Residual: PowerPoint itself is not available on this machine, so
autoshape rendering is verified in LibreOffice only — GEAR_9/DONUT/
MATH_MULTIPLY adjustments are standard preset geometry, but a
PowerPoint open-check before a formal talk remains advisable.
Cutouts are overlay shapes, not boolean holes: an icon placed on a
non-`bg`/`card`/`deep` surface needs its `cutout` matched by hand.

## v1.16.0 — 2026-12-13

Slide-master background and layout footer (BACKLOG item 1):

- Background is masterized: `new_deck` writes the theme `bg` into the
  slide master; content slides inherit it (single-slide `p:bg` removed)
  and deep pages override with a per-slide `p:bg`. `bg_fill` no longer
  draws a full-slide rectangle — same color as the master means
  "inherit", any other color writes the slide background. On an
  external `Presentation()` whose master was never set, `bg_fill`
  still writes the slide background as a fallback.
- The standard footer ("current / total", bottom right) moved into a
  cloned layout, `ppt-craft-content`: the page number is an
  `a:fld type="slidenum"` field evaluated by the renderer in actual
  slide order, and `footer()` refreshes the layout's static
  " / total" text (last call wins deck-wide). `footer()`'s `page_no`
  argument is kept for call compatibility but no longer decides the
  displayed number — a wrong `page_no` can no longer print a wrong
  footer. Calling `footer()` on a plain Blank slide switches that
  slide onto the content layout. Cover/closing stay on Blank with no
  footer (LibreOffice 24.2 ignores `showMasterSp`, measured, so layout
  separation is the mechanism that works in both renderers).
- Still per-slide by design: the footer source note (differs per page,
  now drawn only when non-empty instead of an always-present empty
  textbox) and the variant page numbers of `image_side` /
  `section_divider` / `quote_page` / `image_full` (position/color
  follow the layout).
- `check_pptx` gained a master-surface check: master background color
  and the content-layout footer field/colors, reported on one summary
  line; pre-v1.16 decks without the structure get no new WARNs.
- `references/pitfalls.md` §12 records the measured python-pptx limits
  (read-only master/layout shapes, `follow_master_background` has no
  setter in 1.0.2, layout-part cloning recipe, `showMasterSp` ignored
  by LibreOffice).

Verified: same-content 5-slide deck before/after — shape counts
cover 5→4, toc 11→8, bullets 8→5, chart 8→6, closing 3→2; LibreOffice
renders differ only in the rightmost 1px edge column (the old
rectangle's antialiased edge) plus footer glyph antialiasing, footer
position pixel-identical in crop comparison. Both example decks
regenerated: `check_pptx` PASS with zero WARNs, extracted text
identical to v1.15.0 renders, per-page pixel diff exactly one edge
column (0.094% at 80 dpi). Dark and inkblue-windows decks render with
correct master background and readable layout footer. pytest 55 → 59
(master background + layout footer structure, note-only-when-nonempty
+ layout switching, external-Presentation fallback, shape-count
baseline; table-pagination and theme tests updated to the new footer/
background contract).
Residual: PowerPoint itself is not available on this machine, so the
layout clone and `slidenum` field are verified in LibreOffice +
python-pptx reopen only — both are standard OOXML, but a PowerPoint
open-check before a formal talk remains advisable. Decks that mix
themes in one file are still unsupported (theme state is process-level,
unchanged).

## v1.15.0 — 2026-12-12

Table auto-pagination beyond 8 rows (BACKLOG item 1):

- `deck_lib.table_page` now splits data rows over 8 into multiple pages
  (`TABLE_ROWS_PER_PAGE = 8`): every page repeats the header row, titles
  gain 「（1/N）」 / 「（续 i/N）」, footer page numbers increment, and the
  footer `total` is corrected by the extra pages — pass `page_no`/`total`
  as if the table occupied one page. Row height is fixed from the full
  page, so the short last page does not stretch its rows; banding follows
  the global row index. Return value: the slide itself for a single page
  (unchanged), a list of slides when paginated — callers shift later
  pages' `page_no` by `len(ret) - 1` and can attach notes per page.
  The single-page render core was extracted to `_table_slide` with
  identical geometry/fills.
- `references/design-spec.md` table rule updated (auto-pagination, return
  contract, page-number offset duty), including the density caveat below.

Verified: a purpose-built 5-slide deck (cover + 20-row table + closing)
generates 8+8+4 table pages with repeated headers, 「（续 2/3）」/「（续 3/3）」
titles and footers 2/5 → 4/5; all three table pages render-inspected in
LibreOffice (no truncation/overlap, banding continuous); `check_pptx`
PASS with full notes coverage. Regression is byte-level: a ≤8-row
`table_page` slide XML is SHA-256-identical to v1.14.0's
(`5bf42d80…`), both example decks still PASS with zero WARNs and rebuild
slide-XML-identical, so no example was regenerated. pytest 51 → 55
(parametrized 1/8/9/20 rows: page counts, per-page header + row split,
no data loss/reorder, continuation titles, footer correction).
Residual: a full 8-row table page measures 92% content occupancy and
trips the density WARN — pre-existing (the identical-geometry 8-row
single page warns the same way; the table bbox is a solid rectangle, so
the coarse occupancy model over-reads it). PASS is unaffected; the
expected WARN is now documented in design-spec rather than silenced by
shrinking row height.

## v1.14.0 — 2026-12-11

Chart internals follow the theme (BACKLOG item 1, closing the v1.5.0
residual risk):

- `chart_page` now colors every chart-internal element from PALETTE:
  tick labels / legend / axis title / data labels = `ink`, axis lines =
  `gray`, major gridlines = `line` (0.75 pt). Before this, only series
  fills and data labels were set, so axis labels, the unit title and the
  legend fell back to renderer-default black — on the dark theme they
  were black-on-near-black and unreadable (confirmed in a before-render).
- New `_chart_font` helper sets size + color + theme font on chart text
  (defRPr nodes), writing `a:latin` / `a:ea` / `a:cs` like `set_font`,
  so Chinese category names follow the theme font too. Legend and axis
  title are now explicitly 12 pt (previously renderer-default ~18 pt),
  matching the tick labels.
- `references/design-spec.md`: the "dark chart labels may be too dark,
  inspect before delivery" caveat is replaced by the shipped rule.

Verified: purpose-built 1-slide chart decks (2 series, unit, legend) in
all three themes render-checked in LibreOffice — dark axis labels /
legend / unit now clearly readable with subtle gridlines; default and
inkblue-windows show no visible degradation versus the before-renders.
`check_pptx` PASS on all three and on both example decks (zero WARNs);
the server-hardware example was regenerated (only `chart1.xml` + the
embedded-xlsx zip metadata changed) and its chart page render-checked;
the ai-tools example rebuilt byte-identical at XML level, so it was not
regenerated. pytest 48 → 51 (parametrized over the three themes: tick /
legend / axis-title / data-label RGB = theme ink, axis line = gray,
gridline = line, tick-label ea typeface = theme font).

## v1.13.0 — 2026-12-10

`big_number` size parameterization (BACKLOG item 1, design-research §6):

- `deck_lib.big_number(..., size=110)` — the main figure's point size is now a
  parameter. The default 110 keeps the exact historical geometry (verified:
  the default call's slide XML is byte-identical to v1.12.0's, same SHA-256).
  Talk-style decks can pass `size=150` (keynote tier; Apple keynotes measure
  150–200 pt). The unit size follows proportionally, `round(36 × size / 110)`
  (150 → 49 pt), and `size` is guarded to 40–200 pt — past 200 the
  description would be pushed into the footer.
- `size > 110` switches to a stacked layout: the number box widens to hug the
  estimated text width (same CJK-full-width / 0.55× estimator as
  `check_pptx.est_overflow`) and the description moves below the figure
  instead of sitting to its right. This is not cosmetic: at 150 pt,
  「8.76 小时 / 年」 measures ≈7.8" wide, so the old 7.2" box would wrap the
  unit onto a second line and collide with the right-hand description.
  Box heights are computed from real line height, so the density checker
  reads the page honestly.
- `references/design-spec.md` and SKILL.md updated: the "parameterization in
  BACKLOG" note is now the shipped rule.

Verified: default-call slide XML byte-identical to the pre-change build
(SHA-256 `8dce4e0a…`); a purpose-built 2-slide deck at `size=150` and the
`size=200` ceiling render-checked in LibreOffice — figure inside the canvas,
unit on the same line, description clear of the figure and above the footer;
`check_pptx` PASS on it with key-page occupancy 58% / 57% (no density WARN).
Both example decks still PASS with zero WARNs, and rebuilt examples are
slide-XML-identical to the committed ones (only the known chart-xlsx
zip-metadata diff), so no example was regenerated. pytest 45 → 48 (default
sizes/geometry unchanged, 150 pt keynote layout + proportional unit, size
range guard).

## v1.12.0 — 2026-12-09

Page-density / whitespace auto-measurement (BACKLOG item 1, design-research §2):

- `scripts/check_pptx.py` gains `union_area` + `is_key_page` + `slide_occupancy` +
  `check_density`: per page, the union area of shape bounding boxes clipped to
  the content band (x 0.67"–12.67", y 0.45"–6.9", footer excluded) as a fraction
  of the band (77.4 in²). Key pages (cover / section divider / quote / big
  number) WARN above 60%, ordinary content pages above 85% — WARN only, never
  FAIL. The checker prints a per-page occupancy summary line
  (`内容占用: p1 37%（关键页） · p2 53% · …`).
- Measurement rules, fixed in the `slide_occupancy` docstring and design-spec:
  full-slide background (bbox ≥ 95% of the canvas — `bg_fill` rects, full-bleed
  pictures) is excluded, otherwise every page would start at 100%; overlapping
  shapes count once (union), otherwise card pages would read over 100%; bbox
  overestimates whitespace inside text boxes, so the thresholds are calibrated
  to this coarse "stuffed-page detector" reading, not to exact whitespace.
  Key-page classification: no locked title (no ≥28 pt text box with top ≤0.85")
  or any run ≥90 pt (big_number's 110 pt figure); the title test ignores `left`
  so image_side's left-image variant still classifies as an ordinary page.
- `references/design-spec.md` records the checkable form of the whitespace rule
  and the measured calibration point: the example decks' densest ordinary pages
  are cards3/vs at 81%, only 4 points under the 85% line — anything denser than
  a card page trips the check, which is the point of it.

Verified: a purpose-built 2-slide validation deck — a stuffed ordinary page
(header + 5 stacked full-width text boxes) measures 90% and WARNs, a stuffed
key page (cover + a 12×2.4 in rect) measures 69% and WARNs; both render-checked
in LibreOffice and visibly stuffed. Both example decks still PASS with zero
WARNs (densest pages: cards3 81%, vs 81%, chart 75%, big_number 49% as a key
page). pytest 40 → 45 (union-area overlap cases, key-page classification incl.
image_side-left, background exclusion, stuffed pages end-to-end, example-deck
no-new-WARN regression). No layout code changed, so no example deck was
regenerated — rebuilt examples verified slide-XML-identical to the committed
ones (only the known chart-xlsx zip-metadata diff).

## v1.11.0 — 2026-12-08

Title-quality heuristic check (BACKLOG item 1, design-research §1/§4):

- `scripts/check_pptx.py` gains `title_quality_issue(title)` + `check_title_quality`:
  content-page titles (same locked-header identification as the v1.10.0 line
  check, now shared via `find_content_title`) get two WARN-only findings —
  effective length ≤ 6 chars → 「标题过短」 (topic word, not a conclusion
  sentence), and no verb-like word and no quantified number (Arabic digits /
  Chinese numerals / % / ‰ / 倍) → 「标题缺少动词/量化数字」. Structural
  page titles (目录/大纲/议程/附录) are exempt. The verb list is deliberately
  narrow and prefers false negatives over false positives: single-character
  verbs are limited to 「懂」 and 「是」 — 管/排/差/看/选/做/靠/省/赚/花/赢
  all collide with nouns （管理/安排/差距/看法/选择/做法/可靠/省份/赚钱/
  花费/赢利） and were dropped after a real test failure (「供应链管理现状」
  slipping through on 「管」); the example decks' titles that used those
  verbs pass via other signals (numerals or two-character verbs).
- `references/design-spec.md` records the heuristic as the checkable form of
  the action-title rule; SKILL.md's checker list and test inventory updated.

Verified: a purpose-built 6-slide validation deck — 「市场情况」 WARNs as too
short, 「用户画像与行为特征」 WARNs as verb/number-less, the TOC page
「目录」 is exempt, and conclusion titles （内存带宽而非容量决定大模型推理
上限 / 99.9% 可用性，翻译成时间） pass clean; the deck renders in
LibreOffice with no truncation/overlap. Both example decks still PASS with
zero WARNs — no new false positives. pytest 37 → 40 (heuristic positive/
negative cases ×6 each + end-to-end checker run + example-deck no-new-WARN
regression). No layout code changed, so no example deck was regenerated.

## v1.10.0 — 2026-12-08

Design-system upgrades from the v1.9.0 research (`references/design-research.md`):

- `deck_lib.cover_hero(prs, title, subtitle, meta)` — keynote-style cover
  variant: title steps 72 / 66 / 60 pt by length (≤12 / ≤18 / longer chars),
  subtitle demoted to a quiet 22 pt line, nothing else on the page. The
  regular `cover` is untouched; hero is for short titles that can carry a
  page alone.
- `section_divider(..., sections=N)` — optional chapter progress dots in the
  footer row (current chapter in accent, the rest dimmed, `SECTION NN` label
  shifted right of the dots). `sections` ≤ 8; omitting it produces output
  identical to before.
- `check_pptx.py` title-line check: a content page's title (identified by the
  locked header position, ≥28 pt) estimated at more than 2 lines now WARNs —
  the checkable form of the consulting action-title rule and Duarte's
  three-second test. WARN only; length is ultimately a content call.
- `references/design-spec.md` gains the checkable formulations of
  one-idea-per-slide / action titles / whitespace ratios, the cover-hero and
  progress-dot specs, the hero size tier's place outside the body type scale,
  and the chart read-out rule (first annotation says what to look at).

Verified: a 5-slide validation deck (hero cover, two progress dividers,
bullets, closing) PASSes with no title WARN; dividers render with the correct
dot highlighted on each chapter. Regression is byte-level: both example decks
rebuilt with the new code have slide and chart XML identical to the v1.9.0
builds (the only differing part is the chart's embedded-xlsx zip metadata,
the known benign diff), and the checker reports zero WARNs on both — the new
title check does not misfire on real decks. pytest 34 → 37 (hero size tiers,
progress dots + guard + no-dots regression, long-title WARN via subprocess).

## v1.9.0 — 2026-12-08

Research-driven layouts. A six-direction design study (Duarte, Presentation Zen,
Airbnb/Sequoia, consulting style, 2026 trends, Apple keynotes) landed as
`references/design-research.md` — every finding written as principle → concrete
ppt-craft change → source link — and its follow-ups were queued into BACKLOG.md
ahead of the older items. This release ships the three highest-frequency page
types the study identified:

- `deck_lib.timeline_page(prs, title, events, page_no, total, kicker=None)` —
  horizontal timeline, 2–6 equidistant nodes on a neutral axis line; dates in a
  row above the axis (accent, bold), event name + one-line description below.
  Dates all sit on one side by design: alternating above/below labels collide
  with the locked header on this grid.
- `deck_lib.quote_page(prs, quote, attribution, page_no, total, dark=True)` —
  one-idea-per-slide keynote page: deep background, oversized accent quote
  mark, 40 pt quote (auto-steps down to 32 pt past 60 chars, 28 pt past 100),
  attribution with an accent rule. `dark=False` gives the light variant.
- `deck_lib.kpi_band(prs, title, kpis, page_no, total, kicker, source, points)` —
  3–5 metrics in a ruled band (label / 44 pt value / delta), standalone or
  combined with ≤2 takeaway bullets below. The TAM/SAM/SOM and quarterly-review
  page type; the spec requires bottom-up numbers and a sourced footer.
- `references/design-spec.md` gains the three layout specs; SKILL.md's layout
  list grows to 16.

Verified: a purpose-built 5-slide deck (4-node and 3-node timelines, quote,
standalone and combined KPI bands) PASSes the checker with no layout warnings;
all five pages render-inspected in LibreOffice (nodes aligned on the axis,
quote inside its frame, KPI values untruncated, combined-mode bullets clear of
the footer). pytest 30 → 34 (node equidistance/alignment, node-count guard,
quote size step-down, KPI mode guards). No existing component changed, so the
two example decks are unaffected.

## v1.8.0 — 2026-12-08

Iteration backlog + a measured Marp quickstart:

- `BACKLOG.md` (new, repo root) — the iteration queue the daily rounds draw from, top-down, one item per round. Six queued items, each with a goal and hard acceptance criteria: chart color theming (fixes the v1.5.0 dark-theme axis-label residual risk), table auto-pagination beyond 8 rows, slide-master background/footer migration (with an explicit feasibility gate), an autoshape icon set, a PptxGenJS prototype to fact-check `routes.md`, and a timing-XML animation feasibility study. Completed items (v1.6.0–v1.8.0) are recorded at the bottom.
- `references/routes.md` gains a hands-on Marp section: the mapping from this skill's outline format (conclusion-sentence titles, ≤3 bullets, speaker notes) to Marp markdown, the exact commands, and measured results. `examples/marp-quickstart.md` is the working 3-slide template.
- Measured on this machine (marp-cli 4.5.1 via npx, Node 24): HTML export works end-to-end — 3 slides as 3 `<section>`s, conclusion titles intact, speaker-note comment text carried into the HTML. PPTX export needs a browser engine (none installed system-wide; it only ran with `CHROME_PATH` pointed at puppeteer's chrome-headless-shell), and the product confirms the comparison table first-hand: every slide is a full-page background image (`<p:bg>` blip fill, one PNG per slide in `ppt/media`), with **zero shapes and zero text nodes** — not editable, exactly as documented. Non-interactive runs need `--no-stdin` or the CLI blocks on stdin.
- No library or checker code changed in this release; both example decks are untouched and still PASS, pytest still 30.

## v1.7.0 — 2026-12-08

Speaker notes as a first-class part of the build:

- `deck_lib.add_notes(slide, text)` — writes the slide's speaker notes (one paragraph per line). SKILL.md gains the notes writing spec: three required ingredients per page — what to say (spoken expansion, examples, transitions; never a copy of the on-slide text), a timing hint, and data provenance for chart/table pages (mirroring the footer attribution).
- Both example builders now write notes for every slide: the talk-style deck gets delivery notes (opening hook, timing, where the chart numbers come from), the reading-style deck gets reviewer notes (estimating basis, decision asks). Notes coverage reads back 7/7 and 9/9 via python-pptx.
- `check_pptx.py` reports notes coverage (`备注覆盖: X / N`) and WARNs when a deck is not fully covered — WARN only, never FAIL: a handout deck without notes is still deliverable.
- Verified: both rebuilt example decks PASS with full coverage; pytest grows to 30 (notes roundtrip through save/reopen; checker prints 0/N coverage yet still exits 0 on a notes-less deck). Regression vs the v1.5.0 baseline: every slide XML is byte-identical — notes live in their own parts (`notesSlides`, `notesMaster` + its theme part), with only slide `.rels` and `[Content_Types].xml` gaining the corresponding registrations. Render spot-check of the chart page is unchanged.

## v1.6.0 — 2026-12-08

Slide transitions, written at the XML layer (python-pptx has no transition API):

- `deck_lib.set_transition(slide, kind, duration_ms)` — kinds `fade` / `push` / `wipe` / `cover` / `none`, plus `apply_transitions(prs, kind, duration_ms)` to stamp one transition on every slide after the deck is built. The `<p:transition>` element is inserted at the one schema-legal position (after `cSld`/`clrMapOvr`, before `timing`/`extLst`); a misplaced element makes PowerPoint declare the file corrupt, so position is treated as a hard constraint, not a detail. `spd` is derived from duration (<800 ms fast / <2000 ms med / else slow), `dur` carries the milliseconds. Re-calling replaces rather than stacks; `none` removes. Transitions are strictly opt-in: a deck that never calls these functions contains no transition element at all.
- `check_pptx.py` validates transition structure when present: element position order, exactly one child from the ECMA-376 transition set, and `dir`/`spd`/`dur` enum sanity — violations FAIL; no transition is not a finding.
- Verified: a purpose-built 3-slide deck (fade 1200 ms / push 600 ms / none) — unzipped XML checked element-by-element (position sequence `cSld < clrMapOvr < transition`, attributes, child kinds), reopens in python-pptx, converts in LibreOffice without error, and passes the checker; two deliberately corrupted decks (transition moved before `cSld`; illegal `<p:spin>` child) both FAIL with the designed messages. pytest grows to 28 (element presence/order, kinds + `none`, whole-deck apply, unknown kind raises, checker catches a misplaced transition via subprocess). Regression: both example decks rebuilt with the new code are byte-identical in every part except the chart's embedded-xlsx zip metadata (the same known diff as v1.5.0); no slide XML changed.
- Verification boundary, stated plainly (also pitfalls §11): transitions are a playback-time effect and are invisible in PDF/image exports. Verification stops at XML structure + reopen + LibreOffice compatibility — the effect has **not** been seen playing in PowerPoint on this machine; check it in PowerPoint before a real talk.

## v1.5.0 — 2026-12-08

Theme system: palette + fonts become presets, components go theme-driven, the checker follows the deck's theme.

- `deck_lib.THEMES` with three presets — `default` (unchanged colors/fonts), `inkblue-windows` (Microsoft YaHei + deep blue #0F4C81, white page, for Windows/PowerPoint delivery), `dark` (near-black page #15171C, brightened primary/secondary/accent for legibility). `new_deck(theme=...)` selects a preset (or a custom dict); calling it with no argument is exactly the legacy behavior.
- Every palette gains three "dark-surface" role keys — `deep` / `on_deep` / `on_deep_dim` — used by cover, section divider, closing, table header, VS badge and the image title bar. In default and inkblue-windows they equal primary/bg/line, so existing output is unchanged; in dark they keep dark pages readable (page `bg` itself is dark there and can no longer double as the light text color).
- `set_font`'s font name is now resolved at call time from the active theme (a def-time default argument would have frozen the default theme's font).
- Theme name is stamped into the deck's core properties (`keywords = ppt-craft-theme:<name>`). `check_pptx.py` picks its palette set by theme — order: `--theme` flag > core-properties marker > `default`; unknown themes skip the palette check with a WARN. The default theme's hex set is identical to v1.2.0's `PALETTE_HEX`, so pre-theme decks validate exactly as before.
- Verified: inkblue-windows and dark decks (4 slides each) PASS with zero findings under auto-detected themes; forcing `--theme default` on the dark deck produces palette WARNs as designed. Default regression is byte-level: both example decks rebuilt with the new code have slide/chart XML identical to the v1.4.0 build (only core-properties keywords and the chart's embedded-xlsx zip metadata differ), and render spot checks match. pytest grows to 23 (presets complete, default = legacy values, dark applied + marked, YaHei written to `a:ea`, unknown theme raises, checker/theme integration via subprocess).
- Residual risks: the windows preset's YaHei isn't installed on this Linux box, so its render check used a fallback font (on Windows it renders natively); chart axis tick labels follow renderer defaults (not theme-set), so dark-theme chart pages need a render check for axis-label contrast; theme state is process-global — build one deck fully before switching themes.

## v1.4.0 — 2026-12-08

Image layouts in `deck_lib.py` (now 13 components), all fed through one cover-crop helper:

- `add_image_cover` — cover-crop image placement via python-pptx crop attributes (DrawingML `srcRect`), no pre-cropping and no distortion: the wider dimension is center-cropped so the visible region's aspect exactly matches the target box. The code comment records why crop beats PIL pre-cropping (single stored copy, re-boxing only changes crop values).
- `image_full` — full-bleed image page with a translucent dark title bar (primary at 78% opacity via an `a:alpha` element, since python-pptx has no fill-alpha API) carrying a 28 pt title + one caption line.
- `image_side` — image sidebar page: full-height image at 5.75 in (≈43% width) on either side (`side="left"/"right"`), header and footer kept inside the text column so nothing overlaps the image.
- `gallery4` — 2×2 gallery page, each cell cover-cropped (5.85×2.02 in) with a one-line caption.
- `references/design-spec.md`: image-layout spec section (cover-crop is the only way in; title-bar discipline; sidebar and gallery rules). SKILL.md layout list gains the three image layouts.
- Verified: a purpose-built 5-slide deck (PIL test images with circles/crosshairs at 4:3, 2:3 and an extreme 3:1 panorama, plus a real illustration) passes `check_pptx.py` with zero findings; LibreOffice render inspection of all 5 pages confirms circles stay round under every crop, the translucent bar doesn't hide subjects, and captions are untruncated. Both example decks still PASS. pytest grows to 17 (crop-math assertions for wide/tall/flat-box cases + image-layout build test). Note: two new crop tests initially failed on wrong expectations in the test itself (crop direction inverted); the library math was confirmed correct against the renders and the tests were fixed — recorded here for honesty.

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
