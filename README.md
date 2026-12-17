# ppt-craft

An end-to-end **PPT production skill** for AI agents that actually renders: it turns a topic or source material into a real, editable `.pptx` — not just an outline.

Default route: [python-pptx](https://python-pptx.readthedocs.io/) generating **native shapes and native charts** (the file stays fully editable in PowerPoint), wrapped in a fixed design system (grid / type scale / palette) and a mandatory verify loop.

## Why

Most "AI makes slides" workflows stop at an outline, or export slide images that can't be edited. ppt-craft is the production layer:

- **Native objects only** — real text boxes, shapes and charts; no screenshot slides passed off as editable decks.
- **A design system, not vibes** — 12-column grid, 4-step type scale (54/32/20/14 pt), 60-30-10 three-color palette, locked header positions.
- **East-Asian font safe** — every run writes both `a:latin` and `a:ea` typefaces, so Chinese text doesn't silently fall back to a wrong font.
- **Verify before delivery** — a structural checker (page count, 16:9 canvas, placeholder leftovers, out-of-bounds shapes, estimated text overflow, missing EA fonts) plus a render-and-eyeball pass. Fail means fix the generator, not the artifact.

## Repository layout

```
.
├── SKILL.md                  # the skill itself: workflow, route selection, hard constraints
├── BACKLOG.md                # iteration queue (daily rounds take items top-down)
├── references/
│   ├── routes.md             # six generation routes compared (python-pptx, PptxGenJS, Marp, Slidev, HTML→image, …)
│   ├── design-spec.md        # grid / type scale / palette / chart rules / density guide
│   └── pitfalls.md           # field-tested pitfalls: EA fonts, 4:3 default canvas, chart labels, export fidelity, …
├── scripts/
│   ├── deck_lib.py           # layout component library (cover, TOC, section divider, bullets, 3-cards, native table, vs, native chart, big number, full-bleed image, image sidebar, 2×2 gallery, closing) + slide transitions via raw XML + 8-icon autoshape library (theme-colored, no external images)
│   ├── check_pptx.py         # structural checker for generated .pptx files (incl. transition + animation timing structure)
│   ├── build_example.py      # builds example deck 1
│   └── build_example2.py     # builds example deck 2
├── examples/
│   ├── server-hardware-intro.pptx   # example 1: 7-slide talk-style deck (verified, full speaker notes)
│   ├── ai-tools-selection.pptx      # example 2: 9-slide reading-style deck (verified, full speaker notes)
│   └── marp-quickstart.md           # Marp-route template (3 slides, HTML export verified)
├── prototypes/pptxgenjs/   # PptxGenJS route prototype: same 7-slide outline as example 1, native-object verification (see routes.md)
├── prototypes/animation-timing/  # entrance-animation timing-XML spike: one text box, click fade (see pitfalls §14)
├── tests/
│   └── test_deck_lib.py      # pytest: EA-font nodes, canvas size, all 13 layouts build, cover-crop math
├── requirements.txt
└── LICENSE                   # MIT
```

## Examples

| Deck | Style | Pages | Demonstrates |
|---|---|---|---|
| `examples/server-hardware-intro.pptx` | Talk (演讲型） | 7 | cover, TOC, bullets + side diagram, 3-cards, native chart, big number, closing |
| `examples/ai-tools-selection.pptx` | Reading （阅读型） | 9 | the above plus section dividers, native table page, vs comparison page |

Rebuild them with `scripts/build_example.py` / `scripts/build_example2.py`, and verify with `scripts/check_pptx.py`. Run the component tests with `.venv/bin/python -m pytest tests/ -q` (after `pip install pytest`).

`examples/marp-quickstart.md` is the Marp-route quickstart (3 slides, same outline format); its HTML export is verified end-to-end — see the Marp section in `references/routes.md`. `prototypes/pptxgenjs/` rebuilds example 1's outline with PptxGenJS 4.0.1 to verify that route (native text/chart objects, no way to open existing files, uncompressed zip packaging) — see the PptxGenJS section in `references/routes.md`. The iteration queue for future releases lives in `BACKLOG.md`.

## Quick start

```bash
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt

# build the example deck (7 slides)
.venv/bin/python scripts/build_example.py

# run the structural checker on any deck
.venv/bin/python scripts/check_pptx.py examples/server-hardware-intro.pptx
```

Render inspection (optional, needs LibreOffice):

```bash
soffice --headless --convert-to pdf examples/server-hardware-intro.pptx --outdir /tmp/qa
pdftoppm -png -r 60 /tmp/qa/server-hardware-intro.pdf /tmp/qa/page
```

## Use as an agent skill

Copy this repository into your agent's skills directory (e.g. `~/.claude/skills/ppt-craft/` or your `custom-skills/` folder). The agent reads `SKILL.md` and follows its six-step workflow:

1. **Align** — audience, slide budget, deliverable format, brand constraints, data sources.
2. **Outline first** — every slide title is a conclusion sentence, not a topic label.
3. **Pick layouts** — one primary layout per slide, from the component library.
4. **Generate** — compose with `deck_lib.py`; never hand-place raw coordinates.
5. **Verify** — `check_pptx.py` must PASS, then render and inspect every page.
6. **Iterate** — fix the generator code and regenerate; never patch the output file directly.

### Division of labor

If you also use a narrative-design skill (e.g. `humanize-ppt`: talk structure, per-slide media decisions, delivery QA), that layer decides *what to say*; ppt-craft is the layer that *builds the file*. They chain: narrative plan → ppt-craft renders → narrative QA. If you only need the file, use ppt-craft alone.

## Design system (summary)

| Item | Rule |
|---|---|
| Canvas | 16:9, 13.333 × 7.5 in |
| Grid | 0.67 in margins, 12 columns, locked header |
| Type scale | Display 54 / Title 32 / Body 20 / Caption 14 pt |
| Palette | 3 colors in 60 / 30 / 10 proportion, no fourth color |
| Charts | native `add_chart` only — never fake charts from rectangles or screenshots |
| Fonts | set via `deck_lib.set_font()` so `a:ea` is always written |

Full spec: [references/design-spec.md](references/design-spec.md).

## Limitations

- Animations are one measured tier only: click-triggered fade entrance
  (`deck_lib.add_entrance`, hand-written timing XML) plus slide transitions
  (`set_transition`); other presets/triggers are unverified and rejected.
  Playback in PowerPoint itself is not verified on this machine — check
  before a real talk (see `references/pitfalls.md` §11/§14).
- LibreOffice rendering differs slightly from PowerPoint; do a final check in PowerPoint before important deliveries.
- The overflow check is a heuristic estimate — it complements, not replaces, visual inspection.
- CJK font and palette are theme-driven: `new_deck(theme="inkblue-windows")` switches to Microsoft YaHei + deep blue for Windows delivery, `theme="dark"` gives a dark deck; the no-arg default is unchanged from earlier versions.

## License

[MIT](LICENSE)
