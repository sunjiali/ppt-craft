# Animation timing spike (v1.19.0)

Feasibility spike for entrance animations: one slide, one text box, one
click-triggered fade (700 ms), everything else static. `build_spike.py`
hand-writes the `p:timing` tree (python-pptx has no animation API) and
emits `fade-spike.pptx` (committed as evidence).

```bash
.venv/bin/python prototypes/animation-timing/build_spike.py
.venv/bin/python scripts/check_pptx.py prototypes/animation-timing/fade-spike.pptx
```

Verdict and the minimal implementation path: `references/pitfalls.md` §14.
This prototype is research evidence, not part of the component library —
`deck_lib` gained no animation API this round; only the checker learned to
validate `p:timing` structure when present.
