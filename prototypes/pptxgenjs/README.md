# PptxGenJS 路线原型

与 `examples/server-hardware-intro.pptx` 同一份 7 页大纲、同默认色板/字阶，
用 PptxGenJS 4.0.1（Node）生成原生可编辑 PPTX，验证 `references/routes.md`
对该路线的判断。原型只做验证，不进主线组件库；实测结论见 routes.md
「PptxGenJS 实操」节。

```bash
cd prototypes/pptxgenjs
npm install        # 装 pptxgenjs 4.0.1（node_modules 不入库）
npm run build      # → server-hardware-intro-pptxgenjs.pptx
cd ../..
.venv/bin/python prototypes/pptxgenjs/verify.py   # python-pptx 对象级统计对比
.venv/bin/python scripts/check_pptx.py \
  prototypes/pptxgenjs/server-hardware-intro-pptxgenjs.pptx --expect-pages 7
```
