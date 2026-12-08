# PPT 生成路线对比与选型

调研日期：2026-12-08。结论先行：**默认 python-pptx 原生生成**；场景变了再换路线。

## 对比表

| 路线 | 产物可编辑性 | 能打开已有 pptx | 图表 | 上手成本 | 适用 |
|---|---|---|---|---|---|
| **python-pptx**（Python） | 原生形状/文本/图表，全可编辑 | ✅ 可作模板填充 | 原生图表（add_chart） | 中：版式全靠代码，无溢出校验 | 数据驱动、批量、模板填充、课程/报告（**默认**） |
| **PptxGenJS**（Node/浏览器） | 原生，全可编辑 | ❌ 只能从零建 | 原生图表/表格 | 中：API 更顺手，支持 SVG、HTML 转 PPTX、图片 contain/cover | JS 栈内嵌、前端项目、需要 SVG |
| **Apache POI (XSLF)**（Java） | 原生 | ✅ | 有限 | 高：API 冗长 | 只有 Java 后端时才考虑，一般不推荐新项目用 |
| **模板 XML 直改**（解包 OOXML） | 保持模板原样 | ✅（这就是它的用途） | 保持原图表，改数据需动 chart XML | 高：要懂 OOXML 结构 | 品牌模板必须像素级保真时的改字/换图 |
| **Marp**（Markdown） | ❌ PPTX 为整页图片（实验性 editable 模式需 LibreOffice 且丢备注） | ❌ | 代码块/图片 | 低：一份 md 一条命令 | 快速出活、文档型分享、PDF 交付 |
| **Slidev**（Markdown+Vue） | ❌ PPTX 为整页图片 | ❌ | 代码高亮强 | 中：需 Node/Vite | 开发者技术分享、现场演示（交付物是网页/PDF） |
| **reveal.js**（HTML） | 无 PPTX 导出（只有浏览器打印 PDF） | ❌ | 靠 JS 库 | 高：全手写 HTML/CSS | 高度定制的网页演示 |
| **HTML 截图嵌入** | ❌ 整页一张图 | ❌ | HTML 图表截图 | 中：设计自由度最高 | 视觉上限优先且明确不需要编辑时兜底 |

## 选型口诀

1. 要交付可编辑 .pptx → python-pptx（Python 环境）或 PptxGenJS（JS 环境），二选一，不要混用。
2. 要改现成模板 → python-pptx 打开改；模板保真要求极高 → XML 直改。
3. 交付物是网页或 PDF、听众看现场演示 → Slidev / Marp / reveal.js，别绕回 PPTX。
4. 有人说「先用 AI 产品（Gamma 类）生成再导出」：导出 PPTX 往往版式走样且订阅付费，
   只学它「先大纲后成页、卡片式排版」的产品思路，不作为生产路线。

## Marp 实操（2026-12-08 本机实测）

什么时候用：只要网页/PDF 交付、要快、内容以文字为主时，Marp 是最省事的路线。
从本 skill 的大纲（结论句标题 + ≤3 支撑点）转 Marp 几乎是逐行对应：

| 本 skill 大纲 | Marp markdown |
|---|---|
| 一页 | 一段 markdown，页间用 `---` 分隔 |
| 结论句标题 | 页首 `#`（封面级）或 `##`（内容页） |
| 支撑点 ≤3 条 | 无序列表，逐条对应 |
| 演讲者备注（讲什么/时长/出处） | HTML 注释 `<!-- 备注：… -->` |
| 页码 | front-matter 里 `paginate: true` |

最小模板就是仓库里的 `examples/marp-quickstart.md`（3 页，可直接改内容套用）。
命令（本机实测环境：Node 24 + marp-cli 4.5.1，经 npx 拉取）：

```bash
npx -y @marp-team/marp-cli --no-stdin deck.md -o deck.html        # 网页版
npx -y @marp-team/marp-cli --no-stdin deck.md --pptx -o deck.pptx  # PPTX（见下方红线）
```

实测结论（2026-12-08，本机真跑，非文档转述）：
- HTML 导出成功：3 页 = 3 个 `<section>`，结论句标题齐全；备注注释的文本被
  带进 HTML 产物（演讲者视图可用）。
- PPTX 导出需要一个浏览器内核（Chrome/Edge/Firefox）做渲染，本机无系统浏览器，
  靠 `CHROME_PATH` 指向 puppeteer 的 chrome-headless-shell 才跑通；无此环境时
  PPTX 导出直接失败，HTML 导出不受影响。
- PPTX 产物逐项验过：**每页是整页背景图**（slide 的 `<p:bg>` 图片填充 +
  每页一张 PNG media），形状数 0、文本节点 0——与对比表的判断一致：
  不可编辑、不可改字。交付前必须向用户说清，要可编辑就回 python-pptx 路线。
- 坑：非交互环境跑 marp-cli 要加 `--no-stdin`，否则它会等 stdin 输入挂住。

## 关键事实与来源

- python-pptx vs PptxGenJS 逐项功能矩阵（打开已有文件、SVG、图片模式、文本拟合等）：
  jack-tar-deckhand 项目的技术选型报告（GitHub，SteveGJones/jack-tar-deckhand，
  research/03-pptxgenjs-vs-python-pptx.md，2026-03-29）。其中称 python-pptx 自
  2024-08 后无新 release——本机实测 PyPI 可装 1.0.2，功能稳定，维护节奏慢但够用。
- PptxGenJS 4.0.1（2025-06-26），零运行时依赖，Node/浏览器/React 均可跑：同上报告；
  另见 slideforge.dev《Presentation API Comparison 2026》。
- 业界架构共识（Zylos Research，2026-07-03）：模板保真走「解包 XML 原位编辑」，
  从零生成走生成库，且必须有「渲染→目检」的 QA 环，不能只信生成步骤；
  该文称 Anthropic 官方 pptx skill 亦采用此架构（未独立核实官方 skill 原文）。
- Marp/Slidev 的 PPTX 均为整页预渲染图片、文字不可编辑；Marp 实验性
  `--pptx-editable` 需 LibreOffice 且丢失演讲者备注：lookbk.dev 三方对比
  （Slidev vs Marp vs reveal.js，依据各项目 README/文档整理，2026-12 抓取）。
- ppt-master（GitHub hugohe3/ppt-master，humanize-ppt 的下游渲染器之一）的可迁移做法：
  源材料先转 Markdown → 设计规格先确认 → 逐页手写 SVG → 转 DrawingML 原生对象。
  其「先规格后逐页、规格锁定后每页重读」纪律值得借鉴到代码生成路线：
  本 skill 对应为「大纲先行 + deck_lib 组件锁定版式」。（只读审计，未运行其代码。）
