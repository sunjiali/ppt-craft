---
name: ppt-craft
description: >-
  End-to-end PPT production skill that actually renders: turns a topic or
  source material into a real, editable .pptx (default route: python-pptx
  native shapes + native charts), with a fixed grid/type-scale/palette
  design system, an East-Asian-font-safe text pipeline, and a mandatory
  verify loop (structural check script + LibreOffice render inspection).
  Use when the user asks to 做PPT / 生成PPT / make slides / 把这份材料做成
  PPTX and wants the file itself, not just an outline. For talk-first
  narrative design (AST outline, per-page media decisions, post-render
  演讲体检), use humanize-ppt first — see 分工 below.
version: 1.32.0
license: MIT
---

# PPT Craft — 做得出文件的 PPT 制作

Humanize PPT 负责「讲什么、怎么讲」（叙事大纲 + 演讲体检，**不渲染**）；
PPT Craft 负责「做出来」（选型 → 代码生成原生 PPTX → 结构校验 → 渲染目检 → 迭代）。
两者可串联：humanize-ppt 出 `slide_plan.json` → 本 skill 按 plan 渲染 → humanize-ppt 跑 `--qa-from` 体检。
用户只要文件、不要演讲叙事设计时，直接用本 skill，不要先绕 humanize。

## 主推路线（一句话）

**默认：python-pptx 从零生成原生可编辑 PPTX**（真实形状 + 原生图表，交付后用户能在
PowerPoint 里继续改）。其余路线按场景切换，完整对比见 `references/routes.md`：

| 场景 | 路线 |
|---|---|
| 通用交付、数据报告、课程课件（默认） | python-pptx 原生生成（本 skill 的 `scripts/deck_lib.py`） |
| 改用户给的现成 .pptx 模板（换字、套版） | python-pptx 打开模板改 run 文本；大改版式则解包 XML 直改（见 pitfalls） |
| JS/前端栈项目内嵌生成 | PptxGenJS（零依赖、支持 SVG、HTML 转 PPTX；但打不开已有 pptx） |
| 只要网页演示 / 不需要可编辑 PPTX | Slidev（代码多的技术分享）/ Marp（一份 Markdown 快速出活）/ reveal.js（高度定制） |
| 视觉上限优先、可接受整页图片 | HTML/CSS 设计 → 无头 Chrome 截图整页嵌入（**不可编辑，只作兜底**） |

红线：Markdown 工具（Marp/Slidev）导出的 PPTX 本质是整页图片，文字不可编辑——
交付前必须向用户说清，不要把图片版冒充可编辑版。

## 工作流（六步，不许跳步）

### 1. 需求对齐（动手前先定死五件事）
- 受众与场景：演讲型（现场讲，字少图大）还是阅读型（发出去自己看，信息密度可高）？
- 页数预算与时长：演讲型约 1 页/1–2 分钟；阅读型按信息块数定。
- 交付格式：可编辑 PPTX（默认）/ PDF / 网页。
- 品牌约束：有无模板、主题色、Logo；没有就用本 skill 默认设计系统。
- 数据来源：图表数据从哪来——数字必须有出处，不许编造。

### 2. 大纲先行（先文字，后版式）
先写全篇的 **Big Idea 一句**（Duarte：完整句，说清主张与利害，封面副题
默认承载它），再写纯文字大纲：每页一行 = **结论句标题**（不是话题词，
是完整判断句，如「内存带宽而非容量决定大模型推理上限」）+ 3 个以内支撑点。
标题写不出结论句，说明这页没想清楚，先改大纲不要开工渲染。
融资类 deck 按 Sequoia 十问排大纲（purpose 一句 → 问题 → 方案 → why now →
市场潜力（自下而上）→ 竞争与替代 → 商业模式 → 团队 → 财务 → 愿景），
出处与逐条对应见 `references/design-research.md` §3。

### 3. 版式选型
从 `scripts/deck_lib.py` 的版式组件里选，每页只用一种主版式：
封面（另有 cover_hero 大字变体，标题 ≤18 字、只要一句副题时用）/ 目录 /
章节过渡（可带 sections 章节进度圆点）/ 左文右图 / 上标题下三卡 / 原生表格页（数据行 >8 自动分页、重复表头）/ 对比页 /
图表页（原生图表+右侧注解，`kind=` column 竖柱默认 / bar 横条 / line 折线）/ 大数字页（size 参数：默认 110 pt，演讲型可传 150 keynote 档）/ 全幅图片页 / 图文侧栏页 / 四宫格图页 /
时间线页 / 大引言页 / KPI 指标带页 / 结尾页。要点/卡片标记可用图标形状库
（`bullets/cards3` 的 `icons=` 参数，8 个主题色 autoshape 图标，见下）。图片一律走 `add_image_cover`
裁剪填充，不许拉伸贴图。
版式清单与网格参数见 `references/design-spec.md`。

### 4. 生成
用 `deck_lib.py` 组件拼页，不裸写坐标。硬约束（细节见 design-spec）：
- 画布 16:9：`prs.slide_width = Inches(13.333)`，`slide_height = Inches(7.5)`（python-pptx 默认 4:3，必须手动改）。
- 全 deck 同一网格：页边距 0.67"，12 列网格，标题位置锁定。
- 字阶只用四档：Display 54 / Title 32 / Body 20 / Caption 14（pt）；正文不低于 18 的等效可读性，脚注可到 12–14。
- 配色三色 60/30/10：主色 + 中性 + 强调，全 deck 不许出现第四种彩色。
  浅底上的强调色文字用 `color="accent_text"`（v1.29.0：accent 橙压
  浅底只有 2.5–2.8:1，过不了 WCAG 大字 3:1 线；accent 本色只管
  填充与深底大字，实测表见 design-spec「文本对比度」节）。
- 中文字体必须走 `deck_lib.set_font()`（同时写 `a:latin` 与 `a:ea` 东亚字体节点，
  只写 `font.name` 中文不生效——见 pitfalls 第 1 条）。
- 图表用原生图表（`add_chart`），不许用矩形拼假图表、不许截图贴图冒充。
  数值格式与值轴界走 `chart_page(value_format=, axis_min=, axis_max=,
  axis_major=)`（v1.28.0）：百分比传 `"0%"`（数据存 0.35）、大数
  `"#,##0"` 或 `'0.0,,"M"'`，格式同时作用于数据标签与值轴刻度；
  柱/条形图 `axis_min>0` 是截断轴，check_pptx 会 WARN，须自觉选择
  并在注解/备注说明（折线不报），口径见 design-spec 图表节。
  看构成用 `chart_page(kind="stacked_bar")` 横向堆积条（v1.31.0，
  优先于饼图）：系列即段、≤4 段（>4 报错，先合并小项为「其他」），
  段序/图例序与传入一致，数据标签段内居中且标签色逐段按对比度
  自动选；段占比太小（约 <5%）标签会溢出段宽，目检留意。
- 主题：`new_deck(theme=...)` 选预设——`default`（默认，墨蓝+Noto Sans CJK）/
  `inkblue-windows`（微软雅黑+深蓝，给 Windows 交付）/`dark`（深底浅字）。
  主题 = 一组配色 + 中英文字体，组件全部从主题取色取字体；无参调用与旧版
  行为逐色一致。主题是进程级状态：一个 deck 建完再切下一个。主题名会写进
  deck 的 core properties（`ppt-craft-theme:<名>`），校验器据此选色板。
- 转场（可选）：全部页建完后 `apply_transitions(prs, "fade")` 整 deck 统一设置，
  或 `set_transition(slide, kind)` 逐页设；kind ∈ fade/push/wipe/cover/none。
  python-pptx 无此 API，组件直接写 slide XML 的 `p:transition` 元素——位置插错
  PowerPoint 会判文件损坏（见 pitfalls 第 11 条）。转场只在放映时可见，
  PDF/图片导出看不到，交付演讲型 deck 时再加，阅读型 deck 一般不加。
- 进入动画（可选，v1.20.0，触发档 v1.23.0，appear 档 v1.30.0）：
  `add_entrance(slide, shape, kind="fade", duration_ms=700,
  trigger="click")` 给单个形状加进入动画——kind 只支持已实测两档：
  `fade` 淡入（duration_ms=淡入时长）与 `appear` 点击即出现
  （presetID=1、无 filter，duration_ms=效果槽位时长、只决定
  after_previous 接续节奏），未知 kind 直接报错（不凭 preset 表猜）；
  trigger 三档：`click` 点击触发（默认）/ `with_previous` 与上一效果
  同时 / `after_previous` 上一效果后自动接续（后两档须本页已有前置
  效果，否则报错不生成悬空档）。同页多次调用合并进同一棵 timing 树
  （cTn id 续排），
  已有 timing 的页只追加不覆盖重建；不调用的页 slide XML 与旧版逐字节
  一致。动画只在放映期可见、静态导出以最终态呈现，**PowerPoint 实机
  放映未验**（本机无 PowerPoint，证据止于结构校验 + LibreOffice 往返
  保留，见 pitfalls §14）；演讲型 deck 交付前在 PowerPoint 里放映确认，
  阅读型 deck 一般不加。
- 图标（v1.17.0）：`icon(slide, name, x, y, size, color, cutout)` 共 8 个
  （check/warning/arrow/gear/star/clock/info/cross），MSO autoshapes 拼画、
  只从 PALETTE 取色、不引外部图片；`bullets(..., icons=[...])` 逐条替换
  小方块标记、`cards3(..., icons=[...])` 放卡片右上角，warning/cross 恒
  accent 警示色。镂空色在卡面上用 `cutout="card"`、深色页 `cutout="deep"`。
  图标表达性质不做装饰，一页语义一致；规范见 design-spec「图标形状库」。
- 演讲者备注：每页用 `add_notes(slide, text)` 写 2–4 句备注（一行一段）。
  备注三件套，缺一不可：①讲什么——口头展开的要点、例子、过渡句，
  **不是把页面文字抄一遍**；②时长提示——这页建议讲多久、停留多久；
  ③数据出处——图表/表格页必须在备注里写清数据来源与口径（与页脚标注呼应）。
  演讲型 deck 备注要全覆盖；阅读型 deck 的备注写评审提示与口径说明。
- 图片/图表替代文本（alt，v1.24.0）：`image_full/image_side/
  add_image_cover/chart_page` 传 `alt=`，`gallery4` 每项可带第三元
  `(图, caption, alt)`。alt 说清图/图表传达的信息与关键数值，
  **不复述标题和 caption**（读屏会连着念，复述等于念两遍）；纯装饰图
  可不传。注意 python-pptx 默认把文件名写进 descr，那不算 alt
  （check_pptx 覆盖行按未覆盖计）；图表 alt 经 LibreOffice 转换会丢、
  只在 PowerPoint 面成立，见 pitfalls §15。
- 目录内部跳转（可选，v1.25.0）：阅读型 deck 给 `toc(..., targets=[...])`
  传与 items 等长的目标列表（slide 对象 / 1 起页序号 / None 不挂），
  条目标题可点跳章节页，LibreOffice 转 PDF 后链接保留可点。目标页须
  已建好（链接是 slide part 间 rel）：先建封面与各章节页、再建 toc、
  最后 `move_slide(prs, toc_slide, 1)` 挪到封面后。不传 targets 行为
  与旧版逐字节一致。链接条目外观与普通条目相同（无下划线、主题色，
  靠悬停光标提示可点）；结构与验证边界见 pitfalls §16。
- 外部超链接（可选，v1.27.0）：来源注/参考文献/产品链接用
  `add_link(run, url)` 给 `add_text` 建好的 run 挂外链，只接受
  http/https/mailto（`javascript:`/`file:`/本地路径/空串报错且
  不写 XML）。无下划线、无 Office 蓝；LibreOffice 渲染拿主题
  hlink（色板 primary）覆盖 run 显式色，灰色来源注里链接显
  primary 色成弱提示，转 PDF 后 `/URI` annotation 可点。
  **PowerPoint 实机点击未验**，见 pitfalls §16。

### 5. 验证（两道门，缺一不可）
1. **结构校验**：跑 `scripts/check_pptx.py <file.pptx>`——查页数、画布尺寸与
   16:9 比例、占位符残留文本（Click to add…/单击此处…）、形状越界、文本框
   估算溢出、东亚字体缺失、字号下限（任一 run <12pt FAIL；正文型段落
   ≥40 字且最大字号 <18pt WARN）、调色板外颜色（实色 RGB 不在该 deck
   主题色板内 WARN；主题判定顺序 `--theme` 参数 > core properties 标记 >
   default，未知主题跳过配色检查并 WARN）、图片完整性（blob 损坏/占位符
   未填充 FAIL）、图片质量（v1.22.0：crop 后有效像素 ÷ 显示英寸 <100 DPI
   WARN、显示宽高比与 crop 后源图比偏差 >2% WARN 疑似拉伸；150 DPI 是
   备图建议值、100 是报警值，见 pitfalls §8）、转场结构（有 `p:transition` 时验位置序、子元素合法性与
   spd/dur/dir 枚举，非法 FAIL；无转场不报错）、动画 timing 结构
   （有 `p:timing` 时验位置序、cTn id 唯一、spTgt 指向本页形状、
   preset/dur/nodeType 枚举、触发档组合（with/after 悬空、步内第二个
   clickEffect FAIL，v1.23.0）与已知档 presetID↔filter 配对
   （fade=10 须 filter=fade、appear=1 须无 filter，配错 FAIL；
   未知 presetID 只验结构不判配对，v1.30.0），非法 FAIL；
   无动画不报错，见 pitfalls §14）、
   备注覆盖（统计有备注页数，
   未全覆盖 WARN 不 FAIL，覆盖率单独打印）、alt 覆盖（v1.24.0：
   图片+图表 descr 覆盖数单独打印一行、只统计不报警，文件名式
   descr 不算覆盖，见 pitfalls §15）、链接（v1.25.0 内部跳转 + v1.27.0
   外部链接：`a:hlinkClick` 的 r:id 悬空、内部跳转缺 r:id 或目标非
   slide part、外部 target 非 http/https/mailto、action 非
   ppaction:// 形式、死链接均 FAIL；有链接时汇总打印一行分开计数，
   见 pitfalls §16）、
   group 子形状（v1.26.0：主循环递归展开 group，越界/调色板/图片/
   文本/表格检查对子形状同等生效，报告带页码+形状 id；子形状坐标是
   子坐标系值，须按 grpSpPr xfrm 换算到画布，缩放 group 内图片按
   换算显示尺寸判 DPI，见 pitfalls §17）、文本对比度（v1.29.0：
   WCAG 相对亮度比，普通字 <4.5:1 / 大字 ≥18pt 或 14pt 粗体
   <3:1 WARN 报实测比值与页码；只查能确定底色的情形——形状自身
   实色填充、完整垫在文字框下的实色形状、页/版式/母版实色背景，
   图片/渐变/半透明/主题色/部分重叠跳过不猜，见 pitfalls §18）、文本框重叠
   （v1.32.0：同页双文本形状包围盒交叠 >较小框 30% WARN 报两 id+占比，
   阈值三主题全版式标定、合法名义框最大交叠 25%；文字压无字卡面/标题条/图
   不报，见 pitfalls §19）、标题行数（内容页标题估算
   >2 行 WARN——action title 上限两行，见 design-spec 可检查化口径）、
   标题质量（内容页标题有效字数 ≤6 字 →「标题过短」WARN，既无动词性词
   又无量化数字 →「缺少动词/量化数字」WARN；结构页标题「目录/大纲/议程/
   附录」不查，词表宁漏报不误报，见 design-spec）、页面元素密度（内容区
   形状包围盒并集占用率：关键页 >60% / 普通内容页 >85% WARN，整页背景
   不计、重叠只计一次，逐页占用率汇总打印一行）。
   FAIL 不许交付。
2. **渲染目检**：LibreOffice 无头转 PNG 逐页看（命令见下），重点看文字截断、
   对齐漂移、图表标签重叠。脚本查不出「难看」，眼睛必须过一遍。

```bash
soffice --headless --convert-to pdf deck.pptx --outdir /tmp/qa
pdftoppm -png -r 60 /tmp/qa/deck.pdf /tmp/qa/page   # 再逐页 read 图片
```

### 6. 迭代
验证暴露的问题先修**生成代码/组件**，再重新生成复验——不要直接改产物文件。
同一问题修两轮不过，停下来把卡点写清报告，不要硬凑交付。

## 快速开始

```bash
cd ~/workspace/custom-skills/ppt-craft
.venv/bin/python scripts/build_example.py   # 生成 examples/server-hardware-intro.pptx
.venv/bin/python scripts/check_pptx.py examples/server-hardware-intro.pptx
```

首次使用先建环境：`python3 -m venv .venv && .venv/bin/pip install python-pptx Pillow`。

## 与其他 skill 的分工

- **humanize-ppt**：演讲叙事层（AST 大纲、逐页媒体决策、渲染后演讲体检），不渲染。
  做「要上台讲的重要 deck」先走它出 brief，再回本 skill 渲染。
- **documents**：成品文件的读取/校对口径（引用定位到页/片、渲染页检查）与本 skill 一致；
  本 skill 只管生产，不管文档问答。
- **guizang-ppt-skill / ppt-master 等外部渲染器**（humanize-ppt 的下游）：风格模板型
  HTML 路线与 SVG→DrawingML 路线，属于「设计稿型」生产；本 skill 是「工程型」生产
  （数据驱动、批量、模板填充占优）。用户点名要某种风格模板时走它们，不要硬套本 skill。

## 参考文件

- `BACKLOG.md` — 后续迭代队列（每日迭代轮次从这里自上而下取条目，每条带验收标准）
- `references/routes.md` — 六条路线对比表与选型依据（带来源）+ Marp / PptxGenJS 实操节（大纲转 Marp 的对应表、PptxGenJS 原型同大纲实测结论，原型在 `prototypes/pptxgenjs/`）
- `references/design-spec.md` — 网格/字阶/配色/图表/密度规范速查（带来源）
- `references/design-research.md` — 优质 PPT 调研（Duarte / Presentation Zen / Airbnb 与 Sequoia / 咨询风 / 2026 趋势 / 苹果 keynote）：每条「原则 → 改法 → 来源」，v1.9.0 起的设计系统升级依据
- `references/pitfalls.md` — 常见坑清单：中文字体、4:3 默认、溢出、导出保真、
  动画 timing 结论与进入动画 API 边界（§14，spike 在 `prototypes/animation-timing/`）、
  alt descr 文件名默认（§15）、目录内部跳转 XML 与链接色（§16）、
  group 子形状坐标换算（§17）、文本对比度与 accent_text（§18）等
- `scripts/deck_lib.py` — 版式组件库（网格、字阶、ea 字体、三套主题预设、章节过渡、原生表格、对比页、原生图表、三卡、图片版式、时间线/大引言/KPI 指标带、背景/页脚母版化、XML 层转场、图标形状库、fade/appear 进入动画、目录内部跳转与 move_slide、外部超链接 add_link）
- `scripts/check_pptx.py` — 结构校验脚本
- `scripts/build_example.py` — 示例生成器 1（服务器硬件课介绍，演讲型 7 页，逐页演讲者备注）
- `scripts/build_example2.py` — 示例生成器 2（AI 工具选型汇报，阅读型 9 页，用上章节过渡/表格/对比，逐页备注）
- `examples/server-hardware-intro.pptx` / `examples/ai-tools-selection.pptx` — 已验证的示例产物
- `examples/marp-quickstart.md` — Marp 路线最小模板（3 页，本 skill 大纲格式直转，HTML 导出已实测）
- `tests/test_deck_lib.py` — pytest 组件测试（a:ea 节点、画布尺寸、16 种版式可生成、原生表格、图片 cover-crop 数学、主题预设与校验联动、时间线对齐、KPI 守卫、hero 字号档、章节进度圆点、标题行数 WARN、标题质量启发式、密度并集面积与关键页判定、big_number 字号参数化、表格超 8 行自动分页、图标形状库双主题色板断言、动画 timing spike 与检查器正反用例、进入动画双点击合并/id 续排/守卫、with/after 触发档与非法组合反例、图表 kind bar/line 顺序与样式、图片有效 DPI/拉伸三例与阈值、alt 写入与覆盖行、目录内部跳转三形态/守卫/检查器反例/主题链接色、group 子形状坐标变换/检查器反例、文本对比度已知值/三主题组合表/反例与跳过面、appear 三触发档/preset-filter 配对反例）
