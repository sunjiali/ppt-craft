# ppt-craft 迭代队列（BACKLOG）

每日自动迭代轮次从本文件**自上而下**取第一条未完成条目执行：一轮一条，
做完（实现 + 验证 + 发版）后把条目标记为已完成并注明版本号，再取下一条。
每条的「验收」是硬标准：达不到不算完成，宁可停下报告，不许降格交付。
新增条目追加到队尾；条目细节（为什么做）写在条目内，不另开文档。

## 待办（按优先级排序）

- [ ] chart_page 图表类型扩展（bar 横条 / line 折线）：现状 chart_page
  写死 `XL_CHART_TYPE.COLUMN_CLUSTERED`，类目名长（横条更可读）与
  时间序列趋势（折线）两类常见数据只能硬套竖柱。加 `kind` 参数
  （默认 `"column"`，另 `"bar"` / `"line"`），未知 kind 报错且不建页。
  验收：①默认 kind 重建两示例 deck，slide XML 与 v1.20.1 示例逐字节
  一致（不改既有行为）；②bar/line 各造一页验证 deck，check_pptx
  PASS 零 WARN，图表为原生 chart part（非形状拼图），数据标签/轴
  字体/颜色仍跟随主题（v1.14.0 口径，含 a:ea 节点）；③bar 类目
  顺序与传入顺序一致（python-pptx 横条默认倒序，须实测并处理，
  不许靠目测猜）；line 数据标签位置/线宽/标记点实测不重叠；
  ④LibreOffice 渲染目检两页无截断/重叠，pytest 新增用例全过，
  旧示例回归 check PASS；⑤SKILL.md/pitfalls 记录 bar 倒序与
  line 标签的实测结论。

- [ ] check_pptx 图片有效 DPI 与非等比拉伸检查：pitfalls §8 定了
  「显示尺寸 ×150 DPI、不许同时给 width+height 拉变形」，但检查器
  现只验图片 blob 可解码（v1.2.0），规则无机器执行。给 check_picture
  加：按 crop 后的有效像素 ÷ 显示英寸算有效 DPI，<100 WARN（报
  实测 DPI 与页码）；显示宽高比与 crop 后源图宽高比偏差 >2% WARN
  （疑似拉伸）。只 WARN 不 FAIL（模糊/变形是质量判断不是文件损坏）。
  验收：①合成三例——低清大图命中 DPI WARN、拉伸图命中比例 WARN、
  add_image_cover 正常裁切图零命中（crop 必须计入有效像素，不许
  误报）；②两示例 deck 回归零新增 WARN；③pytest 正反用例全过；
  ④阈值（100 DPI / 2%）与 pitfalls §8 的 150 DPI 建议关系写清
  （建议值 vs 报警值），不许两处口径打架。

- [ ] add_entrance 触发档扩展（with/after-previous）：pitfalls §14
  残余——现只验了 click 一档，with/after-previous 未做。本轮只加
  触发档、不加新 preset：`trigger="with_previous"` /
  `"after_previous"`（nodeType 与 delay 结构对照 ECMA-376 手写，
  与上一效果同属一个点击 par 或紧随其后，具体树形以实测为准；
  页上无前置效果时报错，不许生成悬空的 with/after）。
  验收：①click 默认档输出与 v1.20.0 逐字节一致；②三形状
  click+with+after 验证 deck check_pptx PASS 零 WARN（检查器
  nodeType 枚举须覆盖新档，非法组合 FAIL 有反例）；③LibreOffice
  往返转 PPTX 后三效果 preset/filter/nodeType 保留（LO 归一化
  差异如实记录，同 §14 的 evt 归一化口径）；④pytest 全过、旧
  示例回归 PASS；⑤pitfalls §14 更新触发档结论，PowerPoint
  放映未验边界不许丢。

- [ ] 图片/图表 alt text（无障碍）：design-research §5 已把无障碍
  列为设计项，但 deck_lib 图片版式（image_full/image_side/
  gallery4/add_image_cover）与 chart_page 都不写替代文本，读屏
  与 PowerPoint 无障碍检查器全报缺失。加 `alt` 参数写入
  `p:cNvPr/@descr`（图表写 graphicFrame 的 cNvPr）；check_pptx
  打印 alt 覆盖汇总行（同备注覆盖口径，只统计不 WARN，避免
  旧 deck 一夜全黄）。验收：①不传 alt 时两示例 deck slide XML
  逐字节不变；②传 alt 的图片页+图表页 descr 实读回一致，
  check_pptx 覆盖行计数正确；③LibreOffice 往返后 descr 保留
  （实测，不保留就如实记 pitfalls 并降级为「仅 PowerPoint 面」
  说明）；④pytest 全过、旧示例回归 PASS；⑤SKILL.md 加 alt
  写作一句规范（说清图传达的信息，不复述标题）。

- [ ] 目录页内部跳转链接（toc 可点击）：toc 现为纯文本，阅读型
  deck 在 PowerPoint/PDF 里点目录跳不到章节页。python-pptx 无
  内部跳转 API，须 XML 层给 run 挂 `a:hlinkClick`
  （action="ppaction://hlinksldjump" + r:id 指向目标 slide 的
  rel）。toc 加可选 `targets`（与 items 等长的 slide 对象或
  页序号列表），不传行为不变。验收：①不传 targets 时示例
  deck slide XML 逐字节一致；②传 targets 的验证 deck：每条
  hlinkClick 的 r:id 能解析到本包内目标 slide part，check_pptx
  新增链接检查（悬空 r:id / action 非法 FAIL，有反例），
  PASS 零 WARN；③LibreOffice 转 PDF 后链接保留可点（实测
  PDF link annotation 指向正确页；不保留则如实记录并只宣称
  PowerPoint 面）；④pytest 全过、旧示例回归 PASS；
  ⑤pitfalls 新增一节记内部跳转的 XML 结构与验证边界。

## 已完成

- v1.20.0 动画进主线：deck_lib 单形状 fade 进入动画 API
  （`add_entrance(slide, shape, kind="fade", duration_ms=700,
  trigger="click")`，只支持已实测 fade 一档，未知 kind/trigger 报错；
  同页多次调用合并同一棵 timing 树、cTn id 续排、每次点击一个 par，
  已有 timing 只追加不覆盖重建、无 mainSeq 报错不动原树；双形状双点击
  check_pptx PASS 动画计数=2 零 WARN，LibreOffice 往返两效果保留、
  渲染目检干净，旧示例 slide XML 逐字节不变，pytest 67→71；
  PowerPoint 放映未验边界入 SKILL.md/pitfalls §14）

- v1.19.0 动画 timing XML 可行性调研（spike：prototypes/animation-timing/
  一页一文本框点击 fade 700ms，check_pptx PASS 零 WARN；LibreOffice
  往返转 PPTX 后 timing/presetID=10/filter=fade 保留、spid 同步重编号；
  check_pptx 新增 timing 结构检查（位置序/cTn id 唯一/spTgt 指向/
  枚举，非法 FAIL）；结论「可做」+ 最小实现路径入 pitfalls §14，
  PowerPoint 放映未验。后续实现条目已排队首）


- v1.18.0 PptxGenJS 路线原型（prototypes/pptxgenjs/：同示例 1 的 7 页大纲、
  Node 24 + pptxgenjs 4.0.1；python-pptx 统计 81 形状/59 文本/1 原生图表/
  0 图片/备注 7/7，check_pptx PASS；routes.md 判断三条全属实——原生、图表
  可用、API 无 load/open/read 打不开已有文件。实测差异：zip 66 部件全 stored
  未压缩致体积 155,647 vs 60,022 字节、fontFace 同写 a:latin+a:ea、图表
  数据标签带千分位且轴标题需另加 showValAxisTitle 旗标，见 routes.md 实操节）

- v1.17.0 图标形状库（8 个 MSO autoshape 图标 check/warning/arrow/gear/
  star/clock/info/cross，check 为 freeform 对勾；只走 PALETTE、镂空色
  cutout 参数；bullets/cards3 新增 icons 参数逐条替换小方块标记，
  warning/cross 恒 accent；不传 icons 输出与旧版逐形状一致。star
  adjustment 实测 0.25，≥0.38 变五边形，见 pitfalls §13）

- v1.16.0 slide master 背景/页脚母版化（主题背景进母版、深色页单页 p:bg
  覆盖；标准页脚进克隆版式 ppt-craft-content，页码 slidenum 域按实际
  页序渲染、total 由 footer() 刷新版式静态文本；封面/结尾走 Blank 版式
  无页脚——LibreOffice 忽略 showMasterSp，靠版式区分。例外仍单页：来源注、
  image_side/章节/引言/全幅图的变体页码。形状计数 封面5→4/目录11→8/
  要点8→5/图表8→6/结尾3→2，示例 deck 渲染文本逐字一致、像素差仅最右
  1 列边缘）

- v1.15.0 表格超 8 行自动分页（每页 8 行重复表头、标题「（1/N）」「（续 i/N）」、
  页脚页码递增且 total 自动修正、单页返回 slide/多页返回列表；≤8 行 slide XML
  与 v1.14.0 逐字节一致；满页表格密度 92% WARN 为既有预期，见 design-spec）

- v1.14.0 图表颜色主题化（刻度/图例/轴标题/数据标签=ink、轴线=gray、
  网格线=line，图表字体补 ea 节点；暗色轴标签渲染目检可读）
- v1.13.0 big_number 字号参数化（size 参数默认 110 逐字节不变；150 keynote
  档单位字号按比例 49 pt、改堆叠布局防单位换行/说明重叠；上限 200）

- v1.12.0 页面元素密度 / 留白比例自动测量（内容带包围盒并集占用率：
  关键页 >60% / 普通页 >85% WARN；背景排除、重叠只计一次；验证页命中、
  示例 deck 零命中）
- v1.6.0 幻灯片转场（XML 层 set_transition / apply_transitions + 校验器转场检查）
- v1.7.0 演讲者备注（add_notes + 备注写作规范 + 校验器覆盖统计）
- v1.8.0 本队列建立 + Marp 实操节（端到端实测：HTML 导出可用、PPTX 为整页背景图）
- v1.9.0 调研驱动新版式：timeline_page / quote_page / kpi_band（design-research §3/§6）
- v1.10.0 调研驱动设计系统升级：cover_hero / 章节进度指示 / 标题两行 WARN /
  design-spec 可检查化（design-research §1/§2/§4/§5）
- v1.11.0 标题质量启发式检查（check_pptx 标题过短 / 缺动词且无量化数字
  WARN；结构页标题豁免；单字动词只收「懂」「是」）
