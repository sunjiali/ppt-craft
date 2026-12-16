# ppt-craft 迭代队列（BACKLOG）

每日自动迭代轮次从本文件**自上而下**取第一条未完成条目执行：一轮一条，
做完（实现 + 验证 + 发版）后把条目标记为已完成并注明版本号，再取下一条。
每条的「验收」是硬标准：达不到不算完成，宁可停下报告，不许降格交付。
新增条目追加到队尾；条目细节（为什么做）写在条目内，不另开文档。

## 待办（按优先级排序）

### 1. 动画进主线：deck_lib 单形状 fade 进入动画 API
- 目标：把 v1.19.0 spike（prototypes/animation-timing/，结论「可做」见
  pitfalls §14）收进 deck_lib：`add_entrance(slide, shape, kind="fade",
  duration_ms=700, trigger="click")`，只支持已实测的 fade 一档；
  同页多次调用须合并进同一棵 timing 树（cTn id 页内唯一续排、每次点击
  一个 par），已有 timing 的页不许覆盖重建。opt-in：不调用的 deck
  slide XML 与旧版逐字节一致。
- 验收：双形状双点击 deck check_pptx PASS（动画计数=2）；LibreOffice
  往返转换 timing 保留、渲染目检无截断/重叠；旧示例回归 PASS 且
  slide XML 不变；pytest 覆盖 id 续排、重复调用合并、未知 kind 报错。
  PowerPoint 放映未验的边界在 SKILL.md/pitfalls 明说，不许宣称已验。

## 已完成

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
