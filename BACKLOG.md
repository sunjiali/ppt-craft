# ppt-craft 迭代队列（BACKLOG）

每日自动迭代轮次从本文件**自上而下**取第一条未完成条目执行：一轮一条，
做完（实现 + 验证 + 发版）后把条目标记为已完成并注明版本号，再取下一条。
每条的「验收」是硬标准：达不到不算完成，宁可停下报告，不许降格交付。
新增条目追加到队尾；条目细节（为什么做）写在条目内，不另开文档。

## 待办（按优先级排序）

1. **check_pptx group 形状全覆盖**（v1.22.0 残余：group 内图片不查
   质量；实查代码更广——`main()` 主循环只遍历顶层形状，越界/调色板/
   图片完整性与质量/文本框/表格检查对 group 子形状全部盲视，只有
   密度与 alt 覆盖走了 `_iter_shapes` 递归。外来 deck 几乎必带
   group，盲区等于检查器对最常见输入打折。坑在坐标：group 子形状
   的 left/top/width 是子坐标系值还是画布绝对值、group 缩放
   （chExt≠ext）时显示尺寸怎么换算，须先实测再写，不许照
   `_iter_shapes` 现注释的「已是画布绝对坐标」想当然）
   验收：①先做坐标探针——构造 group 缩放 ≠1 的 deck（XML 层改
   grpSpPr/xfrm 的 ext/chExt），实测 python-pptx 子形状坐标口径，
   结论写入 pitfalls 新节；②主循环改递归遍历，group 内图片的
   DPI/拉伸、文本溢出/字号/ea 字体、调色板外颜色、越界均能命中
   并报页码+形状 id，合成反例各一（group 内低清图、group 内
   <12pt 字、group 内色板外色）；③缩放 group 内图片的显示尺寸
   按探针结论换算后判 DPI，探针 deck 本身作回归用例；④两示例
   deck（无 group）check 输出与改前逐行一致、零新增 WARN；
   ⑤pytest 新增用例全过，LibreOffice 目检探针 deck 与判定一致。

2. **外部超链接 API**（v1.25.0 只做了内部跳转；阅读型 deck 的
   数据出处、参考文献、产品链接目前只能裸贴 URL 文本。python-pptx
   `run.hyperlink.address` 能写外部链接，但会踩 v1.25.0 实测的
   链接改色/下划线坑，且无 scheme 校验——`javascript:`/本地路径
   混进交付 deck 是安全与观感双问题。检查器面已有：hlinkClick
   r:id 解析已覆盖外部 rel，只缺生成面与外链 rel 目标类型校验）
   验收：①`deck_lib.add_link(run, url)`（或等价形态）：只接受
   http/https/mailto，其余 scheme 与空串报错且不写 XML；写后
   run 保持主题色、`u="none"`，与普通文本同外观（同 v1.25.0
   刻意选择）；②来源注场景实证：footer note 或正文 run 挂外链
   的验证 deck，check_pptx PASS、链接汇总计数正确，LibreOffice
   转 PDF 后 link annotation 的 URI 与传入一致、渲染目检无蓝字
   下划线；③检查器补外链校验：r:id 指向 external rel 时 target
   非 http/https/mailto → FAIL（反例），内部跳转既有判定不变；
   ④不调用时两示例 slide XML 逐字节不变；⑤pitfalls §16 补外链
   节，PowerPoint 实机点击未验边界照旧明说。

3. **chart_page 数值格式与值轴界**（数据正确性缺口：数据标签与
   刻度目前全是渲染器默认格式——百分比数据会显示 0.35 而非 35%，
   大数无千分位/万单位，值轴上下界与主刻度单位全自动，柱状图
   截断轴误导这类问题组件层无从控制。python-pptx 有
   `data_labels.number_format`、`tick_labels.number_format`、
   `value_axis.minimum_scale/maximum_scale/major_unit` API，
   边界在格式串与渲染器解释是否一致，须实测）
   验收：①`chart_page(..., value_format=None, axis_min=None,
   axis_max=None, axis_major=None)`，全默认时两示例 slide+chart
   XML 逐字节不变；②value_format 同时作用于数据标签与值轴刻度
   （只改一处等于自相矛盾），`0%`/`#,##0`/`0.0,,"M"` 三种格式
   各建验证页，LibreOffice 渲染目检标签与刻度格式一致、读回
   XML number_format 一致；③axis_min≥axis_max、axis_major≤0
   报错不建页；柱状图 axis_min>0 时检查器或组件给 WARN 级提示
   （截断轴须是自觉选择，口径写入 design-spec）；④bar/line 两
   kind 同样生效（bar 的值轴是横轴，目检确认）；⑤pytest 新增
   守卫与读回用例全过。

4. **check_pptx 文本对比度 WARN**（无障碍线续作：alt 已做，
   对比度还没有。主题色板是固定的，但组件把文字压在卡面/深色页/
   图片标题栏上，gray 小字压 card、accent 压 deep 这类组合的
   对比度从没量过；外来 deck 更无从谈起。难点在背景判定——run
   的实际底色可能是形状填充、页背景、母版背景或图片，判不准
   就误报，宁漏报不误报同标题质量启发式口径）
   验收：①先量三主题全部「组件实际用到的字色×底色」组合
   （从 deck_lib 调用点枚举，不做色板全笛卡尔积），WCAG 相对
   亮度对比度表写入 design-spec，低于 4.5:1（大字 ≥18pt 或
   14pt 粗体低于 3:1）的组合逐个判定：改组件配色或书面豁免
   理由，不许静默；②检查器只查能确定底色的情形（形状自身
   实色填充、或无填充且页/母版背景为实色），图片上/渐变/透明
   底一律跳过不猜；命中 WARN 报实测比值与页码，只 WARN 不
   FAIL；③合成反例（浅灰小字压白底）命中、两示例 deck 零
   新增 WARN（若命中先按①修组件再发布，不许为过检调阈值）；
   ④pytest 对比度函数已知值用例（黑白=21:1、同色=1:1）+
   端到端反例全过。

5. **add_entrance 第二种 preset**（pitfalls §14 残余：只实测了
   fade，fly/wipe/zoom 等 presetID/filter 对照未逐个验证，
   API 对未知 kind 报错。演讲型 deck 只一种淡入够用但单调；
   扩档纪律不变：一次只加一档、实测后才进 API，不凭 preset
   表批量上。候选优先 appear（presetID=1，最简、无 filter）
   或 fly-in（presetID=5，方向子型多、风险高）——先 spike
   探针选一档，探针不过就换档并记录，不硬上）
   验收：①探针 deck 单形状新 preset 点击触发，check_pptx
   PASS，LibreOffice 往返 PPTX 后 presetID/presetClass/
   nodeType/时长保留、spid 同步，结论与树形差异写入
   pitfalls §14；②`add_entrance(kind=...)` 支持新档，三种
   trigger 全通，fade 输出与 v1.23.0 逐字节不变；③检查器
   补 presetID↔filter 配对校验（已知档配错 FAIL，反例；
   未知 presetID 只验结构不判配对，外来 deck 不误杀）；
   ④不调用动画时两示例 slide XML 逐字节不变，pytest 新增
   用例全过；⑤PowerPoint 放映未验边界在 SKILL.md/pitfalls
   照旧明说，不因多一档而升级证据口径。

## 已完成

- v1.25.0 目录页内部跳转链接（toc targets 三形态 slide 对象/1 起
  页序号/None，标题 run 挂 a:hlinkClick ppaction://hlinksldjump +
  r:id rel，u="none" 压下划线；new_deck 把主题 hlink/folHlink
  收进色板 primary/secondary——LO 实测拿模板 0000FF 覆盖链接色；
  新增 move_slide 支撑先建章节页后建目录再挪位；check_pptx 链接
  检查悬空 r:id/缺 r:id/目标非 slide/action 非法 FAIL 有反例；
  不传 targets 示例 slide XML 逐字节一致，验证 deck 两条链接解析
  到第 3/4 页、LO PDF link annotation Dest 落点正确、往返保留
  零 WARN，形状级 cNvPr 链接被 LO PDF 丢弃已实测弃用，见
  pitfalls §16，pytest 84→89；PowerPoint 实机点击未验）

- v1.24.0 图片/图表 alt text（image_full/image_side/add_image_cover/
  chart_page 加 alt 参数、gallery4 每项第三元，写 cNvPr/@descr，空 alt
  报错不建页；check_pptx alt 覆盖行只统计不 WARN，文件名式 descr 不算
  覆盖——python-pptx 默认把源文件名写进 descr；不传 alt 两示例 slide
  XML 哈希逐字节不变，验证 deck 覆盖 4/6 计数正确、descr 实读回一致，
  LibreOffice 往返图片 descr 保留、图表 descr 被丢（覆盖 4/6→3/6，
  图表 alt 仅 PowerPoint 面，见 pitfalls §15），渲染目检干净，
  pytest 81→84）

- v1.23.0 add_entrance 触发档扩展（with_previous 挂进上一效果并行组、
  after_previous 同点击步新开并行组接续；无前置效果报错不生成悬空档；
  click 档输出与 v1.20.0 逐字节一致，三形状 click+with+after 验证
  deck check_pptx PASS 零 WARN，检查器新增触发档组合检查——with/after
  悬空、步内第二个 clickEffect FAIL 有反例；LibreOffice 往返三效果
  preset/filter/nodeType/时长全保留、evt 归一化同 §14，渲染目检干净，
  pytest 78→81，PowerPoint 放映未验边界保留）

- v1.22.0 check_pptx 图片有效 DPI 与非等比拉伸检查（crop 后有效像素
  ÷ 显示英寸 <100 DPI WARN 报实测值与页码、显示比 vs crop 后源图比
  偏差 >2% WARN，只 WARN 不 FAIL；150 DPI 为制作建议值、100 为报警值，
  100–150 不报警，口径入 pitfalls §8/design-spec；合成三例低清 50 DPI
  命中、拉伸偏差 50% 命中、add_image_cover 全景裁切零命中，LibreOffice
  目检圆/椭圆/正圆与判定一致，两示例零新增 WARN，pytest 75→78）

- v1.21.0 chart_page 图表类型扩展（kind=column 默认/bar 横条/line 折线，
  未知 kind 报错不建页；bar 类目顺序靠 reverse_order + valAx crosses=max
  与传入一致、数值标签回图表下方，line 线宽 2.75pt+圆标记点+ABOVE 标签；
  默认 kind 重建两示例 slide 与 chart XML 逐字节不变，bar/line 验证 deck
  check_pptx PASS 零 WARN、LibreOffice 目检干净，pytest 71→75；
  bar 图例顺序被渲染器倒置为已知残余，见 pitfalls §6.6）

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
