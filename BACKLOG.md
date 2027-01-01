# ppt-craft 迭代队列（BACKLOG）

每日自动迭代轮次从本文件**自上而下**取第一条未完成条目执行：一轮一条，
做完（实现 + 验证 + 发版）后把条目标记为已完成并注明版本号，再取下一条。
每条的「验收」是硬标准：达不到不算完成，宁可停下报告，不许降格交付。
新增条目追加到队尾；条目细节（为什么做）写在条目内，不另开文档。

## 待办（按优先级排序）

1. **check_pptx 表格单元格文本溢出 WARN**
   - 为什么：主循环对表格只查字号/ea/残留（check_text_frame），
     est_overflow 对表格整段跳过——长文本塞窄列、行高被撑爆或
     截断，生成侧与检查侧都无人警告（pitfalls §3 的表格版）。
   - 验收：按列宽/行高与单元格边距估算每格文本行数与所需高度，
     超出行高 → WARN 报页码+行列位置+估算行数，只 WARN 不 FAIL；
     合并单元格（span）按合并后尺寸判或明确跳过并写明；估算
     口径与 est_overflow 同源（CJK 全宽/拉丁 0.55 倍字号宽），
     不另发明一套；合成反例：窄列长句命中、正常表格不命中、
     表头长词命中；两示例与三主题全版式 deck 零新增 WARN；
     LO 渲染对照一例命中页（估算说溢出、渲染确实挤/截）；
     pytest 正反用例；口径入 design-spec 表格节。

2. **段落级 build 动画 spike（p:bldLst）→ 结论定 API**
   - 为什么：pitfalls §14 明记「段落级 build（p:bldLst）仍未做」；
     演讲型 deck 最常用的动画是要点逐条出现，现在只能逐形状
     add_entrance，而 bullets 的标记/小标题/正文是三个形状、
     调用方拿不到句柄逐个挂。
   - 验收：先 spike（单文本框多段落 + bldLst/txEl 结构，check
     PASS、LO 往返保留与否实测，参照 §14 扩档纪律一次一档）；
     spike 结论「可做」才进 API——形态二选一并写明理由：
     add_entrance 段落档，或 bullets(build=...) 逐条组动画
     （标记+小标题+正文 with_previous 同组）；spike 不通则只
     落结论与证据入 pitfalls §14、不硬上 API，本条以 spike
     结论收尾也算完成；进 API 时：未知档报错不留半棵树、不
     调用时两示例 XML 逐字节不变、检查器补 bldLst 结构校验
     （spid 指向/bldP 枚举，非法 FAIL 有反例）、LO 往返+
     渲染目检、pytest 正反用例；PowerPoint 放映未验边界照旧
     明示。

3. **group flip/rot 检查器几何渲染实测补齐**
   - 为什么：§17 坐标换算的 flipH/flipV/rot 分支按 ECMA-376
     语义实现、pytest 只覆盖缩放与嵌套，flip/rot 未经渲染实测
     ——外来 deck 带翻转/旋转 group 时越界/DPI/重叠判定可能
     系统性错位，且错得静默。
   - 验收：合成探针 deck 覆盖 flipH、flipV、rot 90°/180°、
     flip+缩放组合（pic+文本框各一），LO 渲染量测子形状实际
     包围盒与检查器换算 bbox 对照，偏差容差写明（如 ≤0.05in）；
     对不上的分支当轮修检查器并加回归用例，不许只改文档绕过；
     旋转文本的字号/溢出口径复核（字号不随 group 缩放的既有
     结论在 rot 下是否仍成立，实测写明）；两示例 check 输出
     逐行不变、pytest 新增 flip/rot 用例；结论更新 pitfalls
     §17 验证边界（哪几档已渲染实测、哪几档仍是语义推断）。

## 已完成

- v1.32.0 check_pptx 文本框重叠 WARN（同页双文本形状包围盒交叠
  >较小框 30% WARN 报页码+两 id+占比，只 WARN 不 FAIL；阈值三主题
  25 页全版式 deck 标定——合法名义框最大交叠 cover 标题/副题 25%
  （字形不压，LO 渲染目检确认）、quote 引号 20%、big_number 150 档
  16%、timeline 两端标签 11%、toc 8%、kicker/标题 6.7%，30% 留 5pt
  余量；刻意叠放面靠结构规则排除无白名单——VS 圆标压卡、image_full
  标题压标题条/全幅图、卡片/栏头文字压无字矩形被压方无文本，图表框
  不算带文本、表格算，group 子形状走 §17 仿射几何；合成反例两标题
  交叠 50% 命中、相邻/压无字卡面/压图不命中、group 子框压顶层标题
  100% 命中，LO 渲染命中页字形真压、豁免面干净；两示例 PASS 零 WARN、
  重生 slide+chart XML 逐字节不变，pytest 125→130，见 pitfalls §19；
  残余：≤30% 名义交叠不报，框垫厚时字形已压靠目检兜底）

- v1.31.0 chart_page 堆积条 kind="stacked_bar"（构成图：先 spike
  探针四页——类目默认倒序同 bar、reverse_order+crosses=max 修正
  有效，图例倒置不复现（甲乙丙丁与传入/段序一致），OUTSIDE_END
  在 LO 也落段内故显式 CENTER，固定 ink 压 primary 段仅 1.22:1；
  段内标签色逐段在 ink/on_deep/bg 三候选按 WCAG 对比度取最高，
  常用四色 primary/secondary/accent/gray 三主题实测最低 4.62:1，
  暗色主题靠 bg 深字兜底；系列 >4 报错不建页；value_format/axis_*
  同语义复用，检查器截断轴 WARN 对 stacked_bar 生效（BAR 判定
  覆盖 BAR_STACKED，回归用例钉住）；默认 kind 两示例 slide+chart
  XML 哈希逐字节不变，验证 deck（占比四段/计数三段/3% 窄段）+
  暗色一页 check PASS 零 WARN、LO 渲染目检段序/标签/图例与传入
  一致，pytest 121→125，见 pitfalls §6.8；残余：段占比约 3% 标签
  溢出段宽（8% 可容纳）、PowerPoint 图例序未实机验）

- v1.30.0 add_entrance 第二种 preset：appear（先 spike 探针单形状
  presetID=1/entr/无 filter 只有 set 置可见，check PASS，两种时长
  写法 LO 往返均保留 presetID/presetClass/nodeType/spid 同步，选
  preset cTn 带 dur 作效果槽位——形状槽位开始即出现、时长只决定
  after_previous 接续节奏；`add_entrance(kind="appear")` 三触发档
  全通、与 fade 混排验证 deck 5 效果 LO 往返全保留渲染目检干净，
  fade timing XML 与 v1.23.0 逐字节不变；检查器补已知档
  presetID↔filter 配对（10 须 filter=fade、1 须无 animEffect，
  配错三反例 FAIL，未知 presetID 只验结构不误杀）；不调用动画时
  两示例 slide+chart XML 哈希逐字节不变，pytest 119→121，见
  pitfalls §14；PowerPoint 放映未验边界照旧）

- v1.29.0 check_pptx 文本对比度 WARN（三主题组件字色×底色组合全量
  实测入 design-spec 对比度表：唯一破线为浅色主题 accent 橙压浅底
  2.53–2.77:1<大字线 3:1，墨蓝单色无解——对 card ≥3 须 L≤0.270、
  对 deep ≥3 须 L≥0.306——故拆 palette 角色键 accent_text #CE621F
  管浅底文字/对比右栏头，accent 只管填充与 deep 大字，11 键旧自定义
  palette 回退 accent；检查器 WCAG 相对亮度、普通字 4.5/大字 3 只
  WARN，底色三档判定自身实色填充/完整垫底实色形状/页·版式·母版
  p:bg，图片/渐变/半透明/主题色/部分重叠跳过，image_full 半透明
  标题条与图表内部文字为书面豁免面；合成反例三命中+三跳过+垫底
  不误报，旧示例先被挑出 3 处 accent、重生后零 WARN，三主题全版式
  零对比度 WARN，pytest 110→119，见 pitfalls §18）

- v1.28.0 chart_page 数值格式与值轴界（value_format 同时写数据标签与
  值轴刻度+number_format_is_linked=False，0%/#,##0/0.0,,"M" 三档 LO
  渲染标签刻度一致、XML formatCode 两处一致，bar 横轴/line 同生效；
  axis_min/axis_max/axis_major 守卫报错不建页；检查器柱/条形值轴下限
  >0 WARN 截断轴、折线豁免，口径入 design-spec；全默认两示例 17 个
  slide+chart XML 哈希逐字节不变，pytest 96→110，见 pitfalls §6.7；
  PowerPoint 格式串解释未实机验）

- v1.27.0 外部超链接 API（`deck_lib.add_link(run, url)`：只接受
  http/https/mailto，javascript:/file:/本地路径/空串/含空白/http(s)
  无主机名报错且不写 XML；u="none" 无下划线无 Office 蓝，LO 实测拿
  主题 hlink（色板 primary）覆盖 run 显式色、灰色来源注链接显
  primary 成弱提示；已有链接替换不叠加。来源注验证 deck check PASS
  计数 2 外链，LO 转 PDF /URI annotation 与传入逐字一致（https 带
  query + mailto）、渲染目检干净、往返保留；检查器补外链校验——
  external rel target 非 http/https/mailto FAIL、死链接 FAIL，内部
  跳转判定不变，汇总分开计数；不调用时两示例 slide XML 逐字节
  不变，pytest 92→96，见 pitfalls §16；PowerPoint 实机点击未验）


- v1.26.0 check_pptx group 形状全覆盖（坐标探针先行：子形状
  left/width 是子坐标系值非画布坐标，未缩放时 chOff==off 掩盖之，
  旧 _iter_shapes 注释写反；画布几何按 off+(child−chOff)×ext/chExt
  仿射换算，flip/rot/嵌套复合，LO 渲染实测 pic 实显 4×1in 与换算
  一致、字号不随 group 缩放；主循环递归展开，越界/图片 DPI·拉伸/
  文本/表格/调色板对子形状同等检查并报页码+形状 id——调色板此前
  已递归、原条目描述对它不成立，本轮只补 id；密度/关键页/标题/
  timing spTgt 走同一变换；合成反例五类+缩放探针回归，两示例
  check 输出与改前逐行一致零 WARN，pytest 89→92，见 pitfalls §17；
  flip/rot 未渲染实测、PowerPoint 实机未验）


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
