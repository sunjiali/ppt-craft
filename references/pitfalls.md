# 常见坑清单（python-pptx 为主）

调研日期：2026-12-08。每条 = 现象 → 根因 → 正确做法。

## 1. 中文字体设了不生效（最高频）
- 现象：`run.font.name = "微软雅黑"` 后中文仍是宋体/默认字体。
- 根因：`font.name` 只写西文字体节点 `a:latin`；中文走东亚字体节点 `a:ea`，没写就继承主题。
- 做法：同时写 `a:ea`（`deck_lib.set_font()` 已封装）；且目标机器要有该字体，
  没有会回退——跨机器交付优先选普遍字体（微软雅黑/思源黑体），或交付时附 PDF 版。

## 2. 默认画布是 4:3
- 现象：新建 Presentation 不设尺寸，出来是 10" × 7.5"（4:3）。
- 做法：建档第一行就设 `slide_width=Inches(13.333), slide_height=Inches(7.5)`
  （= 12192000 × 6858000 EMU）。校验脚本会查比例，FAIL 即返工。

## 3. 文字溢出无人警告
- 现象：文本框内容超出框体甚至画布，生成库不报错，渲染时才发现截断/压边。
- 根因：python-pptx 无几何/溢出校验；`fit_text()` 需本机字体文件量测且改后不自动重算。
- 做法：生成侧控字数（标题 ≤ 26 字、正文条 ≤ 30 字×2 行）；校验脚本做估算溢出检查；
  最终以 LibreOffice 渲染图目检为准。

## 4. 占位符残留
- 现象：用模板版式建页又没填满，占位符里留着「Click to add title」类提示文字，
  在某些渲染器/语言包下会显形。
- 做法：优先用空白版式（layout 6）自绘；必须用占位符时逐个填满或删除。
  校验脚本扫残留关键词。

## 5. 形状越界静默裁剪
- 现象：坐标算错，形状一半在画布外，库不报错，PowerPoint 里直接被视觉裁掉。
- 做法：所有坐标从网格常量推导；校验脚本查每个 shape 的 right/bottom 是否超画布（留 0.02" 容差）。

## 6. 假图表（矩形拼条形图）
- 现象：用矩形逐个画条，产物里没有图表对象，用户改不了数据、标签对不齐。
- 做法：一律 `add_chart` 原生图表；同理表格用 `add_table`，不要用文本框拼格子。

## 6.5 图表数据标签设了却不显示（本 skill 实测踩中）
- 现象：`ser.has_data_labels = True` 后渲染图上没有数值标签，XML 里 `dLbls` 明明存在。
- 根因：python-pptx 只创建 `dLbls` 元素，`showVal` 默认为 0；另 `chart.has_title`
  不关时系列名会被当成图表标题显示，与页面标题重复。
- 做法：`data_labels.show_value = True` 显式开启并设字体/颜色/位置；
  `chart.has_title = False`。deck_lib.chart_page 已按此实现（2026-12-08 实测修复）。

## 6.6 横条类目倒序与折线标签（v1.21.0 实测）
- 现象：`BAR_CLUSTERED` 默认把传入的第一个类目画在最底部，整列上下
  与传入顺序颠倒；只设 `category_axis.reverse_order = True` 后首类目
  回到顶部，但数值轴刻度标签随之跑到图表上方。
- 做法：reverse_order 之外再把 valAx 的 `c:crosses` 设为 `max`
  （python-pptx 无 API，XML 层改），数值标签才回到图表下方。
  deck_lib.chart_page(kind="bar") 已按此实现，LibreOffice 渲染实测
  类目顺序与传入一致。附带实测：多系列 bar 的图例顺序被渲染器
  倒置（后加的系列排前面），属渲染器行为，未做修正。
- 折线：数据标签位置 `OUTSIDE_END` 对折线非法，只能 `ABOVE`；
  系列色走 `ser.format.line`（2.75pt）+ 标记点填充，`ser.format.fill`
  对折线不画。多系列数值贴近时 ABOVE 标签仍可能相撞，目检留意；
  必要时拉开系列或改竖柱。chart_page(kind="line") 已按此实现。

## 6.7 图表数值格式与截断轴（v1.28.0 实测）
- 现象：不设格式时数据标签与刻度全是渲染器默认——占比数据 0.35
  就显示 0.35、大数无千分位；只给数据标签设格式、刻度不设，
  同一页标签 35% 与刻度 0.5 并存自相矛盾。
- 做法：`chart_page(value_format=...)` 一处传入、同时写
  `series.data_labels.number_format` 与
  `value_axis.tick_labels.number_format`，并置
  `number_format_is_linked=False`（否则跟随源数据格式、渲染器
  可能忽略显式串）。`"0%"`/`"#,##0"`/`'0.0,,"M"'` 三档 LibreOffice
  渲染实测标签与刻度一致（35%/50%、35,000、3.5M），XML 读回
  formatCode 两处一致；bar 值轴是横轴、同一 API 生效，刻度在下方。
- 截断轴：`axis_min/axis_max/axis_major` 写 valAx scaling/majorUnit；
  柱/条形 `axis_min>0` 条长比≠数值比，check_pptx WARN（折线不报），
  口径见 design-spec 图表节。PowerPoint 对格式串的解释未实机验
  （本机无 PowerPoint），格式串均为 Excel 标准写法。

## 6.8 堆积条段内标签与图例序（v1.31.0 探针实测）
- 现象：`BAR_STACKED` 类目默认仍首类目在底（同 §6.6），倒序修正
  （reverse_order + valAx crosses=max）同样有效、数值刻度回下方；
  但 §6.6 的图例倒置在堆积条**不复现**——探针四段图例甲乙丙丁
  自左向右与传入/段序一致（LibreOffice 渲染实测）。PowerPoint
  图例序未实机验，按 OOXML 系列序应与传入一致。
- 标签位置：`OUTSIDE_END` 对堆积条无段外语义，LO 渲染直接落
  段内居中，与 `CENTER` 看不出区别；显式写 `CENTER` 才与
  PowerPoint 语义对齐，不要靠渲染器兜底。
- 标签颜色：段内标签压系列填充，固定 ink 压 primary 段只有
  1.22:1（探针页墨字压深蓝段不可读）。做法：逐段在 ink/on_deep/
  bg 三候选里按 WCAG 对比度取最高（`_segment_label_color`）——
  浅色主题 on_deep 压深段、ink 压 accent 段，暗色主题系列填充
  偏亮、ink/on_deep 同为浅字（1.86–2.20:1），靠 bg 深字兜底；
  常用四色 primary/secondary/accent/gray 三主题实测最低
  4.62:1，过普通字 4.5 线。冷门填充 accent_text 段最高也只有
  3.90–4.47:1，选色时避开。
- 窄段残余：段占比约 3% 时段内标签宽于段本身，溢出压相邻段/
  被段边裁切（验证 deck 实测）；8% 段可容纳。段太窄先合并为
  「其他」，或把数值写进注解，不要指望标签自动外移——原生
  堆积条没有这种布局。
- 守卫与检查：段数 >4 报错不建页（规范上限）；截断轴 WARN 对
  堆积条生效（条长编码总量，check_pptx 的 BAR 判定覆盖
  BAR_STACKED，有回归用例）。

## 7. 主题色漂移
- 现象：用 `MSO_THEME_COLOR` 或不设色，换个 PowerPoint 主题整套配色变样；
  或每页手写色值写出五种蓝。
- 做法：全部颜色用显式 RGB 常量（deck_lib.PALETTE），全 deck 只引用常量，不手打色值。

## 8. 图片比例变形 / 模糊
- 现象：add_picture 同时给 width 和 height 把图拉变形；或小图拉满页糊掉。
- 做法：只给一个维度让其等比缩放，需要裁切用 crop 属性；图片分辨率至少为
  显示尺寸（英寸）×150 DPI。
- 机器执行（v1.22.0）：check_pptx 按 crop 后的有效像素 ÷ 显示英寸算有效
  DPI（横/纵取小者），<100 WARN 并报实测 DPI 与页码；显示宽高比与 crop 后
  源图宽高比偏差 >2% WARN（疑似拉伸）。只 WARN 不 FAIL。两个 DPI 数不打架：
  **150 是制作建议值**（选图时按它备图，投影放大仍清晰），**100 是报警值**
  （低于它肉眼可见地糊）；100–150 之间「够用但不富余」不报警，避免旧 deck
  一夜全黄。crop 必须计入有效像素：cover-crop 后显示的只是 srcRect 区域，
  按整图宽高比判拉伸会把正常裁切误报成变形，按整图像素算 DPI 会漏报重裁
  后跌破下限的图（合成三例 + 单元阈值用例在 tests，v1.22.0 实测）。

## 9. 导出 PDF/图片保真
- 现象：LibreOffice 渲染与 PowerPoint 有细微差异（字体替换、行距、图表样式）。
- 做法：渲染校验只用来抓「截断/重叠/越界」类硬伤，不当像素级验收；
  本机缺目标字体时先装字体再渲染（本机已备 Noto Sans CJK SC）；
  正式交付前提醒用户在 PowerPoint 里终检一遍。

## 10. Markdown 路线的 PPTX 是图片
- 现象：Marp/Slidev 导出的 .pptx 每页一张图，文字不可选不可改，还常丢备注。
- 做法：选这条路线前向用户声明；需要可编辑就回原生路线，不要事后补救。

## 11. 转场元素位置插错 = 文件损坏（v1.6.0 实测）
- 现象：给 slide XML 手工加 `<p:transition>` 后，python-pptx 能打开，
  PowerPoint 却报「文件损坏，需要修复」。
- 根因：python-pptx 没有转场 API；而 CT_Slide 的子元素有强制顺序
  `cSld → clrMapOvr → transition → timing → extLst`，transition 追加到
  末尾或插到 cSld 之前都违反 schema，PowerPoint 严格校验、直接判损坏。
- 做法：用 `deck_lib.set_transition()` / `apply_transitions()`（已固定把元素
  插在 clrMapOvr 之后）；校验脚本会验位置序与子元素合法性，非法 FAIL。
- 验证边界（诚实说明）：转场是放映期效果，PDF/图片导出不可见。本 skill 的
  验证止于「XML 结构与属性逐项核对 + python-pptx 重开 + LibreOffice 转换
  不报错 + 校验器正反用例」，**PowerPoint 实机放映效果未验**；正式演讲前
  请在 PowerPoint 里放映一遍确认。

## 12. 母版/版式层 python-pptx 只有只读面（v1.16.0 实测）

- `SlideMaster.shapes` / `SlideLayout.shapes` 是只读序列（无 `add_textbox`
  等方法）；`Slide.follow_master_background` 文档说可赋值，1.0.2 实测
  无 setter。母版背景填充可写（`master.background.fill`），其余都要
  XML 层动手：继承母版背景 = 删单页 `p:cSld/p:bg`；版式层加形状 =
  把构造好的 `<p:sp>` 挂进版式 `spTree`；新增版式 = 克隆 Blank 版式
  part（新 partname + 与母版双向 rel + 母版 `sldLayoutIdLst` 注册，
  缺一渲染器找不到版式）。deck_lib 的 `_ensure_content_layout` 是现成实现。
- `p:cSld` 的 `showMasterSp="0"`（隐藏母版图形）LibreOffice 24.2 实测
  忽略——封面照样印出母版/版式页脚。无页脚页与内容页靠**不同版式**
  区分，不要指望这个属性。
- 版式层 `a:fld type="slidenum"` 页码域 LibreOffice 按实际页序求值
  （实测 1/3、3/3 正确）；域的缓存文本 `‹#›` 只在不求值的渲染器里
  露出。PowerPoint 实机未验（本机无 PowerPoint），属标准 OOXML 域。

## 13. autoshape adjustment 语义各形状不同（v1.17.0 实测）

- `shape.adjustments[i]` 的含义逐形状定义、默认值也不直观，凭感觉填
  必翻车：STAR_5_POINT 的 adj 是内半径比（默认 0.191 星芒太瘦，
  0.25 粗壮可辨，≥0.38 撑成五边形）；RIGHT_ARROW 的 adj 是
  （杆高比, 箭头长比）；DONUT 的 adj 是环厚比；MATH_MULTIPLY 的
  adj 是笔画粗比。改 adjustment 必须渲染目检，不许只看数值。
- MSO 没有对勾 autoshape：`shapes.build_freeform` 画多边形是现成路
  （坐标传 Inches 长度、add_line_segments(close=True) 收口）。
  × 不要用 CROSS 旋转 45°（旋转后包围盒溢出 1.41 倍），
  MATH_MULTIPLY 本身就是盒内 ×。
- 复合图标的「镂空」是底色形状盖上去，不是真布尔挖洞——底面换色
  （卡面/深色页）时镂空色要跟着换，否则露出色块。

## 14. 动画 timing XML：可做，fade/appear 进入已进主线（v1.19.0 spike → v1.20.0 API → v1.30.0 appear）

- 现象：python-pptx 没有任何动画 API（比转场更彻底——转场至少只是一个
  元素，动画是整棵 `p:timing` 时间轴）。要给形状加进入动画，只能手写
  cTn 树挂到 slide XML。
- **结论：可做。** 最小实现路径（spike 在 `prototypes/animation-timing/`，
  一页一文本框点击淡入 700ms，`check_pptx` PASS 零 WARN）：
  `p:timing → p:tnLst → par(tmRoot) → seq(mainSeq, prev/nextCondLst)
  → par(onClick) → par → par(presetID=10, presetClass=entr,
  nodeType=clickEffect) → set(style.visibility=visible)
  + animEffect(transition=in, filter=fade, dur=700)`，
  目标形状用 `p:spTgt spid=<shape_id>` 指。`p:timing` 必须落在
  CT_Slide 子元素序的 timing 位（transition 之后、extLst 之前），
  cTn id 页内唯一正整数（从 1 顺序分配即可）。
- 实测证据：LibreOffice 24.2 转 PDF/PPTX 均不报错；**往返转回 PPTX 后
  timing 树仍在**（presetID=10、filter=fade 保留，spid 随 LO 重编号
  同步更新）——说明 LO 把它当真动画解析并回写，不是忽略丢弃。静态
  导出里动画框以最终态可见（预期：动画只在放映期存在）。
- 检查器面已落地：`check_pptx` 有 `p:timing` 时验位置序、tnLst 唯一、
  cTn id 唯一、dur/presetClass/nodeType 枚举、spTgt 指向本页形状，
  非法 FAIL（正反用例在 pytest）；无动画的旧 deck 输出不变。
- v1.20.0 已收进主线：`deck_lib.add_entrance(slide, shape,
  kind="fade", duration_ms=700, trigger="click")`。同页多次调用合并进
  同一棵树——每次调用往 mainSeq 追加一个点击 par，cTn id 从已有最大值
  续排（骨架 2 个 + 每效果 5 个）；页上已有 timing（spike 或外来工具
  写的）只追加、绝不覆盖重建，无 mainSeq 或 id 非法直接报错且不动原树。
  未知 kind/trigger、非正整数时长、跨页形状都报错，不留半棵树。
  双形状双点击实测：检查器动画计数=2 零 WARN，LO 往返后两个 preset
  效果/filter/id 保留、spid 随重编号同步（LO 会把点击 cond 的
  `evt="onClick"` 归一化掉、只留 `delay="indefinite"`，mainSeq 里
  indefinite 本身即等待点击，属 LO 回写口径）；旧示例 slide XML
  逐字节不变（opt-in）。
- v1.23.0 触发档补齐：`trigger="with_previous"`（nodeType=withEffect，
  挂进上一效果所在的并行组、与之同时）/ `"after_previous"`
  （nodeType=afterEffect，同一点击步内新开一个并行组、上一组结束后
  接续，不用再点）。树形：点击步 par 的 childTnLst 下并列多个并行组
  par（fill=hold、stCond delay=0），组间按序、组内同时；with 追加进
  末组，after 新开一组——after 之后再 with 挂进 after 的组。页上无
  前置效果时 with/after 直接报错，不生成悬空档。click 档输出与
  v1.20.0 逐字节一致（效果子树三档共用、只差 nodeType）。
  实测：三形状 click+with+after 验证 deck check_pptx PASS 零 WARN
  （动画计数=3、cTn id 1–14 续排）；**LibreOffice 往返转 PPTX 后
  三效果全保留**（nodeType click/with/after、presetID=10、
  filter=fade、时长 700/700/450，spid 随重编号同步），归一化同前：
  点击 cond 的 `evt="onClick"` 被 LO 去掉、只留 `delay="indefinite"`，
  seq 的 prev/next cond 去掉 delay 只留 evt。检查器新增触发档组合
  检查：点击步首个效果是 with/after（悬空）、步内第二个
  clickEffect、preset nodeType 非三档均 FAIL（反例在 pytest），
  LO 往返件同样 PASS。
- v1.30.0 第二档 appear（扩档纪律：先 spike 后进 API，一次一档）：
  探针单形状 presetID=1、presetClass=entr、无 animEffect、只有
  set(style.visibility=visible)，check_pptx PASS；两种时长写法
  （preset cTn 无 dur / 带 dur=700）LibreOffice 往返均保留
  presetID/presetClass/nodeType 与 spid 同步重编号，选带 dur 版——
  `duration_ms` 写在 preset cTn 的 dur 上作效果槽位：形状在槽位
  开始即出现，时长只决定 after_previous 接续节奏（fade 的时长在
  animEffect cTn 上，preset cTn 无 dur，两档写法不同勿混）。
  树形差异仅此：appear 效果子树比 fade 少 animEffect 一节
  （cTn 计数 click 档 4 vs 5），其余骨架/触发档共用同一追加路径，
  fade 输出与 v1.23.0 逐字节不变（timing XML 哈希实测）。
  三触发档 + 与 fade 混排验证 deck check PASS 零 WARN，LO 往返
  5 个效果 presetID/nodeType/dur/filter 全保留、spid 同步，
  渲染目检干净。检查器新增已知档 presetID↔filter 配对校验：
  entr presetID=10 须恰带 filter=fade、=1 须无 animEffect，配错
  FAIL（反例：fade 带 wipe、fade 缺 filter、appear 带 filter）；
  未知 presetID 只验结构不判配对，外来 deck 不误杀。
- 验证边界（诚实说明）：**PowerPoint 实机放映未验**（本机无
  PowerPoint），与转场 §11 同级——结构对照 ECMA-376 + LO 往返保留
  是目前能到的最强证据。只验了 fade/appear 两个 preset；其余
  preset（fly/wipe/zoom…）的 presetID/filter 对照表未逐个实测，
  不许凭表批量上，API 对未知 kind 直接报错。段落级 build
  （`p:bldLst`）仍未做——后续一次只加一档、每档过检查器正反用例。

## 15. alt 替代文本：descr 默认是文件名，图表 descr 过不了 LibreOffice（v1.24.0 实测）

- 替代文本住在形状的 `p:cNvPr/@descr`（图片在 `p:nvPicPr` 下、图表
  graphicFrame 在 `p:nvGraphicFramePr` 下），PowerPoint 无障碍检查器与
  读屏读的都是它。deck_lib 的 `alt` 参数（image_full / image_side /
  add_image_cover / chart_page，gallery4 每项第三元）写的就是这个属性。
- **坑一：python-pptx `add_picture` 默认把源文件名写进 descr**（如
  `descr="verify.png"`）。所以「descr 非空」≠ 有 alt——读屏会把文件名
  念出来，PowerPoint 检查器也不认。check_pptx 的 alt 覆盖统计因此把
  文件名式 descr（`*.png/jpg/...`）判为未覆盖。图表 graphicFrame 无此
  默认，descr 初始为空。
- **坑二：LibreOffice 往返保留图片 descr、丢弃图表 descr**（v1.24.0
  实测：三页验证 deck LO 转 PPTX 后图片 alt 全保留、图表 alt 变空，
  alt 覆盖 4/6 → 3/6）。即图表 alt 目前只在 PowerPoint 面成立；经
  LibreOffice 编辑/转换过的 deck 图表 alt 会丢，交付前以 check_pptx
  覆盖行为准复查。PowerPoint 实机读屏未验（本机无 PowerPoint），
  证据等级同 §11/§14：结构对照 ECMA-376 + LO 往返（图片面）。

## 16. 目录内部跳转：hlinkClick 结构、链接色与验证边界（v1.25.0 实测）

- 内部跳转的 XML：标题 run 的 `a:rPr` 下挂
  `<a:hlinkClick r:id="rIdN" action="ppaction://hlinksldjump"/>`，
  `r:id` 是本页 part 到目标 slide part 的 rel（reltype
  `.../relationships/slide`）。python-pptx 无内部跳转 API
  （`run.hyperlink` 只做外部 URL），只能 XML 层写。两个落位约束：
  hlinkClick 在 CT_TextCharacterProperties 子元素序里排在
  latin/ea/cs 之后（插前面 PowerPoint 判损坏）；同一目标多次
  `relate_to` 复用同一 rId，多条目录指同页不产生重复 rel。
- **目标页必须先建好**：链接是 part 间 rel，指向不存在的页无从
  建起。带链接目录的标准顺序：先建封面与各章节页 → 建 toc
  （`targets` 传 slide 对象 / 1 起页序号 / None，页序号按调用
  时刻解析成 slide 身份）→ `move_slide(prs, toc_slide, 1)` 挪到
  封面后。挪页只动 sldIdLst 顺序，rel 与跳转目标不受影响，
  slidenum 页码域按新页序渲染。
- **坑一：链接 run 会被渲染器改色加下划线。** 模板主题
  `hlink=0000FF`/`folHlink=800080`（Office 默认蓝/紫），
  LibreOffice 拿它覆盖 run 的显式颜色并自动加下划线——目录条目
  直接变蓝字下划线（v1.25.0 实测渲染），LO 往返还会把 0000FF
  写回 XML 触发检查器调色板 WARN。修法两件套：run 的 rPr 写
  `u="none"` 压下划线；`new_deck` 把主题 hlink/folHlink 改成
  色板 primary/secondary（theme part 在 python-pptx 里是通用
  Part、无 `_element`，须 blob 层解析改写）。修后 LO 渲染与
  PDF 里链接条目与普通条目同色无下划线，往返件检查器零 WARN。
  代价：可点性无视觉提示，只靠悬停光标——这是刻意的版式选择。
- **坑二：形状级链接过不了 LibreOffice PDF。** 把 hlinkClick 挂
  在形状 `p:cNvPr` 下渲染干净（整框可点、无改色），但 LO 转
  PDF 时不生成 link annotation（实测 0 条）；run 级则生成
  `/Subtype/Link` annotation 且 Dest 指向正确页（实测第一/二章
  分别落到第 3/4 页）。阅读型 deck 要 PDF 可点就用 run 级，
  这也是 toc targets 的实现选择。
- 检查器面：check_pptx 验全部 `a:hlinkClick`——r:id 悬空、内部
  跳转缺 r:id 或目标非 slide part、action 非 `ppaction://`
  形式均 FAIL（反例在 pytest）；其余 ppaction 值
  （hlinkshowjump 等外来 deck 合法动作）只验 r:id 可解析。
- **外部超链接（v1.27.0）**：`deck_lib.add_link(run, url)` 给任意
  run（来源注/参考文献/产品链接）挂外链——python-pptx
  `run.hyperlink.address` 写 external rel（reltype `.../hyperlink`、
  `TargetMode="External"`）+ rPr 下无 action 的 `a:hlinkClick r:id`，
  落位在 latin/ea/cs 之后（实测）。生成面先校验后写 XML：只接受
  http/https/mailto，`javascript:`/`file:`/本地路径/空串/含空白/
  http(s) 无主机名一律报错且 run 与 rels 原样不动；run 已有链接
  时替换不叠加。外观实测（LibreOffice 渲染）：`u="none"` 压掉
  下划线、不出现 Office 蓝，但 LO 拿主题 hlink（new_deck 已收进
  色板 primary）**覆盖 run 显式色**——灰色来源注里的链接显
  primary 色，恰成弱可点提示；想要与正文完全同色在 LO 面做不到，
  这是渲染器行为不是 XML 缺失。LO 转 PDF 生成 `/URI` link
  annotation 且与传入 URL 逐字一致（https 带 query、mailto 均
  实测）；LO 往返 PPTX 外链保留、检查器零新增 WARN。
- 检查器面（v1.27.0 补）：r:id 指向 external rel 时 target scheme
  非 http/https/mailto → FAIL（外来 deck 塞 `javascript:` 同样
  拦，反例在 pytest）；无 r:id 又无 action 的死链接 FAIL；汇总行
  分开报内部跳转/外部链接计数。内部跳转既有判定不变。
- 验证边界（诚实说明）：**PowerPoint 实机点击未验**（本机无
  PowerPoint），证据等级同 §11/§14：ECMA-376 结构 + 检查器
  解析 + LibreOffice PDF annotation 落点/URI 实测 + LO 往返保留。
  PowerPoint 面按 rPr 显式格式渲染（primary 色、u=none）是
  规范推断，未实机确认；外链在 PowerPoint 里是否保留 run 显式
  色（LO 不保留）同样未实机确认。

## 17. group 子形状坐标是子坐标系值，不是画布坐标（v1.26.0 探针实测）

- **探针**：pic（1,1,2×2in）+ 文本框（4,1,3×1in）成组后，XML 层只改
  `grpSpPr/a:xfrm` 的 `ext`（cx×2、cy×0.5，`chExt` 不动）造缩放
  group。python-pptx 读回的子形状 `left/top/width/height` **原样
  不变**——它们是子坐标系（chOff/chExt 空间）的值，不是画布绝对
  坐标。旧 `_iter_shapes` 注释写「已是画布绝对坐标」是错的：group
  未缩放且 chOff==off 时两者恰好相等，把这件事掩盖了。
- **换算公式**（LibreOffice 渲染实测吻合：pic 实显 x∈[1,5]in、
  y∈[1,2]in 即 4×1in，文本框中心落在 10in）：
  `x_canvas = off_x + (x_child − chOff_x) × ext_cx / chExt_cx`，y 同理；
  `flipH/flipV` 在 ext 矩形内镜像，`rot` 绕 ext 矩形中心顺时针旋转，
  嵌套 group 逐层复合。check_pptx 用仿射变换实现
  （`_iter_shapes_transformed`），包围盒取四角变换的 min/max，
  图片显示宽高取形状宽高乘变换列范数（旋转不改变实际显示尺寸）。
- **字号不随 group 缩放**（LO 实测：0.5× 纵向缩放下 8pt run 渲染
  高度不变，框变矮、字不变）。所以字号下限按名义字号判、文本溢出
  按换算后的显示框判，两者口径不同，别混。
- 检查器面（v1.26.0）：主循环递归展开 group，越界/图片完整性与
  DPI·拉伸/文本（残留、ea、字号、溢出）/表格/调色板对子形状与
  顶层同等生效，报告带页码+形状 id；密度占用、关键页/标题判定、
  timing 的 spTgt 指向也走同一变换。注：调色板检查此前已递归
  （`collect_colors`），BACKLOG 原描述「全部盲视」对它不成立，
  本轮只给它补了形状 id。形状自身 `rot` 仍不计入包围盒（与顶层
  形状既有口径一致）；group 自身填充不查（只查叶子形状）。
- 验证边界：坐标换算经 LibreOffice 渲染实测（缩放/未缩放两件）；
  flip/rot 分支按 ECMA-376 语义实现、pytest 只覆盖缩放与嵌套，
  PowerPoint 实机未验（本机无 PowerPoint，证据等级同 §14/§16）。

## 18. 文本对比度：accent 橙压浅底不过线，底色判定不能只看页背景（v1.29.0 实测）

- **实测**：三主题全部组件字色×底色组合按 WCAG 相对亮度量过
  （表在 design-spec「文本对比度」节）。唯一破线的是浅色主题
  accent 橙压浅底：default `#E8833A` on bg/card = 2.59/2.71:1，
  墨蓝 `#ED7D31` = 2.77/2.53:1，大字线 3:1 都过不了（目录号、
  卡片大字、大数字、时间线日期、对比页右栏头白字全中招）。
  其余组合全过，最贴线 gray on bg（default）4.62:1。
- **单色无解，拆角色**：把 accent 整体加深会连带压低它在 deep
  底上的比值（章节号/深底引号）；墨蓝主题里对 card ≥3:1 须
  相对亮度 ≤0.270、对 deep ≥3:1 须 ≥0.306，区间为空。故
  v1.29.0 新增 palette 角色键 `accent_text`（`#CE621F`，暗色
  主题与 accent 同值）管浅底文字与对比右栏头，accent 只管填充
  与 deep 上的大字。11 键旧自定义 palette 缺 accent_text 时
  回退 accent 本色。check_pptx 的 THEME_HEX 同步加了新色值。
- **底色判定三档（检查器面）**：形状自身实色填充 → z 序下方
  完整包含文字框的最近不透明形状（卡面/栏头）→ 页/版式/母版
  `p:bg` 实色。只看页背景会把「bg 色字压 accent 栏头」误判成
  bg 压 bg（1:1 假警报），垫底形状这一档是必需的。图片/渐变/
  半透明（`a:alpha`<100%）/主题色（schemeClr 未解析）/部分
  重叠一律跳过：`image_full` 标题条（deep 78% 压图）因此不查，
  靠选图纪律（画面下部偏暗）保证，见 design-spec 豁免面。
  表格单元格只查显式实色填充（无填充时底色由表格样式决定）；
  图表内部文字与版式层页脚不在检查面，靠 design-spec 实测表。
- **阈值口径**：普通字 4.5:1、大字（≥18pt 或 ≥14pt 粗体）3:1，
  只 WARN 不 FAIL。字号/粗体未显式（继承）时只按 3:1 判——
  低于它无论继承成什么都不过，其余宁漏报不误报，同标题质量
  启发式口径。命中按（页，字色，底色，阈值）去重报实测比值。

## 19. 文本框重叠：名义框交叠 ≠ 字形相压，阈值须全版式标定（v1.32.0 实测）

- **盲区**：重叠是渲染目检头号硬伤（§9），但密度检查用包围盒并集，
  两文本框互压字占用率反而更低；v1.32.0 前检查器对重叠全盲。
- **标定实测**（三主题 × 25 页全版式 deck，含 kicker/图标/四图型/
  大数字两档/VS/image_full；几何与主题无关，三主题数值逐项相同）：
  合法版式的名义框交叠最大 25%——cover 标题框高 1.6in、副题在
  其下 1.45in 处起，交叠占副题框 25%，但 54pt 字形只占标题框上半、
  渲染目检不压副题。其余：quote_page 大引号压引文框 20%、
  big_number size=150 数字框压说明框 16%、timeline 6 节点两端
  标签框互压 11%（居中文字字形不碰）、toc 条目标题/说明 8%、
  header kicker/标题 6.7%。本库文本框高度普遍留有余量，名义交叠
  是常态——阈值若按「交叠即报」设，全版式 deck 会满屏假警报。
- **口径**：同页双文本形状（文本框/带字 autoshape/非空表格）画布
  包围盒交叠 >较小框 30%（合法最大值 25% + 5pt 余量）→ WARN 报
  页码+两 id+占比，只 WARN 不 FAIL。同尺寸标题错开半框高 50%、
  小标签整框落进大文本框 100% 均命中（合成反例 + LO 渲染对照：
  命中页字形确实互压）。group 子形状走 §17 仿射变换几何。
- **刻意叠放面靠结构规则排除**，不设形状名白名单：VS 圆标压卡片、
  image_full 标题压半透明标题条/全幅图、卡片与栏头文字压无字矩形，
  被压方都无文本；图表框不算带文本形状（标注框压图是自觉做法），
  表格算。两示例与三主题全版式零新增 WARN。
- **残余漏报面（明示）**：≤30% 名义交叠不报——框垫得厚时字形可能
  已相压（如 timeline 长标签居中互碰、交叠只有 11%）；形状自身
  rot 不计入包围盒（同 §17 既有口径）。渲染目检仍是重叠的最终兜底。

## 来源

- a:ea 东亚字体节点与顺序、16:9 三套等价尺寸（Inches 13.333×7.5 / 960×540pt /
  LAYOUT_WIDE）、三条代码路线实跑：掘金《从手动排版到工业化生产线：PPT 批量制作
  的三条可复现技术路线》（Windows 11 + Python 3.13 + python-pptx 1.0.2 实跑验证）。
- font 只写 latin、fit_text 依赖字体文件、段落级设置被 run 级覆盖：python-pptx
  官方文档口径整理（biegao.ai 汇总页，标注依据官方资料）。
- 无溢出/越界校验、autofit 是 PowerPoint 渲染期行为：Zylos Research
  《Template-Driven Document Generation for AI Agents》（2026-07-03）。
