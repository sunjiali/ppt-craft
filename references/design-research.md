# 设计调研：优质 PPT 的做法 → 对 ppt-craft 的改法（2026-12-08）

方法说明：每个方向至少读一个一手/权威来源原文，只提炼可迁移的设计原则与
版式模式，不复制任何模板文件或受版权保护的幻灯片内容。每条按
「原则 → 对 ppt-craft 的具体改法 → 来源」组织；改法的落地状态标注在每条末尾，
未落地的进 BACKLOG.md 队列。

## 1. Duarte：大想法、对照与「三秒测试」

- **原则**：整个 deck 只服务一个 Big Idea——一句完整的话，说清主张与利害；
  叙事在「现状（what is）」与「可能（what could be）」之间反复对照，结尾落在
  「new bliss」（听众采纳后的新图景），而不是待办清单。听众是主角，
  演讲者是导师。开场建立现状不超过总时长 10%。
  → **改法**：SKILL.md 工作流第 2 步补 Big Idea 一行要求：大纲先行时先写全篇
  Big Idea 一句，封面副题默认承载它；closing 版式语义改为「new bliss 图景句」
  而非总结页。（已落地于 SKILL.md 口径，v1.10.0 文档同步）
  来源：https://getorato.com/book-summaries/resonate-nancy-duarte/（《Resonate》
  逐章摘要）；https://www.supersummary.com/resonate/summary/
- **原则**：「演示是 glance media——更像路边广告牌而不是文档；问自己：
  信息能否在三秒内被处理。」（Duarte《Slide:ology》，经 Reynolds 官网转引原文）
  → **改法**：可检查化——内容页标题超过两行即 WARN（三秒读不完的标题不是
  结论句，是段落）；要点页每页视觉元素计数上限写进 design-spec。
  （标题两行 WARN 已落地 v1.10.0；元素计数留 BACKLOG）
  来源：https://www.garrreynolds.com/design-tips/ 第 5 节

## 2. Presentation Zen：信噪比、留白、图片优势效应

- **原则**：信噪比最大化——「一个元素若删掉不损害功能，就应当删掉或弱化」；
  页脚、logo、装饰线通常可删。留白不是未完成，是有意为之（日式「間」）：
  空间引导视线、给重点留重量。图表三原则 restrain / reduce / emphasize：
  克制添加、删非必要、用对照（颜色）或一句声明式标题突出重点。
  → **改法**：design-spec 补「留白比例」可检查化表述：演讲型页面内容区
  占用 ≤60%、关键页（引言/大数字/封面）≤40%；quote_page / cover_hero 这类
  关键页天生高留白，组件层保证不被塞满（要点数上限在组件 assert 里）。
  （规范已落地 v1.10.0；占用率自动测量留 BACKLOG）
  来源：https://www.garrreynolds.com/design-tips/ 第 1/4/9 节（作者本人站）
- **原则**：图片优势效应——图片比文字更易被记住，尤其是具体、常见的事物；
  图要大，经常全屏（一张大图胜过多张小图）。
  → **改法**：现有 image_full / image_side / gallery4 已对齐此原则；补一条：
  bullets 的 side 回调画图示时优先用真实图片（add_image_cover）而非形状拼图。
  （口径写入 design-spec，v1.10.0）
  来源：https://www.garrreynolds.com/design-tips/ 第 2/6 节
- **原则**：不做「slideument」——投影页是演讲的视觉支撑，不是文档；
  演讲型 deck 的页面脱离讲述应当「几乎看不懂」，细节进备注与讲义。
  → **改法**：与 v1.7.0 备注规范互相印证，无新增代码；SKILL.md 分工口径保留。
  来源：https://www.garrreynolds.com/design-tips/ 第 3 节

## 3. 融资 deck：Airbnb 结构与 Sequoia 十问

- **原则**：Airbnb 2009 年 deck 的力量在论证顺序而非长相：问题用 3 行短句
  说清（每行一痛点、一行读完）；方案一句话说完（「一句话说不清方案，
  说明你还没想清」）；商业模式一页一行算式（10% 佣金 × 交易量）。
  → **改法**：版式层对应物已齐——问题页 = bullets（每条一行短句）、
  方案页 = big_number/quote 式一句话页、模式页 = kpi_band + 一行算式。
  新增 `kpi_band`（v1.9.0）正是为「市场规模三段（TAM/SAM/SOM）+ 关键指标」
  这类融资与汇报高频页型补的组件。
  来源：https://slidebean.com/blog/airbnb-pitch-deck （逐页拆解）；
  https://vcbeast.com/airbnb-pitch-deck-original-2009-analysis
- **原则**：Sequoia《Writing a Business Plan》十问是一套固定论证顺序：
  一句陈述句定义公司（company purpose，不是口号）→ 问题 → 方案 →
  why now（什么在最近变了）→ 市场潜力（自下而上：客户数 × 价格 × 频次）→
  竞争与替代方案（包括「什么都不做」）→ 商业模式 → 团队 → 财务 → 愿景收尾。
  → **改法**：这属于大纲层（humanize-ppt / SKILL.md 工作流）而非版式层；
  SKILL.md 第 2 步补一句指针：融资类 deck 按 Sequoia 十问排大纲。
  市场潜力页版式 = kpi_band（自下而上三段数字）。（口径落地 v1.10.0）
  来源：https://www.roundfunded.com/en/blogs/sequoia-pitch-deck-template-2026
  （对照 Sequoia 官网现行版逐项核对）；https://lomitpatel.com/articles/sequoia-capital-pitch-deck-the-template-for-fundraising/

## 4. 咨询风：action title、金字塔与来源行

- **原则**：每页标题是完整句子的 action title——陈述该页的结论（含动词、
  最好含量化比较），只读全部标题即可读出整套论证（storyline test）；
  标题最多两行。页面结构自上而下：结论先行（金字塔原理），支撑点 MECE。
  → **改法**：ppt-craft 现行「结论句标题」口径与此同源，补可检查化一条：
  check_pptx 对标题类文本框做「行数估算 > 2 行 → WARN」（v1.10.0 落地）；
  design-spec 写明 action title 的检验法（只读标题串成短文）。
  来源：https://genppt.com/blog/mckinsey-slides （含 McKinsey 原页标题
  before/after 对照）；https://perceptis.ai/blog/how-to-create-a-slide-like-mckinsey-or-bcg
- **原则**：每个数字有来源行（source line，页脚小字）；图表类型按「要做的
  比较」选，不按习惯选；一页一信息一图表（one message, one exhibit），
  图表带一句 read-out（该看什么）。
  → **改法**：ppt-craft 已有页脚来源口径与 chart_page 右侧注解（即 read-out）；
  补规范一条：chart_page 的 notes 第一条应是 read-out 句而非背景介绍
  （design-spec 图表节，v1.10.0 同步）。
  来源：https://www.autopresent.ing/blog/what-is-a-mckinsey-style-presentation/ ；
  https://divrite.ai/blog/how-to-make-a-mckinsey-style-presentation/

## 5. 2025–2026 趋势：极简+大字、数据叙事、设计系统化、无障碍

- **原则**：2026 年主流是「极简版面 + 粗大字型」：排版本身成为主视觉；
  数据叙事简化——一个图表一个洞见，标题写成结论，注释标出峰值与转折；
  圆角柔和形状分组信息；无障碍成为设计项：正文 24–32 pt、标题 44–64 pt、
  强对照。
  → **改法**：cover_hero 变体（66–72 pt 超大标题 + 更大留白）正是大字趋势的
  版式落地（v1.10.0）；字阶口径与本 skill 现有 Display 54 的关系在
  design-spec 里写明（hero 是封面专用档，不进正文字阶）。图表结论标题与
  注释规范已与现行 chart_page 对齐，无新增。
  来源：https://slidesgo.com/slidesgo-school/ai-presentations/presentation-design-trends-2026 ；
  https://slidesgo.com/presentation-trends ；字号区间见
  https://www.accio.com/business/trending-slides-skeleton（汇编 8 个来源）
- **原则**：AI 生成 deck 的竞争点从「快」转向「设计系统内建」——间距、
  字阶、层级在生成时就被约束（Beautiful.ai 的 Smart Slides 思路：
  内容变化时版式自动保持整齐），以及「结构先行、叙事内建」。
  → **改法**：这正是 ppt-craft 的组件库+校验器路线（设计系统即代码），
  本条是对既有路线的外部印证，不产生新条目；写进 design-spec 来源节备查。
  来源：https://www.instagram.com/p/DZ-YHCXmjgJ/（Beautiful.ai 官方账号
  「4 AI Presentation Trends Reshaping 2026」）；工具横评见
  https://valasys.com/best-ai-presentation-software-marketers-2026/

## 6. 苹果 keynote：一页一事、数字即主角、暗底高对照

- **原则**：一页一个大想法——一个粗词/短语、一张图或一个戏剧化数字，
  其余皆空：iPhone Air 页 90% 是空白（黑底，中央产品侧影 + 「5.6 mm」）；
  「500 billion」自拍数一页里数字占一半以上高度、字号约 150–200 pt，
  是普通 PPT 平均字号的 5–10 倍。深色底 + 高对照白字是其标志画面。
  → **改法**：①quote_page（v1.9.0）即「一句话占满一页」的 keynote 页型；
  ②big_number 已有 110 pt 主数字，与 150–200 pt 的差距在 design-spec 里
  标注为「keynote 演讲型可上探 150 pt」口径（组件参数化留 BACKLOG）；
  ③暗色主题已具备深底高对照，无新增。
  来源：https://www.inc.com/carmine-gallo/apple-just-used-this-presentation-trick-to-make-the-iphone-17-message-stick/91238604
  （Carmine Gallo 对 iPhone 17 发布会逐页分析）；Keynote 为 Jobs 演讲风格
  而造的历史与「单图/单词/暗底」极简主义见
  https://github.com/esaruoho/apple/blob/HEAD/analysis/keynote-origin-history.md

## 汇总：本次落地的改法（v1.9.0 / v1.10.0）

| 改法 | 版本 | 出处 |
|---|---|---|
| timeline_page 时间线页（里程碑是融资/汇报/产品页的高频结构） | v1.9.0 | §3、§5（Slidesgo 时间线页型） |
| quote_page 大引言页（一页一事的 keynote 页型） | v1.9.0 | §6、§2 |
| kpi_band 指标带页（TAM/SAM/SOM 与经营指标的标准页型） | v1.9.0 | §3、§4 |
| cover_hero 封面变体（66–72 pt + 大留白） | v1.10.0 | §5、§6 |
| section_divider 章节进度指示（当前位置信号） | v1.10.0 | §2（重复/信号原则的延伸） |
| check_pptx 标题两行 WARN（action title + 三秒测试可检查化） | v1.10.0 | §1、§4 |
| design-spec 补一页一事/标题即结论/留白比例可检查表述 | v1.10.0 | §1、§2、§4 |

未落地、进 BACKLOG 的：标题动词/量化词启发式检查、页面元素密度自动测量、
big_number 字号参数化（110→150 pt keynote 档）。
