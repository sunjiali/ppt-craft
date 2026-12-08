#!/usr/bin/env python3
"""示例 2：用 deck_lib 生成《AI 工具选型汇报》阅读型 deck（9 页），产物写入 examples/。

与示例 1（演讲型）对照：本 deck 是阅读型——信息密度更高、带原生表格与对比页，
并用上 v1.1.0 的 section_divider / table_page / vs_page。成本数字为内部测算
示意口径，页脚已标注，非厂商报价。
"""
import os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from deck_lib import *

TOTAL = 9
prs = new_deck()

# 1 封面
cover(prs, "AI 工具选型汇报", "给 20 人运维团队选一套日常 AI 工作台",
      "内部汇报 · 阅读型 · 2026-12")

# 2 目录
toc(prs, [
    ("先定标准，再看工具", "三条选型标准先于任何产品名单"),
    ("三类工具各管一段", "对话、编程、知识检索不能互相替代"),
    ("成本一张表算清", "三种采购方案的人均月费与隐性成本"),
    ("自托管与云端对比", "同一维度逐条对照，不比感觉"),
    ("结论：组合采购", "云端订阅 + 自托管知识库，分工落地"),
], 2, TOTAL)

# 3 章节过渡一
section_divider(prs, 1, "先定标准，再看工具", "标准不定，名单越看越乱", 3, TOTAL)

# 4 标准页（左文右图，右侧三条标准卡）
def criteria_diagram(s, x, y, w, h):
    for i, (t, d) in enumerate([
            ("标准一", "数据边界可控"),
            ("标准二", "嵌得进现有工作流"),
            ("标准三", "总成本算得清")]):
        yy = y + 0.15 + i * 1.52
        rect(s, x, yy, w, 1.28, fill="card", line="line")
        rect(s, x, yy, 0.09, 1.28, fill="accent" if i == 0 else "secondary")
        add_text(s, x + 0.3, yy + 0.18, w - 0.6, 0.4,
                 [(t, dict(size=FS_CAPTION, color="secondary", bold=True))])
        add_text(s, x + 0.3, yy + 0.6, w - 0.6, 0.5,
                 [(d, dict(size=20, color="primary", bold=True))])
    add_text(s, x, y + 4.75, w, 0.4,
             [("三条标准，顺序即优先级", dict(size=FS_CAPTION, color="gray"))])

bullets(prs, "选型先过三条标准，产品名单最后看", [
    ("数据边界", "运维日志、内部文档会喂给工具，数据出不出内网是第一票否决项。"),
    ("工作流集成", "能不能接现有的工单、代码仓和文档库，决定它是玩具还是生产力。"),
    ("总成本", "订阅费只是冰山一角，培训、运维和迁移成本都要算进同一张表。"),
], 4, TOTAL, kicker="CRITERIA · 选型标准", side=criteria_diagram)

# 5 三卡：三类工具
cards3(prs, "三类工具各管一段，不能互相替代", [
    ("对话助手", "问", "查资料、写初稿、润色文档。门槛最低，全员可用，是渗透率的底盘。"),
    ("编程 Agent", "写", "改代码、写脚本、跑巡检。直接对着仓库干活，产出可验收。"),
    ("知识检索", "找", "在内部文档与历史工单里找答案。价值取决于知识库本身的质量。"),
], 5, TOTAL, kicker="TYPES · 工具分类")

# 6 章节过渡二
section_divider(prs, 2, "成本与风险", "把账算清，把边界划清", 6, TOTAL)

# 7 原生表格：三方案成本
table_page(prs, "三种采购方案，人均月费与隐性成本一张表",
           ["方案", "形态", "人均月费", "数据边界", "运维负担"],
           [
               ["全云端订阅", "商业 SaaS", "约 ¥150", "数据出内网", "几乎为零"],
               ["混合方案", "云端 + 本地知识库", "约 ¥80", "敏感数据留在内网", "中：维护知识库"],
               ["全自托管", "开源模型 + 本地部署", "约 ¥30", "数据不出内网", "高：需专人运维"],
           ],
           7, TOTAL, kicker="COST · 方案成本表",
           col_widths=[2.2, 2.9, 1.9, 2.6, 2.4],
           source="人均月费为内部测算示意口径（含摊销估算），非厂商报价，未独立核实")

# 8 对比页：自托管 vs 云端
vs_page(prs, "自托管与云端订阅，逐条同维度对照",
        ("自托管", ["数据不出内网，审计可自查",
                    "边际成本低，用得越多越划算",
                    "升级与故障都自己扛，要有运维人力"]),
        ("云端订阅", ["数据出内网，靠厂商合规承诺",
                      "按人头付费，用得少也在付钱",
                      "开箱即用，版本永远最新"]),
        8, TOTAL, kicker="VS · 部署形态对比")

# 9 结尾
closing(prs, "结论：组合采购", "对话与编程走云端订阅，知识库自托管——边界和效率两头都要",
        "AI 工具选型汇报 · 完")

out = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "examples",
                   "ai-tools-selection.pptx")
prs.save(out)
print("saved:", os.path.normpath(out))
