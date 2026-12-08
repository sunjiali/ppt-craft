#!/usr/bin/env python3
"""示例：用 deck_lib 生成《服务器硬件课》介绍 deck（7 页），产物写入 examples/。"""
import os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from deck_lib import *

TOTAL = 7
prs = new_deck()

# 1 封面
cover(prs, "服务器硬件课", "从一颗螺丝，到一台能扛住双十一的服务器",
      "数据中心运维工程师 · 系统课第一讲")

# 2 目录
toc(prs, [
    ("为什么先学硬件", "不懂硬件的运维，排障永远慢半拍"),
    ("服务器的三大件", "CPU、内存、存储各自决定什么"),
    ("存储速度差了 35 倍", "选错盘，数据库先跪"),
    ("可用性 99.9% 是什么概念", "把百分比翻译成停机时间"),
], 2, TOTAL)

# 3 左文右图（右侧用形状画一台 2U 服务器示意）
def server_diagram(s, x, y, w, h):
    rect(s, x, y, w, 3.1, fill="card", line="line")
    for i, label in enumerate(["电源模块", "双路 CPU + 风扇墙", "内存插槽 ×16", "NVMe 硬盘仓 ×8"]):
        yy = y + 0.25 + i * 0.68
        rect(s, x + 0.25, yy, w - 0.5, 0.52, fill="bg", line="line")
        add_text(s, x + 0.45, yy + 0.11, w - 0.9, 0.35,
                 [(label, dict(size=FS_CAPTION, color="primary"))])
    add_text(s, x, y + 3.3, w, 0.4,
             [("2U 机架式服务器 · 前视图示意", dict(size=FS_CAPTION, color="gray"))])

bullets(prs, "不懂硬件，排障永远慢半拍", [
    ("故障先分层", "宕机时先判断是电源、主板还是系统层，硬件直觉决定排查顺序。"),
    ("选型不被忽悠", "看懂规格书的人，才知道钱该花在内存带宽还是 CPU 主频上。"),
    ("和厂商对话对等", "报修时说得出部件型号与日志证据，SLA 响应快一档。"),
], 3, TOTAL, kicker="WHY · 为什么先学硬件", side=server_diagram)

# 4 三卡
cards3(prs, "三大件，各管一段瓶颈", [
    ("CPU", "算", "决定单机算力上限。看核心数、主频与指令集，推理场景更看内存带宽喂不喂得饱。"),
    ("内存", "存", "决定能同时装下多少热数据。容量之外，通道数与频率直接决定带宽。"),
    ("存储", "取", "决定数据进出速度。NVMe 与 SATA 的差距，是数据库性能的第一变量。"),
], 4, TOTAL, kicker="CORE · 服务器的三大件")

# 5 原生图表页
chart_page(prs, "存储介质速度差出一个数量级",
           ["机械硬盘", "SATA SSD", "NVMe Gen3", "NVMe Gen4"],
           [("顺序读取 MB/s", [200, 550, 3500, 7000], "secondary")],
           ["机械盘到 Gen4 NVMe 是 35 倍差距，数据库选盘先看这一页。",
            "注意纵轴是线性刻度：差距是真的，不是图做出来的。"],
           5, TOTAL, kicker="DATA · 存储性能",
           source="数据为各介质公开规格典型值，厂商自报，未独立核实", unit="MB/s")

# 6 大数字
big_number(prs, "99.9% 可用性，翻译成时间", "8.76", "小时 / 年",
           "三个 9 意味着一年最多停机 8.76 小时。再往上每多一个 9，成本翻倍——可用性是买来的，先算账再承诺。",
           6, TOTAL, kicker="SLA · 可用性")

# 7 结尾
closing(prs, "先摸清机器，再谈运维", "下一讲：拆开一台 2U 服务器，逐个部件讲",
        "服务器硬件课 · 第一讲完")

out = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "examples",
                   "server-hardware-intro.pptx")
prs.save(out)
print("saved:", os.path.normpath(out))
