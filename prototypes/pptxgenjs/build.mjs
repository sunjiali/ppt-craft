#!/usr/bin/env node
/**
 * PptxGenJS 路线原型（BACKLOG v1.18.0）：与 examples/server-hardware-intro.pptx
 * 同一份 7 页大纲、同默认色板/字阶，用 PptxGenJS 生成原生可编辑 PPTX。
 * 原型只做路线验证，不进主线组件库；结论写回 references/routes.md。
 *
 * 运行：npm install && npm run build   →  server-hardware-intro-pptxgenjs.pptx
 */
import pptxgen from "pptxgenjs";
import { fileURLToPath } from "node:url";
import path from "node:path";

const OUT = path.join(path.dirname(fileURLToPath(import.meta.url)),
  "server-hardware-intro-pptxgenjs.pptx");

// 与 deck_lib default 主题同值（显式 RGB，不用主题色）
const C = {
  bg: "FAFAF7", ink: "1A1A1A", primary: "1B2A4A", secondary: "2E7D6B",
  accent: "E8833A", gray: "6B7280", line: "D8D8D2", card: "FFFFFF",
};
const FONT = "Noto Sans CJK SC"; // 与 deck_lib FONT_ZH 同值
const W = 13.333, H = 7.5, M = 0.67, TOTAL = 7;

const pptx = new pptxgen();
pptx.defineLayout({ name: "ppt-craft-16x9", width: W, height: H });
pptx.layout = "ppt-craft-16x9";
pptx.title = "服务器硬件课";
pptx.author = "ppt-craft prototype";

const txt = (slide, text, o) =>
  slide.addText(text, { fontFace: FONT, color: C.ink, margin: 0, ...o });
const rect = (slide, x, y, w, h, fill, lineColor) =>
  slide.addShape(pptx.shapes.RECTANGLE, {
    x, y, w, h, fill: { color: fill },
    line: lineColor ? { color: lineColor, width: 1 } : { type: "none" },
  });

function contentSlide(kicker, title, pageNo) {
  const s = pptx.addSlide();
  s.background = { color: C.bg };
  txt(s, kicker, { x: M, y: 0.45, w: 8, h: 0.35, fontSize: 14, color: C.secondary, bold: true });
  txt(s, title, { x: M, y: 0.82, w: 12, h: 0.75, fontSize: 32, color: C.primary, bold: true });
  rect(s, M, 1.62, 0.85, 0.06, C.accent);
  txt(s, `${pageNo} / ${TOTAL}`, { x: 11.66, y: 7.08, w: 1, h: 0.3, fontSize: 12, color: C.gray, align: "right" });
  return s;
}

// 1 封面（深色页）
{
  const s = pptx.addSlide();
  s.background = { color: C.primary };
  rect(s, M, 2.05, 0.85, 0.07, C.accent);
  txt(s, "服务器硬件课", { x: M, y: 2.3, w: 11, h: 1.1, fontSize: 54, color: C.bg, bold: true });
  txt(s, "从一颗螺丝，到一台能扛住双十一的服务器",
    { x: M, y: 3.55, w: 11, h: 0.55, fontSize: 20, color: C.line });
  txt(s, "数据中心运维工程师 · 系统课第一讲",
    { x: M, y: 6.55, w: 11, h: 0.4, fontSize: 14, color: C.line });
  s.addNotes("开场先自我介绍：一线数据中心运维，这门课讲的就是我每天打交道的机器。\n" +
    "时长提示：封面停留不超过 30 秒。先抛问题——服务器宕机时你的第一反应是什么？听众答完再翻页。");
}

// 2 目录
{
  const s = contentSlide("CONTENTS · 本讲路线", "这一讲讲什么", 2);
  const items = [
    ["为什么先学硬件", "不懂硬件的运维，排障永远慢半拍"],
    ["服务器的三大件", "CPU、内存、存储各自决定什么"],
    ["存储速度差了 35 倍", "选错盘，数据库先跪"],
    ["可用性 99.9% 是什么概念", "把百分比翻译成停机时间"],
  ];
  items.forEach(([t, d], i) => {
    const y = 2.05 + i * 1.18;
    txt(s, `0${i + 1}`, { x: M, y, w: 0.9, h: 0.6, fontSize: 32, color: C.secondary, bold: true });
    txt(s, t, { x: 1.85, y: y + 0.02, w: 10.5, h: 0.45, fontSize: 20, color: C.primary, bold: true });
    txt(s, d, { x: 1.85, y: y + 0.5, w: 10.5, h: 0.4, fontSize: 14, color: C.gray });
  });
  s.addNotes("本讲路线：先讲为什么，再讲三大件，最后落到两个数字——存储 35 倍差距和 99.9% 可用性。\n" +
    "时长提示：全讲约 25 分钟；目录页只报菜名，不展开任何一节。");
}

// 3 要点 + 右侧服务器示意（形状拼画，与 python 版同构）
{
  const s = contentSlide("WHY · 为什么先学硬件", "不懂硬件，排障永远慢半拍", 3);
  const points = [
    ["故障先分层", "宕机时先判断是电源、主板还是系统层，硬件直觉决定排查顺序。"],
    ["选型不被忽悠", "看懂规格书的人，才知道钱该花在内存带宽还是 CPU 主频上。"],
    ["和厂商对话对等", "报修时说得出部件型号与日志证据，SLA 响应快一档。"],
  ];
  points.forEach(([t, d], i) => {
    const y = 2.05 + i * 1.55;
    rect(s, M, y + 0.12, 0.16, 0.16, C.secondary);
    txt(s, t, { x: 1.05, y, w: 6.2, h: 0.45, fontSize: 20, color: C.primary, bold: true });
    txt(s, d, { x: 1.05, y: y + 0.52, w: 6.2, h: 0.85, fontSize: 14, color: C.ink });
  });
  const dx = 7.9, dy = 2.05, dw = 4.76;
  rect(s, dx, dy, dw, 3.1, C.card, C.line);
  ["电源模块", "双路 CPU + 风扇墙", "内存插槽 ×16", "NVMe 硬盘仓 ×8"].forEach((label, i) => {
    const yy = dy + 0.25 + i * 0.68;
    rect(s, dx + 0.25, yy, dw - 0.5, 0.52, C.bg, C.line);
    txt(s, label, { x: dx + 0.45, y: yy + 0.11, w: dw - 0.9, h: 0.35, fontSize: 14, color: C.primary });
  });
  txt(s, "2U 机架式服务器 · 前视图示意",
    { x: dx, y: dy + 3.3, w: dw, h: 0.4, fontSize: 14, color: C.gray });
  s.addNotes("这一页讲排查直觉的来源。举例：上次机房一台机器宕机，新人先翻系统日志，老手先看电源指示灯——顺序差出十分钟。\n" +
    "右侧是 2U 机器前视图示意，下一讲拆机时会逐个部件对上。时长提示：约 3 分钟。");
}

// 4 三卡
{
  const s = contentSlide("CORE · 服务器的三大件", "三大件，各管一段瓶颈", 4);
  const cards = [
    ["CPU", "算", "决定单机算力上限。看核心数、主频与指令集，推理场景更看内存带宽喂不喂得饱。"],
    ["内存", "存", "决定能同时装下多少热数据。容量之外，通道数与频率直接决定带宽。"],
    ["存储", "取", "决定数据进出速度。NVMe 与 SATA 的差距，是数据库性能的第一变量。"],
  ];
  cards.forEach(([t, glyph, d], i) => {
    const x = M + i * 4.13, w = 3.87;
    rect(s, x, 2.1, w, 4.3, C.card, C.line);
    rect(s, x, 2.1, w, 0.09, [C.primary, C.secondary, C.accent][i]);
    txt(s, glyph, { x: x + 0.35, y: 2.5, w: 1.2, h: 0.9, fontSize: 40, color: C.primary, bold: true });
    txt(s, t, { x: x + 0.35, y: 3.55, w: w - 0.7, h: 0.5, fontSize: 20, color: C.primary, bold: true });
    txt(s, d, { x: x + 0.35, y: 4.2, w: w - 0.7, h: 1.9, fontSize: 14, color: C.ink });
  });
  s.addNotes("三大件不要平均用力：CPU 管算、内存管存、存储管取。\n" +
    "讲法：每张卡只问一个问题——这块短板会让什么业务先出问题？细节留到后面各讲一节，这里不展开。");
}

// 5 原生图表页
{
  const s = contentSlide("DATA · 存储性能", "存储介质速度差出一个数量级", 5);
  s.addChart(pptx.charts.BAR, [{
    name: "顺序读取 MB/s",
    labels: ["机械硬盘", "SATA SSD", "NVMe Gen3", "NVMe Gen4"],
    values: [200, 550, 3500, 7000],
  }], {
    x: M, y: 1.95, w: 8.1, h: 4.55,
    barDir: "col", chartColors: [C.secondary],
    showLegend: false, showTitle: false, showValue: true,
    dataLabelColor: C.ink, dataLabelFontFace: FONT, dataLabelFontSize: 12,
    catAxisLabelColor: C.ink, catAxisLabelFontFace: FONT, catAxisLabelFontSize: 14,
    valAxisLabelColor: C.ink, valAxisLabelFontFace: FONT, valAxisLabelFontSize: 12,
    showValAxisTitle: true,
    valAxisTitle: "MB/s", valAxisTitleColor: C.ink,
    valAxisTitleFontFace: FONT, valAxisTitleFontSize: 14,
    valGridLine: { color: C.line, size: 0.75 },
    catAxisLineColor: C.gray, valAxisLineColor: C.gray,
  });
  txt(s, "机械盘到 Gen4 NVMe 是 35 倍差距，数据库选盘先看这一页。",
    { x: 9.15, y: 2.2, w: 3.5, h: 1.3, fontSize: 14, color: C.ink });
  txt(s, "注意纵轴是线性刻度：差距是真的，不是图做出来的。",
    { x: 9.15, y: 3.7, w: 3.5, h: 1.1, fontSize: 14, color: C.ink });
  txt(s, "数据为各介质公开规格典型值，厂商自报，未独立核实",
    { x: M, y: 7.08, w: 9, h: 0.3, fontSize: 12, color: C.gray });
  s.addNotes("数据出处：顺序读取速度为各介质公开规格典型值（机械盘约 200MB/s、NVMe Gen4 约 7000MB/s），厂商自报，未独立核实，页脚已标注。\n" +
    "强调纵轴是线性刻度，35 倍是真差距。现场可追问：数据库日志盘该选哪一档？");
}

// 6 大数字
{
  const s = contentSlide("SLA · 可用性", "99.9% 可用性，翻译成时间", 6);
  txt(s, "8.76", { x: M, y: 2.15, w: 6.2, h: 1.9, fontSize: 110, color: C.primary, bold: true });
  txt(s, "小时 / 年", { x: 6.55, y: 3.35, w: 3, h: 0.7, fontSize: 32, color: C.secondary, bold: true });
  txt(s, "三个 9 意味着一年最多停机 8.76 小时。再往上每多一个 9，成本翻倍——可用性是买来的，先算账再承诺。",
    { x: M, y: 4.6, w: 11.5, h: 1.0, fontSize: 20, color: C.ink });
  s.addNotes("99.9% 等于一年 8.76 小时——先让听众猜数再揭晓，效果明显更好。\n" +
    "落点：可用性每多一个 9 成本翻倍，承诺 SLA 之前先算账。这是运维和业务谈判的基本功。");
}

// 7 结尾（深色页）
{
  const s = pptx.addSlide();
  s.background = { color: C.primary };
  rect(s, M, 2.35, 0.85, 0.07, C.accent);
  txt(s, "先摸清机器，再谈运维",
    { x: M, y: 2.6, w: 11.5, h: 0.95, fontSize: 40, color: C.bg, bold: true });
  txt(s, "下一讲：拆开一台 2U 服务器，逐个部件讲",
    { x: M, y: 3.75, w: 11.5, h: 0.5, fontSize: 20, color: C.line });
  txt(s, "服务器硬件课 · 第一讲完",
    { x: M, y: 6.55, w: 11, h: 0.4, fontSize: 14, color: C.line });
  s.addNotes("收尾回扣开场的问题：宕机先分层，就是这门课的第一课。\n" +
    "预告下一讲拆机实操，提醒带笔记本。最后留 2 分钟答疑，不要拖堂。");
}

await pptx.writeFile({ fileName: OUT });
console.log("saved:", OUT);
