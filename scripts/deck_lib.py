#!/usr/bin/env python3
"""ppt-craft 组件库：16:9 网格 + 四档字阶 + 三色配色 + 东亚字体安全文本 + 原生图表。

所有版式组件只从网格常量推导坐标，避免形状越界；所有颜色只引用 PALETTE，
避免主题色漂移；所有文字只走 set_font，同时写 a:latin 与 a:ea。
"""
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.dml import MSO_FILL
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn, nsdecls
from pptx.opc.constants import CONTENT_TYPE as _CT, RELATIONSHIP_TYPE as _RT
from pptx.parts.slide import SlideLayoutPart
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import (XL_CHART_TYPE, XL_LEGEND_POSITION,
                             XL_LABEL_POSITION, XL_MARKER_STYLE)
import copy
import math
import uuid
from xml.sax.saxutils import quoteattr

# ---------- 画布与网格（英寸） ----------
SLIDE_W, SLIDE_H = 13.333, 7.5
MARGIN = 0.67                      # 四边页边距（约 5% 宽）
CONTENT_W = SLIDE_W - 2 * MARGIN   # 12.0
TITLE_TOP, TITLE_H = 0.45, 0.85
BODY_TOP = 1.55
FOOTER_Y = 7.08

# ---------- 字阶（pt） ----------
FS_DISPLAY, FS_TITLE, FS_BODY, FS_CAPTION, FS_FOOT = 54, 32, 20, 14, 12

# ---------- 配色与主题（60/30/10，显式 RGB，不用 PPT 主题色） ----------
# 每个 palette 带三个「深色页」角色键：deep（封面/过渡/结尾/表头底色）、
# on_deep（deep 上的主文字）、on_deep_dim（deep 上的弱文字）。默认主题里三者
# 分别等于 primary/bg/line，所以组件改用角色键后默认输出与旧版逐色一致；
# 暗色主题靠这组角色键保证深色页可读（bg 本身是深色，不能再拿来当浅字）。
# accent_text（v1.29.0）是 accent 的文字版：浅色主题的 accent 橙压浅底
# 只有 2.5–2.8:1，过不了 WCAG 大字 3:1 线，而同一个橙还要压 deep 底
# （章节号）——墨蓝主题里单色无解（对 card ≥3 须 L≤0.270、对 deep ≥3
# 须 L≥0.306），故拆角色：accent 管填充与 deep 上的大字，accent_text
# （同色相加深）管浅底上的文字与对比页右栏头。暗色主题 accent 本身
# 对深底 7.8:1，accent_text 与 accent 同值。实测表见 design-spec 对比度节。
def _pal(bg, ink, primary, secondary, accent, gray, line, card,
         deep, on_deep, on_deep_dim, accent_text):
    return {
        "bg": RGBColor(*bg), "ink": RGBColor(*ink), "primary": RGBColor(*primary),
        "secondary": RGBColor(*secondary), "accent": RGBColor(*accent),
        "gray": RGBColor(*gray), "line": RGBColor(*line), "card": RGBColor(*card),
        "deep": RGBColor(*deep), "on_deep": RGBColor(*on_deep),
        "on_deep_dim": RGBColor(*on_deep_dim),
        "accent_text": RGBColor(*accent_text),
    }


THEMES = {
    # 默认：与 v1.4.0 及之前逐色一致
    "default": {
        "palette": _pal((0xFA, 0xFA, 0xF7), (0x1A, 0x1A, 0x1A), (0x1B, 0x2A, 0x4A),
                        (0x2E, 0x7D, 0x6B), (0xE8, 0x83, 0x3A), (0x6B, 0x72, 0x80),
                        (0xD8, 0xD8, 0xD2), (0xFF, 0xFF, 0xFF),
                        (0x1B, 0x2A, 0x4A), (0xFA, 0xFA, 0xF7), (0xD8, 0xD8, 0xD2),
                        (0xCE, 0x62, 0x1F)),
        "font_zh": "Noto Sans CJK SC",   # 本机可渲染
        "font_en": "Calibri",
    },
    # 墨蓝 Windows：微软雅黑 + 深蓝主色，给 Windows / PowerPoint 交付用
    "inkblue-windows": {
        "palette": _pal((0xFF, 0xFF, 0xFF), (0x1F, 0x23, 0x28), (0x0F, 0x4C, 0x81),
                        (0x2E, 0x75, 0xB6), (0xED, 0x7D, 0x31), (0x59, 0x59, 0x59),
                        (0xD0, 0xD7, 0xE3), (0xF2, 0xF5, 0xF9),
                        (0x0F, 0x4C, 0x81), (0xFF, 0xFF, 0xFF), (0xD0, 0xD7, 0xE3),
                        (0xCE, 0x62, 0x1F)),
        "font_zh": "微软雅黑",
        "font_en": "Calibri",
    },
    # 暗色：深底浅字，主色提亮保证在深底上可读
    "dark": {
        "palette": _pal((0x15, 0x17, 0x1C), (0xED, 0xEE, 0xF0), (0x8F, 0xB4, 0xDE),
                        (0x4C, 0xC2, 0xA8), (0xF0, 0x95, 0x4A), (0x9A, 0xA3, 0xAD),
                        (0x33, 0x38, 0x3F), (0x1E, 0x22, 0x2A),
                        (0x0C, 0x0E, 0x11), (0xED, 0xEE, 0xF0), (0x8A, 0x91, 0x9C),
                        (0xF0, 0x95, 0x4A)),
        "font_zh": "Noto Sans CJK SC",
        "font_en": "Calibri",
    },
}

# 当前主题状态（进程级）：new_deck(theme=...) 切换，组件在调用时读取。
PALETTE = THEMES["default"]["palette"]
FONT_ZH = THEMES["default"]["font_zh"]
FONT_EN = THEMES["default"]["font_en"]
THEME_NAME = "default"


def new_deck(theme="default"):
    """新建 deck 并应用主题。theme 为 THEMES 预设名，或含 palette/font_zh/
    font_en 的 dict（可带 name）。主题是进程级状态：切主题后把整个 deck 建完
    再切下一个。无参调用 = default 主题，与历史行为完全一致。
    主题名写入 core properties 的 keywords（ppt-craft-theme:<名>），
    check_pptx.py 据此选对应色板做配色校验，不会误报合法主题色。"""
    global PALETTE, FONT_ZH, FONT_EN, THEME_NAME
    if isinstance(theme, str):
        if theme not in THEMES:
            raise ValueError(f"未知主题 {theme!r}，可选：{sorted(THEMES)}")
        t, THEME_NAME = THEMES[theme], theme
    else:
        t, THEME_NAME = theme, theme.get("name", "custom")
    # 自定义主题的 palette 可缺 accent_text（v1.29.0 前的 11 键写法）：
    # 回退为 accent 本色，不改调用方传入的 dict。缺失时浅底 accent
    # 文字对比度由调用方自负，check_pptx 会照常 WARN。
    palette = t["palette"]
    if "accent_text" not in palette:
        palette = {**palette, "accent_text": palette["accent"]}
    PALETTE, FONT_ZH, FONT_EN = palette, t["font_zh"], t["font_en"]
    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W)   # 必须手动设：默认是 4:3
    prs.slide_height = Inches(SLIDE_H)
    prs.core_properties.keywords = f"ppt-craft-theme:{THEME_NAME}"
    # 背景母版化（v1.16.0）：主题 bg 写进 slide master，内容页继承、
    # 不再每页画整页背景矩形；深色页用单页 p:bg 覆盖（见 bg_fill）。
    master_bg = prs.slide_masters[0].background.fill
    master_bg.solid()
    master_bg.fore_color.rgb = PALETTE["bg"]
    # 链接色收进色板（v1.25.0）：模板主题 hlink=0000FF/folHlink=800080
    # 是 Office 默认蓝/紫，渲染器（实测 LibreOffice）会拿它覆盖链接
    # run 的显式颜色——目录跳转条目直接变蓝。hlink=primary、
    # folHlink=secondary 后链接与版式同色系；只动 theme part，
    # slide XML 不受影响。见 pitfalls §16。
    for part in prs.part.package.iter_parts():
        if part.content_type.endswith("theme+xml"):
            # theme part 在 python-pptx 里是通用 Part（无 _element），
            # 只能 blob 层解析改写再塞回 _blob。
            from lxml import etree
            root = etree.fromstring(part.blob)
            clr_scheme = root.find(qn("a:themeElements")).find(
                qn("a:clrScheme"))
            for tag, key in (("a:hlink", "primary"),
                             ("a:folHlink", "secondary")):
                srgb = clr_scheme.find(qn(tag)).find(qn("a:srgbClr"))
                if srgb is not None:
                    srgb.set("val", str(PALETTE[key]))
            part._blob = etree.tostring(
                root, xml_declaration=True, encoding="UTF-8",
                standalone=True)
    return prs


def _master_bg_rgb(master):
    fill = master.background.fill
    if fill.type == MSO_FILL.SOLID:
        return fill.fore_color.rgb
    return None


def _inherit_master_bg(slide):
    """母版背景已是当前主题 bg 时，删掉单页 p:bg 改为继承母版。
    python-pptx 的 follow_master_background 只有 getter（1.0.2 实测无
    setter），只能 XML 层删 p:bg。母版没设好（外部 Presentation()）
    时不动单页，bg_fill 会显式写单页背景兜底。"""
    if _master_bg_rgb(slide.slide_layout.slide_master) != PALETTE["bg"]:
        return
    cSld = slide._element.find(qn("p:cSld"))
    bg = cSld.find(qn("p:bg"))
    if bg is not None:
        cSld.remove(bg)


def blank(prs):
    """无页脚的空白页（封面/深色页/自定义页）：用模板 Blank 版式。"""
    s = prs.slides.add_slide(prs.slide_layouts[6])
    _inherit_master_bg(s)
    return s


# ---------- 页脚母版化（v1.16.0） ----------
# 标准页脚（右下「当前页 / 总页数」）不再每页画文本框，而是装进一个
# 克隆自 Blank 的专用版式 ppt-craft-content：页码是 a:fld slidenum 域
# （渲染器按实际页序求值），「/ 总页数」是版式里的静态文本，由
# footer() 按 total 刷新——全 deck 只改一处。封面/结尾等无页脚页继续
# 用 Blank 版式（实测 LibreOffice 忽略 cSld 的 showMasterSp，靠版式
# 区分才是两渲染器都成立的做法）。页脚来源注（note）逐页不同，
# 仍是单页文本框，但只在非空时才画。
CONTENT_LAYOUT_NAME = "ppt-craft-content"
_PAGENO_SHAPE_NAME = "ppt-craft-pageno"


def _pageno_sp_xml(shape_id, total_text):
    """版式层页码文本框的 <p:sp>：几何/字号/颜色与旧版单页页脚逐项一致。"""
    rpr = (f'<a:rPr sz="{FS_FOOT * 100}" b="0">'
           f'<a:solidFill><a:srgbClr val="{PALETTE["gray"]}"/></a:solidFill>'
           f'<a:latin typeface={quoteattr(FONT_ZH)}/>'
           f'<a:ea typeface={quoteattr(FONT_ZH)}/>'
           f'<a:cs typeface={quoteattr(FONT_ZH)}/></a:rPr>')
    return parse_xml(
        f'<p:sp {nsdecls("a", "p", "r")}>'
        f'<p:nvSpPr><p:cNvPr id="{shape_id}" name="{_PAGENO_SHAPE_NAME}"/>'
        f'<p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
        f'<p:spPr><a:xfrm>'
        f'<a:off x="{Inches(SLIDE_W - MARGIN - 1.0)}" y="{Inches(FOOTER_Y)}"/>'
        f'<a:ext cx="{Inches(1.0)}" cy="{Inches(0.3)}"/></a:xfrm>'
        f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
        f'<p:txBody><a:bodyPr wrap="square" anchor="t" '
        f'lIns="0" rIns="0" tIns="0" bIns="0"><a:spAutoFit/></a:bodyPr>'
        f'<a:lstStyle/><a:p><a:pPr algn="r">'
        f'<a:lnSpc><a:spcPct val="115000"/></a:lnSpc>'
        f'<a:spcAft><a:spcPts val="600"/></a:spcAft></a:pPr>'
        f'<a:fld id="{{{uuid.uuid4()}}}" type="slidenum">{rpr}'
        f'<a:t>‹#›</a:t></a:fld>'
        f'<a:r>{rpr}<a:t>{total_text}</a:t></a:r>'
        f'</a:p></p:txBody></p:sp>')


def _find_pageno_sp(layout):
    for sp in layout.shapes._spTree.findall(qn("p:sp")):
        cNvPr = sp.find(qn("p:nvSpPr")).find(qn("p:cNvPr"))
        if cNvPr.get("name") == _PAGENO_SHAPE_NAME:
            return sp
    return None


def _ensure_content_layout(master, package, total=None):
    """取（或首次克隆安装）带页脚的内容版式；total 给出时刷新总页数
    与页脚颜色/字体（主题切换后旧版式不留旧色）。"""
    for layout in master.slide_layouts:
        if layout.name == CONTENT_LAYOUT_NAME:
            sp = _find_pageno_sp(layout)
            if sp is not None and total is not None:
                fresh = _pageno_sp_xml(
                    int(sp.find(qn("p:nvSpPr")).find(qn("p:cNvPr")).get("id")),
                    f" / {total}")
                sp.getparent().replace(sp, fresh)
            return layout
    # python-pptx 对版式形状只有只读面（LayoutShapes 无 add_*），
    # 克隆 Blank 版式 part 是唯一能新增版式的路：新 part + 双向 rel
    # + 母版 sldLayoutIdLst 注册，缺一渲染器就找不到版式。
    blank_layout = master.slide_layouts[6]
    part = SlideLayoutPart(
        package.next_partname("/ppt/slideLayouts/slideLayout%d.xml"),
        _CT.PML_SLIDE_LAYOUT, package, copy.deepcopy(blank_layout._element))
    layout = part.slide_layout
    layout._element.cSld.set("name", CONTENT_LAYOUT_NAME)
    rId = master.part.relate_to(part, _RT.SLIDE_LAYOUT)
    part.relate_to(master.part, _RT.SLIDE_MASTER)
    lst = master._element.sldLayoutIdLst
    next_id = max(int(el.get("id")) for el in lst) + 1
    el = lst.makeelement(qn("p:sldLayoutId"), {"id": str(next_id)})
    el.set(qn("r:id"), rId)
    lst.append(el)
    ids = [int(c.get("id")) for c in
           layout.shapes._spTree.iter(qn("p:cNvPr"))]
    layout.shapes._spTree.append(
        _pageno_sp_xml(max(ids, default=1) + 1,
                       f" / {total}" if total is not None else " / –"))
    return layout


def _content_slide(prs):
    """带标准页脚的内容页：用 ppt-craft-content 版式建页。"""
    layout = _ensure_content_layout(prs.slide_masters[0], prs.part.package)
    s = prs.slides.add_slide(layout)
    _inherit_master_bg(s)
    return s


def set_font(run, size=FS_BODY, bold=False, color="ink", name=None):
    """同时写 a:latin / a:ea / a:cs —— 只写 font.name 时中文不生效。
    name=None 时用当前主题的中文字体（不能写 name=FONT_ZH 默认参：
    默认参在定义时绑定，切主题后不会跟随）。"""
    if name is None:
        name = FONT_ZH
    f = run.font
    f.size = Pt(size)
    f.bold = bold
    f.color.rgb = PALETTE[color] if isinstance(color, str) else color
    f.name = name
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:latin", "a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = rPr.makeelement(qn(tag), {})
            rPr.append(el)
        el.set("typeface", name)


def add_text(slide, x, y, w, h, runs, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
             line_spacing=1.15, space_after=Pt(6)):
    """runs: [(text, dict(set_font kwargs)), ...] 每项一段；或段内多 run 用 list 嵌套。"""
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    for i, para in enumerate(runs):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        p.space_after = space_after
        items = para if isinstance(para, list) else [para]
        for text, kw in items:
            r = p.add_run()
            r.text = text
            set_font(r, **kw)
    return box


def rect(slide, x, y, w, h, fill="primary", line=None):
    sp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill is None:
        sp.fill.background()
    else:
        sp.fill.solid()
        sp.fill.fore_color.rgb = PALETTE[fill] if isinstance(fill, str) else fill
    if line is None:
        sp.line.fill.background()
    else:
        sp.line.color.rgb = PALETTE[line] if isinstance(line, str) else line
        sp.line.width = Pt(1)
    sp.shadow.inherit = False
    return sp


def bg_fill(slide, color="bg"):
    """设整页背景（不再画整页矩形）：与母版背景同色时删单页 p:bg
    改为继承母版（整 deck 改背景只改母版一处）；异色（深色页）写
    单页 p:bg 覆盖。母版没设过（外部 Presentation()）时同色也写
    单页 p:bg 兜底，观感与旧版一致。"""
    rgb = PALETTE[color] if isinstance(color, str) else color
    if _master_bg_rgb(slide.slide_layout.slide_master) == rgb:
        cSld = slide._element.find(qn("p:cSld"))
        bg = cSld.find(qn("p:bg"))
        if bg is not None:
            cSld.remove(bg)
        return
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = rgb


def footer(slide, page_no, total, note=""):
    """标准页脚：页码在版式层（slidenum 域按实际页序渲染，page_no
    参数保留兼容旧调用、不再决定显示值——传错也不再印错页码）；
    本函数只做两件事：确保本页在 ppt-craft-content 版式上并把版式
    里的总页数刷新为 total（全 deck 共用，最后一次调用为准），
    以及 note 非空时画左下来源注（逐页不同，仍是单页文本框）。"""
    master = slide.slide_layout.slide_master
    layout = _ensure_content_layout(master, slide.part.package, total=total)
    if slide.slide_layout.name != CONTENT_LAYOUT_NAME:
        for rel in list(slide.part.rels.values()):
            if rel.reltype == _RT.SLIDE_LAYOUT:
                slide.part.drop_rel(rel.rId)
        slide.part.relate_to(layout.part, _RT.SLIDE_LAYOUT)
    if note:
        add_text(slide, MARGIN, FOOTER_Y, 9.5, 0.3,
                 [(note, dict(size=FS_FOOT, color="gray"))])


def header(slide, title, kicker=None):
    """内容页统一页眉：强调条 + 结论句标题，位置全 deck 锁定。"""
    rect(slide, MARGIN, TITLE_TOP + 0.08, 0.09, 0.62, fill="accent")
    x = MARGIN + 0.28
    if kicker:
        add_text(slide, x, TITLE_TOP - 0.02, CONTENT_W - 0.3, 0.3,
                 [(kicker, dict(size=FS_CAPTION, color="secondary", bold=True))])
        add_text(slide, x, TITLE_TOP + 0.26, CONTENT_W - 0.3, 0.62,
                 [(title, dict(size=FS_TITLE, color="primary", bold=True))])
    else:
        add_text(slide, x, TITLE_TOP, CONTENT_W - 0.3, TITLE_H,
                 [(title, dict(size=FS_TITLE, color="primary", bold=True))])


# ---------- 图标形状库（v1.17.0） ----------
# 全部用 MSO autoshapes（+ check 的 freeform 多边形）拼画，只从 PALETTE
# 取色、不引外部图片——图标因此跟随主题、PowerPoint 里可改色可缩放，
# 也不会像图标字体那样在缺字体的机器上变方框。每个图标占 size×size
# 的正方形盒（左上角 x, y），内部细节（对勾/感叹号/表针等）用 cutout
# 色「镂空」：默认 bg，在卡片上（card 底）或深色页（deep 底）上调用时
# 传 cutout="card" / "deep" 与底面同色，镂空才干净。
ICON_NAMES = ("check", "warning", "arrow", "gear",
              "star", "clock", "info", "cross")
# 语义警示色：bullets/cards3 里 warning/cross 自动用 accent，
# 其余图标跟随版式标记色（secondary / 卡片顶条色）。
_ICON_ALERT = ("warning", "cross")


def _icon_shape(slide, mso, x, y, w, h, fill, name, adj=None):
    sp = slide.shapes.add_shape(mso, Inches(x), Inches(y), Inches(w), Inches(h))
    sp.name = name
    if adj is not None:
        for i, v in enumerate(adj):
            try:
                sp.adjustments[i] = v
            except Exception:
                pass    # 个别形状在某些渲染器下 adjustment 个数不同，不致命
    if fill is None:
        sp.fill.background()
    else:
        sp.fill.solid()
        sp.fill.fore_color.rgb = PALETTE[fill] if isinstance(fill, str) else fill
    sp.line.fill.background()
    sp.shadow.inherit = False
    return sp


def icon(slide, name, x, y, size=0.34, color="secondary", cutout="bg"):
    """在 (x, y) 处画一个 size 英寸见方的主题色图标，返回形状列表。

    name ∈ ICON_NAMES：check（圆+对勾）/ warning（三角+感叹号）/
    arrow（右箭头）/ gear（九齿齿轮）/ star（五角星）/ clock（表盘+
    表针）/ info（圆+i）/ cross（×）。color/cutout 为 PALETTE 键
    （或 RGBColor）。形状命名 ppt-craft-icon-<name>（复合图标的其余
    部件为 -part 后缀），便于校验与测试定位。"""
    if name not in ICON_NAMES:
        raise ValueError(f"未知图标 {name!r}，可选：{list(ICON_NAMES)}")
    assert 0.12 <= size <= 2.0, "图标 size 须在 0.12–2.0in（要点标记 0.3、卡片 0.42）"
    s, tag = size, f"ppt-craft-icon-{name}"
    part = tag + "-part"
    if name == "check":
        shapes = [_icon_shape(slide, MSO_SHAPE.OVAL, x, y, s, s, color, tag)]
        # MSO 没有对勾 autoshape：freeform 多边形画粗对勾（单位盒坐标）
        pts = [(0.22, 0.50), (0.42, 0.72), (0.80, 0.28),
               (0.69, 0.19), (0.42, 0.52), (0.31, 0.41)]
        fb = slide.shapes.build_freeform(
            Inches(x + pts[0][0] * s), Inches(y + pts[0][1] * s))
        fb.add_line_segments(
            [(Inches(x + px * s), Inches(y + py * s)) for px, py in pts[1:]],
            close=True)
        tick = fb.convert_to_shape()
        tick.name = part
        tick.fill.solid()
        tick.fill.fore_color.rgb = PALETTE[cutout] if isinstance(cutout, str) else cutout
        tick.line.fill.background()
        tick.shadow.inherit = False
        shapes.append(tick)
        return shapes
    if name == "warning":
        return [
            _icon_shape(slide, MSO_SHAPE.ISOSCELES_TRIANGLE, x, y, s, s, color, tag),
            _icon_shape(slide, MSO_SHAPE.RECTANGLE,
                        x + 0.455 * s, y + 0.40 * s, 0.09 * s, 0.30 * s, cutout, part),
            _icon_shape(slide, MSO_SHAPE.OVAL,
                        x + 0.455 * s, y + 0.78 * s, 0.09 * s, 0.09 * s, cutout, part),
        ]
    if name == "arrow":
        # adj：杆高比 / 箭头长比——默认杆太细，小尺寸下先糊掉
        return [_icon_shape(slide, MSO_SHAPE.RIGHT_ARROW, x, y + 0.14 * s,
                            s, 0.72 * s, color, tag, adj=(0.45, 0.55))]
    if name == "gear":
        return [
            _icon_shape(slide, MSO_SHAPE.GEAR_9, x, y, s, s, color, tag),
            _icon_shape(slide, MSO_SHAPE.OVAL,
                        x + 0.33 * s, y + 0.33 * s, 0.34 * s, 0.34 * s, cutout, part),
        ]
    if name == "star":
        # adj 是内半径比（默认 0.191 星芒太瘦、小尺寸糊；0.25 粗壮可辨，
        # ≥0.38 内半径撑满变五边形——v1.17.0 渲染实测）
        return [_icon_shape(slide, MSO_SHAPE.STAR_5_POINT, x, y, s, s,
                            color, tag, adj=(0.25,))]
    if name == "clock":
        return [
            _icon_shape(slide, MSO_SHAPE.DONUT, x, y, s, s, color, tag,
                        adj=(0.16,)),
            # 表针：分针指 12、时针指 3，中心圆点收口
            _icon_shape(slide, MSO_SHAPE.RECTANGLE,
                        x + 0.465 * s, y + 0.20 * s, 0.07 * s, 0.32 * s, color, part),
            _icon_shape(slide, MSO_SHAPE.RECTANGLE,
                        x + 0.50 * s, y + 0.465 * s, 0.26 * s, 0.07 * s, color, part),
            _icon_shape(slide, MSO_SHAPE.OVAL,
                        x + 0.44 * s, y + 0.44 * s, 0.12 * s, 0.12 * s, color, part),
        ]
    if name == "info":
        return [
            _icon_shape(slide, MSO_SHAPE.OVAL, x, y, s, s, color, tag),
            _icon_shape(slide, MSO_SHAPE.OVAL,
                        x + 0.45 * s, y + 0.20 * s, 0.10 * s, 0.10 * s, cutout, part),
            _icon_shape(slide, MSO_SHAPE.RECTANGLE,
                        x + 0.45 * s, y + 0.40 * s, 0.10 * s, 0.38 * s, cutout, part),
        ]
    # cross：MATH_MULTIPLY 就是盒内 ×（CROSS 旋转 45° 会溢出盒子）
    return [_icon_shape(slide, MSO_SHAPE.MATH_MULTIPLY,
                        x + 0.08 * s, y + 0.08 * s, 0.84 * s, 0.84 * s,
                        color, tag, adj=(0.28,))]


def _resolve_icons(icons, n):
    """bullets/cards3 的 icons 参数归一化：None → 全 None（旧小方块标记）；
    单个字符串 → 每条同图标；序列 → 须与条数等长。"""
    if icons is None:
        return [None] * n
    if isinstance(icons, str):
        icons = [icons] * n
    icons = list(icons)
    assert len(icons) == n, f"icons 条数 {len(icons)} 须与内容条数 {n} 一致"
    for name in icons:
        if name is not None and name not in ICON_NAMES:
            raise ValueError(f"未知图标 {name!r}，可选：{list(ICON_NAMES)}")
    return icons


# ---------- 版式组件 ----------

def cover(prs, title, subtitle, meta=""):
    s = blank(prs)
    bg_fill(s, "deep")
    rect(s, MARGIN, 2.02, 1.1, 0.1, fill="accent")
    add_text(s, MARGIN, 2.3, CONTENT_W, 1.6,
             [(title, dict(size=FS_DISPLAY, color="on_deep", bold=True))])
    add_text(s, MARGIN, 3.75, CONTENT_W, 0.6,
             [(subtitle, dict(size=24, color="on_deep"))])
    if meta:
        add_text(s, MARGIN, 6.6, CONTENT_W, 0.4,
                 [(meta, dict(size=FS_CAPTION, color="on_deep_dim"))])
    return s


def cover_hero(prs, title, subtitle, meta=""):
    """封面 hero 变体：66–72 pt 超大标题 + 更大留白（keynote / 2026 大字趋势）。

    与 cover 的区别只在字号与留白：标题按长度分档（≤12 字 72 pt、
    ≤18 字 66 pt、更长 60 pt），副题降为弱色 22 pt、位置下移，整页只剩
    「大标题 + 一句副题」。标题更长或需要信息量时用普通 cover，不要硬套 hero。
    """
    s = blank(prs)
    bg_fill(s, "deep")
    rect(s, MARGIN, 1.5, 1.1, 0.1, fill="accent")
    size = 72 if len(title) <= 12 else (66 if len(title) <= 18 else 60)
    add_text(s, MARGIN, 1.85, CONTENT_W, 2.4,
             [(title, dict(size=size, color="on_deep", bold=True))],
             line_spacing=1.1)
    add_text(s, MARGIN, 4.5, CONTENT_W, 0.55,
             [(subtitle, dict(size=22, color="on_deep_dim"))])
    if meta:
        add_text(s, MARGIN, 6.6, CONTENT_W, 0.4,
                 [(meta, dict(size=FS_CAPTION, color="on_deep_dim"))])
    return s


def _resolve_toc_targets(prs, items, targets):
    """把 toc 的 targets 解析成 slide 对象列表（None = 该条不挂链接）。

    元素三选一：本 deck 已有的 slide 对象、1 起的页序号（按调用时刻的
    页序解析成 slide 身份，之后 move_slide 挪页不影响跳转目标）、None。
    目标页必须已建好——链接是 slide part 之间的 rel，指向不存在的页
    无从建起；先建章节页、后建目录页再 move_slide 挪到封面后，
    是带链接目录的标准顺序（见 toc docstring）。非法元素/长度不符
    在建页前报错，不留半页。"""
    if targets is None:
        return [None] * len(items)
    if len(targets) != len(items):
        raise ValueError(
            f"toc targets 长度 {len(targets)} 与 items 长度 {len(items)} 不符")
    slides = list(prs.slides)
    by_part = {id(s.part): s for s in slides}
    out = []
    for t in targets:
        if t is None:
            out.append(None)
        elif isinstance(t, bool):
            raise ValueError("toc targets 元素不能是 bool（页序号须为 int）")
        elif isinstance(t, int):
            if not 1 <= t <= len(slides):
                raise ValueError(
                    f"toc targets 页序号 {t} 超出当前页数 {len(slides)}"
                    "（目标页须先建好，见 toc docstring）")
            out.append(slides[t - 1])
        elif id(getattr(t, "part", None)) in by_part:
            out.append(by_part[id(t.part)])
        else:
            raise ValueError(
                "toc targets 元素须是本 deck 已有的 slide 对象、"
                "1 起页序号或 None")
    return out


def _add_slide_jump(run, from_slide, target_slide):
    """给 run 挂内部跳转（v1.25.0）：a:hlinkClick action=
    "ppaction://hlinksldjump" + r:id 指向目标 slide part 的 rel。
    python-pptx 无内部跳转 API（run.hyperlink 只做外部 URL），
    只能 XML 层写。hlinkClick 在 CT_TextCharacterProperties 子元素
    序里排在 latin/ea/cs 之后——set_font 已写完三者，append 即落位；
    插到 latin 之前 PowerPoint 会判文件损坏。同一目标多次 relate_to
    复用同一 rId，多条目录指向同页不产生重复 rel。"""
    r_id = from_slide.part.relate_to(target_slide.part, _RT.SLIDE)
    r_pr = run._r.get_or_add_rPr()
    # u="none" 压下划线：不写时渲染器给链接 run 自动加下划线
    # （LibreOffice 实测），目录条目不需要网页式下划线当可点提示。
    r_pr.set("u", "none")
    r_pr.append(r_pr.makeelement(
        qn("a:hlinkClick"),
        {qn("r:id"): r_id, "action": "ppaction://hlinksldjump"}))


_LINK_SCHEMES = ("http", "https", "mailto")


def add_link(run, url):
    """给 run 挂外部超链接（v1.27.0），返回该 run。来源注/参考文献/
    产品链接场景：footer note 或正文 run 用 add_text 建好后取 run 传入。

    只接受 http/https/mailto：其余 scheme（javascript:/file:/本地路径
    等）、空串、含空白/控制字符、http(s) 无主机名一律 ValueError，
    且校验在写 XML 之前——报错时 run 与 rels 原样不动。外观同
    v1.25.0 刻意选择：u="none" 压下划线、不出现 Office 蓝——主题
    hlink/folHlink 已由 new_deck 收进色板；LibreOffice 实测拿主题
    hlink（primary）覆盖 run 显式色，灰色来源注里的链接会显
    primary 色、无下划线，恰成弱可点提示（PowerPoint 面未验，
    见 pitfalls §16）。run 已有
    链接（内部跳转或外链）时替换为新外链，不叠两条 hlinkClick。"""
    if not isinstance(url, str) or not url.strip():
        raise ValueError("add_link url 须是非空字符串")
    url = url.strip()
    if any(ord(c) <= 0x20 or ord(c) == 0x7F for c in url):
        raise ValueError(f"add_link url 含空白/控制字符: {url!r}")
    scheme, sep, rest = url.partition(":")
    scheme = scheme.lower()
    if not sep or scheme not in _LINK_SCHEMES:
        raise ValueError(
            f"add_link 只接受 http/https/mailto 链接: {url!r}")
    if scheme in ("http", "https"):
        host = rest[2:].split("/")[0].split("?")[0].split("#")[0] \
            if rest.startswith("//") else ""
        if not host:
            raise ValueError(f"add_link {scheme} 链接缺主机名: {url!r}")
    elif not rest:
        raise ValueError(f"add_link mailto 链接缺地址: {url!r}")
    r_pr = run._r.get_or_add_rPr()
    for old in r_pr.findall(qn("a:hlinkClick")):
        r_pr.remove(old)
    # python-pptx 外链 API：写 external rel（reltype hyperlink）+
    # rPr 下 a:hlinkClick r:id，落位在 latin/ea/cs 之后（实测）。
    run.hyperlink.address = url
    r_pr.set("u", "none")
    return run


def toc(prs, items, page_no, total, title="目录", targets=None):
    """目录页：items=[(条目标题, 说明)]。

    targets（v1.25.0，可选）：与 items 等长的列表，元素为目标 slide
    对象 / 1 起页序号 / None（该条不挂链接）；传了则条目标题 run 挂
    内部跳转，PowerPoint 放映/阅读与 PDF 里可点跳章节页。不传行为
    与旧版逐字节一致。目标页须已建好（链接是 part 间 rel）：带链接
    的标准顺序是先建封面与各章节页、再建 toc、最后 move_slide(prs,
    toc_slide, 1) 把目录挪到封面后——跳转按 slide 身份走，挪页不
    影响目标，页码域按新页序渲染。"""
    resolved = _resolve_toc_targets(prs, items, targets)
    s = _content_slide(prs)
    bg_fill(s)
    header(s, title)
    y = BODY_TOP + 0.25
    for i, ((t, d), target) in enumerate(zip(items, resolved), 1):
        add_text(s, MARGIN + 0.3, y, 0.9, 0.6,
                 [(f"{i:02d}", dict(size=28, color="accent_text", bold=True))])
        box = add_text(s, MARGIN + 1.3, y + 0.02, 7.5, 0.5,
                       [(t, dict(size=22, color="primary", bold=True))])
        if target is not None:
            _add_slide_jump(box.text_frame.paragraphs[0].runs[0], s, target)
        add_text(s, MARGIN + 1.3, y + 0.48, 9.5, 0.4,
                 [(d, dict(size=FS_CAPTION, color="gray"))])
        y += 1.18
    footer(s, page_no, total)
    return s


def move_slide(prs, slide, to_index):
    """把已建好的 slide 移到 to_index（0 起）位置，返回该 slide。

    主要给带链接的 toc 用：章节页先建、目录页后建，再挪到封面后
    （move_slide(prs, toc_slide, 1)）。只动 presentation.xml 的
    sldIdLst 顺序，slide part 与其 rels（含内部跳转）原样保留；
    版式页脚的 slidenum 域按新页序渲染。slide 不在本 deck 或
    to_index 越界时报错、不动顺序。"""
    sld_id_lst = prs.slides._sldIdLst
    ids = list(sld_id_lst)
    if not 0 <= to_index < len(ids):
        raise ValueError(
            f"move_slide to_index {to_index} 超出页数范围 0–{len(ids) - 1}")
    el = None
    for sld_id in ids:
        if prs.part.rels[sld_id.get(qn("r:id"))].target_part is slide.part:
            el = sld_id
            break
    if el is None:
        raise ValueError("move_slide 的 slide 不在本 deck 中")
    sld_id_lst.remove(el)
    sld_id_lst.insert(to_index, el)
    return slide


def bullets(prs, title, points, page_no, total, kicker=None, side=None,
            icons=None):
    """左文右图版式：points=[(小标题, 正文)]；side 为可选的右侧图示绘制回调。

    icons（v1.17.0）：None = 旧小方块标记（默认，输出不变）；单个图标名
    = 每条同图标；列表 = 与 points 等长逐条指定（元素可为 None 回退方块）。
    warning/cross 自动 accent 警示色，其余 secondary。"""
    icon_names = _resolve_icons(icons, len(points))
    s = _content_slide(prs)
    bg_fill(s)
    header(s, title, kicker)
    text_w = 6.9 if side else CONTENT_W
    y = BODY_TOP + 0.2
    for (head, body), icon_name in zip(points, icon_names):
        if icon_name is None:
            rect(s, MARGIN + 0.05, y + 0.13, 0.16, 0.16, fill="secondary")
        else:
            icon(s, icon_name, MARGIN, y + 0.04, size=0.32,
                 color="accent" if icon_name in _ICON_ALERT else "secondary")
        add_text(s, MARGIN + 0.42, y, text_w - 0.4, 0.45,
                 [(head, dict(size=FS_BODY, color="ink", bold=True))])
        add_text(s, MARGIN + 0.42, y + 0.48, text_w - 0.4, 0.85,
                 [(body, dict(size=FS_CAPTION + 2, color="gray"))], line_spacing=1.25)
        y += 1.52
    if side:
        side(s, MARGIN + 7.3, BODY_TOP + 0.15, 4.7, 4.9)
    footer(s, page_no, total)
    return s


def cards3(prs, title, cards, page_no, total, kicker=None, icons=None):
    """三卡版式：cards=[(卡标题, 大字/图示位, 说明)]。

    icons（v1.17.0）：None = 无图标（默认，输出不变）；单个图标名 =
    三卡同图标；列表 = 与 cards 等长逐卡指定。图标在卡片右上角，
    颜色跟随顶条（中卡 accent、两侧 secondary，warning/cross 恒 accent），
    镂空色传 card 与卡面同色；卡标题框相应收窄避让。"""
    icon_names = _resolve_icons(icons, len(cards))
    s = _content_slide(prs)
    bg_fill(s)
    header(s, title, kicker)
    cw, gap, y, h = 3.84, 0.24, BODY_TOP + 0.25, 4.55
    for i, ((t, big, desc), icon_name) in enumerate(zip(cards, icon_names)):
        x = MARGIN + i * (cw + gap)
        rect(s, x, y, cw, h, fill="card", line="line")
        rect(s, x, y, cw, 0.09, fill="accent" if i == 1 else "secondary")
        title_w = cw - 0.6 - (0.62 if icon_name else 0)
        add_text(s, x + 0.3, y + 0.35, title_w, 0.5,
                 [(t, dict(size=22, color="primary", bold=True))])
        if icon_name:
            icon(s, icon_name, x + cw - 0.72, y + 0.32, size=0.42,
                 color="accent" if (i == 1 or icon_name in _ICON_ALERT)
                 else "secondary",
                 cutout="card")
        add_text(s, x + 0.3, y + 1.15, cw - 0.6, 1.2,
                 [(big, dict(size=40, color="accent_text", bold=True))])
        add_text(s, x + 0.3, y + 2.6, cw - 0.6, 1.7,
                 [(desc, dict(size=FS_CAPTION + 2, color="gray"))], line_spacing=1.3)
    footer(s, page_no, total)
    return s


def _chart_font(font, size=12, color="ink"):
    """给图表内部文字（刻度/图例/数据标签）设主题色 + 主题字体。

    图表文字不走 set_font（那是文本框 run 的），是 defRPr 节点；与
    set_font 同理要同时写 a:latin / a:ea / a:cs，只写 font.name
    （= latin）时中文分类名不跟随主题字体。不显式设颜色时渲染器用
    默认黑字，暗色主题深底上直接不可读（v1.5.0 残余风险，v1.14.0 修）。
    """
    font.size = Pt(size)
    font.color.rgb = PALETTE[color]
    font.name = FONT_ZH
    rPr = font._rPr
    for tag in ("a:latin", "a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = rPr.makeelement(qn(tag), {})
            rPr.append(el)
        el.set("typeface", FONT_ZH)


_CHART_KINDS = {
    "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
    "bar": XL_CHART_TYPE.BAR_CLUSTERED,
    "line": XL_CHART_TYPE.LINE_MARKERS,
    "stacked_bar": XL_CHART_TYPE.BAR_STACKED,
}


def _rel_luminance(rgb):
    """WCAG 相对亮度（与 check_pptx 对比度检查同口径）。"""
    def lin(c):
        c = c / 255
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
    r, g, b = (lin(c) for c in rgb)
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def _segment_label_color(fill_key):
    """堆积条段内标签色（v1.31.0）：在 ink/on_deep/bg 三候选里按
    WCAG 对比度对该段填充取最高者，返回 PALETTE 键。

    段内标签压在系列填充上，固定 ink 在深色段上不可读（探针实测
    ink on primary 仅 1.22:1）。三候选覆盖三主题：浅色主题靠
    on_deep（浅字压深段）/ ink（深字压 accent 段），暗色主题系列
    填充偏亮、ink/on_deep 同为浅字，靠 bg（深字）兜底。常用四色
    primary/secondary/accent/gray 三主题实测最低 4.62:1（默认
    gray 段），均过普通字 4.5 线；冷门填充（如 accent_text 段
    3.90–4.47:1）取三候选最高，仍可能不过线，选色时留意。"""
    fill_l = _rel_luminance(PALETTE[fill_key])

    def ratio(key):
        cand_l = _rel_luminance(PALETTE[key])
        hi, lo = max(fill_l, cand_l), min(fill_l, cand_l)
        return (hi + 0.05) / (lo + 0.05)

    return max(("ink", "on_deep", "bg"), key=ratio)


def _validate_chart_value_options(value_format, axis_min, axis_max,
                                  axis_major):
    """chart_page 数值格式/值轴界守卫（v1.28.0）：建页前校验，报错不建页。"""
    if value_format is not None and (
            not isinstance(value_format, str) or not value_format.strip()):
        raise ValueError(
            f"value_format 须为非空 Excel 数字格式串，收到 {value_format!r}")
    for name, val in (("axis_min", axis_min), ("axis_max", axis_max),
                      ("axis_major", axis_major)):
        if val is not None and (isinstance(val, bool)
                                or not isinstance(val, (int, float))
                                or not math.isfinite(val)):
            raise ValueError(f"{name} 须为有限数值，收到 {val!r}")
    if axis_min is not None and axis_max is not None and axis_min >= axis_max:
        raise ValueError(
            f"axis_min 须小于 axis_max，收到 {axis_min!r} >= {axis_max!r}")
    if axis_major is not None and axis_major <= 0:
        raise ValueError(f"axis_major 须为正数，收到 {axis_major!r}")


def chart_page(prs, title, categories, series, notes, page_no, total,
               kicker=None, source="", unit="", kind="column", alt=None,
               value_format=None, axis_min=None, axis_max=None,
               axis_major=None):
    """原生图表 + 右侧注解。series=[(系列名, [数值], PALETTE键)]

    kind：column（默认，竖柱）/ bar（横条，类目名长时用）/ line
    （带标记点折线，时间序列趋势用）/ stacked_bar（横向堆积条，
    看构成用，design-spec 图表节推荐优先于饼图）；未知 kind 报错
    且不建页。stacked_bar 系列即段、≤4 段（规范上限进守卫，>4
    报错不建页，先合并小项为「其他」）；段序/图例序与传入一致
    （探针实测图例不倒置，pitfalls §6.8），数据标签段内居中
    （CENTER）、标签色逐段按对比度选（_segment_label_color）；
    段太窄时标签会溢出段宽压到相邻段，目检留意。value_format/
    axis_* 与其他 kind 同语义，axis_min>0 同样是截断轴会被
    check_pptx WARN（条长编码总量）。
    图表内部元素全部跟随当前主题（v1.14.0）：刻度标签/图例/轴标题/
    数据标签 = ink，轴线 = gray，主网格线 = line。浅色主题下与渲染器
    默认观感一致（深字 + 灰轴 + 浅网格），暗色主题下不再黑字压深底。

    bar 类目顺序（v1.21.0 实测，pitfalls §6.6）：渲染器默认把第一个
    类目画在最底部（与传入顺序上下颠倒）；category_axis.reverse_order
    把首类目拉回顶部，但数值轴标签随之跑到顶部，须再把 valAx 的
    c:crosses 设为 max 才回到图表下方。两处都改，顺序才与传入一致。
    line 数据标签只能 ABOVE（OUTSIDE_END 对折线非法），线宽 2.75pt、
    标记点圆点 7pt 填充系列色+bg 描边；多系列数值贴近时标签仍可能
    相撞，目检时留意（pitfalls §6.6）。
    alt：图表替代文本（v1.24.0），写 graphicFrame 的 cNvPr/@descr；
    说清图表传达的结论与关键数值，不复述标题。None 不写。
    value_format（v1.28.0）：Excel 数字格式串（如 "0%"、"#,##0"、
    '0.0,,"M"'），同时作用于数据标签与值轴刻度——只改一处会自相
    矛盾（标签 35%、刻度 0.35）；None = 渲染器默认格式，输出不变。
    axis_min/axis_max/axis_major（v1.28.0）：值轴下界/上界/主刻度
    单位，None = 自动。axis_min>=axis_max、axis_major<=0 报错不建页。
    柱/条形图 axis_min>0 是截断轴（条长不再与数值成比例），check_pptx
    会 WARN，须是自觉选择并在注解/备注里说明，口径见 design-spec。
    """
    if kind not in _CHART_KINDS:
        raise ValueError(
            f"kind 须为 column/bar/line/stacked_bar 之一，收到 {kind!r}")
    if kind == "stacked_bar" and len(series) > 4:
        raise ValueError(
            f"stacked_bar 段数须 ≤4（design-spec 图表节），收到 "
            f"{len(series)} 段；先把小项合并为「其他」")
    _validate_alt(alt)
    _validate_chart_value_options(value_format, axis_min, axis_max,
                                  axis_major)
    s = _content_slide(prs)
    bg_fill(s)
    header(s, title, kicker)
    cd = CategoryChartData()
    cd.categories = categories
    for name, vals, _c in series:
        cd.add_series(name, vals)
    gx, gy, gw, gh = MARGIN, BODY_TOP + 0.2, 7.6, 4.85
    gf = s.shapes.add_chart(_CHART_KINDS[kind],
                            Inches(gx), Inches(gy), Inches(gw), Inches(gh), cd)
    _set_alt(gf, alt)
    chart = gf.chart
    if kind in ("bar", "stacked_bar"):
        # stacked_bar 同 bar：默认首类目在底，倒序修正同 §6.6
        # （v1.31.0 探针实测，见 pitfalls §6.8）
        chart.category_axis.reverse_order = True
        crosses = chart.value_axis._element.find(qn("c:crosses"))
        if crosses is not None:
            crosses.set("val", "max")
    chart.has_title = False  # 否则会把系列名当图表标题，与页标题重复
    chart.has_legend = len(series) > 1
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
        _chart_font(chart.legend.font)
    _chart_font(chart.font)   # 兜底：任何未单独设的图表文字都跟随主题
    chart.value_axis.has_title = bool(unit)
    if unit:
        tf = chart.value_axis.axis_title.text_frame
        tf.text = unit
        for para in tf.paragraphs:
            for run in para.runs:
                set_font(run, size=12, color="ink")
    for axis in (chart.category_axis, chart.value_axis):
        _chart_font(axis.tick_labels.font)
        axis.format.line.color.rgb = PALETTE["gray"]
        axis.format.line.width = Pt(0.75)
    chart.value_axis.has_major_gridlines = True
    gridline = chart.value_axis.major_gridlines.format.line
    gridline.color.rgb = PALETTE["line"]
    gridline.width = Pt(0.75)
    # 数值格式与值轴界（v1.28.0）：全 None 时不碰任何节点，输出与
    # 旧版逐字节一致。bar 的值轴是横轴，同一 API 同样生效。
    if value_format is not None:
        chart.value_axis.tick_labels.number_format = value_format
        chart.value_axis.tick_labels.number_format_is_linked = False
    if axis_min is not None:
        chart.value_axis.minimum_scale = axis_min
    if axis_max is not None:
        chart.value_axis.maximum_scale = axis_max
    if axis_major is not None:
        chart.value_axis.major_unit = axis_major
    for idx, (_n, _v, ckey) in enumerate(series):
        ser = chart.series[idx]
        if kind == "line":
            # 折线系列色走线条+标记点填充，不走 ser.format.fill
            # （那是柱/条的面填充，折线设了也不画）
            ser.format.line.color.rgb = PALETTE[ckey]
            ser.format.line.width = Pt(2.75)
            ser.marker.style = XL_MARKER_STYLE.CIRCLE
            ser.marker.size = 7
            ser.marker.format.fill.solid()
            ser.marker.format.fill.fore_color.rgb = PALETTE[ckey]
            ser.marker.format.line.color.rgb = PALETTE["bg"]
            ser.marker.format.line.width = Pt(1.0)
            ser.smooth = False
        else:
            ser.format.fill.solid()
            ser.format.fill.fore_color.rgb = PALETTE[ckey]
        # 坑：has_data_labels 只建 dLbls 元素，showVal 默认为 0，不显式开就看不见标签
        ser.has_data_labels = True
        dl = ser.data_labels
        dl.show_value = True
        dl.show_category_name = False
        dl.show_legend_key = False
        if value_format is not None:
            dl.number_format = value_format
            dl.number_format_is_linked = False
        if kind == "stacked_bar":
            # 段内居中 + 标签色逐段按对比度选（v1.31.0）：OUTSIDE_END
            # 对堆积条无段外语义，LO 渲染也落段内，显式 CENTER
            # 才与 PowerPoint 语义一致；固定 ink 压深色段不可读
            _chart_font(dl.font, color=_segment_label_color(ckey))
            dl.position = XL_LABEL_POSITION.CENTER
        else:
            _chart_font(dl.font)
            dl.position = (XL_LABEL_POSITION.ABOVE if kind == "line"
                           else XL_LABEL_POSITION.OUTSIDE_END)
    nx = MARGIN + 8.0
    add_text(s, nx, BODY_TOP + 0.35, CONTENT_W - 8.0, 0.5,
             [("怎么看", dict(size=FS_BODY, color="primary", bold=True))])
    y = BODY_TOP + 1.0
    for n in notes:
        add_text(s, nx, y, CONTENT_W - 8.0, 1.1,
                 [(n, dict(size=FS_CAPTION + 2, color="ink"))], line_spacing=1.3)
        y += 1.25
    footer(s, page_no, total, note=source)
    return s


def big_number(prs, title, number, unit, desc, page_no, total, kicker=None,
               size=110):
    """大数字页：主数字 + 单位 + 右侧说明。size 为主数字字号（pt）。

    默认 110 = 阅读型口径，几何与历史版本逐字节一致。演讲型 deck 可传
    150（keynote 档，苹果发布会实测 150–200 pt）：单位字号按比例跟随
    （36×size/110 取整），且 size>110 时改堆叠布局——数字框加宽到贴合
    估算文本宽、说明移到数字下方通栏排。原因：150 pt 下「8.76 小时/年」
    实测宽约 7.8"，旧布局 7.2" 框会把单位挤换行、且与右侧说明重叠。
    size 上限 200：再大说明文会被挤出页脚之上。
    """
    assert 40 <= size <= 200, "size 须在 40–200 pt 之间（默认 110，keynote 档 150）"
    unit_size = round(36 * size / 110)
    s = _content_slide(prs)
    bg_fill(s)
    header(s, title, kicker)
    runs = [[(number, dict(size=size, color="accent_text", bold=True)),
             (" " + unit, dict(size=unit_size, color="primary", bold=True))]]
    if size <= 110:
        add_text(s, MARGIN, 2.2, 7.2, 2.2, runs)
        add_text(s, MARGIN + 7.6, 2.55, CONTENT_W - 7.6, 2.6,
                 [(desc, dict(size=FS_BODY, color="ink"))], line_spacing=1.35)
    else:
        # 估算文本宽（与 check_pptx.est_overflow 同口径：CJK 全宽、其余 0.55 倍）
        def _est_w(text, pt):
            return sum((pt / 72) if '一' <= ch <= '鿿' else (pt / 72) * 0.55
                       for ch in text)
        num_w = min(CONTENT_W, max(7.2, _est_w(number, size)
                                   + _est_w(" " + unit, unit_size) + 0.5))
        num_y = max(1.55, 2.2 - (size - 110) * 0.0067)
        num_h = size / 72 * 1.22 * 1.15 + 0.1   # 一行行高实算，不虚报框高
        add_text(s, MARGIN, num_y, num_w, num_h, runs)
        desc_w = 8.8
        desc_lines = max(1, math.ceil(_est_w(desc, FS_BODY) / (desc_w - 0.2)))
        desc_h = desc_lines * (FS_BODY / 72 * 1.22 * 1.35) + 0.15
        desc_y = num_y + size / 72 * 1.25 + 0.3
        add_text(s, MARGIN, desc_y, desc_w, desc_h,
                 [(desc, dict(size=FS_BODY, color="ink"))], line_spacing=1.35)
    footer(s, page_no, total)
    return s


def section_divider(prs, number, title, subtitle="", page_no=None, total=None,
                    sections=None):
    """章节过渡页：深色底 + 大号章节号 + 章节标题。与封面/结尾同为深色页，不带页眉。

    sections（全 deck 章节总数，≤8）给出时，页脚行加一排进度圆点：
    当前章强调色实心、其余弱色——给听众「走到哪了」的位置信号。
    不传 sections 时输出与旧版完全一致。
    """
    if sections is not None:
        assert 1 <= number <= sections <= 8, "sections 须满足 1 ≤ number ≤ sections ≤ 8"
    s = blank(prs)
    bg_fill(s, "deep")
    add_text(s, MARGIN, 1.55, 3.6, 1.9,
             [(f"{number:02d}", dict(size=110, color="accent", bold=True))])
    rect(s, MARGIN + 0.05, 3.62, 1.1, 0.1, fill="accent")
    add_text(s, MARGIN, 3.95, CONTENT_W, 1.1,
             [(title, dict(size=FS_DISPLAY, color="on_deep", bold=True))])
    if subtitle:
        add_text(s, MARGIN, 5.15, CONTENT_W, 0.55,
                 [(subtitle, dict(size=20, color="on_deep_dim"))])
    label_x = MARGIN
    if sections:
        d, gap = 0.14, 0.34
        for i in range(sections):
            dot = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(MARGIN + i * gap),
                                     Inches(6.68), Inches(d), Inches(d))
            dot.fill.solid()
            dot.fill.fore_color.rgb = PALETTE["accent" if i == number - 1 else "on_deep_dim"]
            dot.line.fill.background()
            dot.shadow.inherit = False
        label_x = MARGIN + sections * gap + 0.25
    add_text(s, label_x, 6.6, CONTENT_W - (label_x - MARGIN), 0.4,
             [(f"SECTION {number:02d}", dict(size=FS_CAPTION, color="on_deep_dim"))])
    if page_no and total:
        add_text(s, SLIDE_W - MARGIN - 1.0, FOOTER_Y, 1.0, 0.3,
                 [(f"{page_no} / {total}", dict(size=FS_FOOT, color="on_deep_dim"))],
                 align=PP_ALIGN.RIGHT)
    return s


TABLE_ROWS_PER_PAGE = 8   # 单页数据行上限（design-spec 表格规范）；超出自动分页


def _table_slide(prs, title, headers, rows, page_no, total, kicker,
                 widths, source, row_h, band_offset):
    """画一页表格（表头 + rows 这一片）。table_page 的单页渲染核，
    几何/填充与 v1.14.0 的 table_page 逐项一致。"""
    s = _content_slide(prs)
    bg_fill(s)
    header(s, title, kicker)
    ncols = len(headers)
    tx, ty = MARGIN, BODY_TOP + 0.2
    nrows = len(rows) + 1
    head_h = 0.55
    gf = s.shapes.add_table(nrows, ncols, Inches(tx), Inches(ty),
                            Inches(CONTENT_W), Inches(head_h + row_h * len(rows)))
    table = gf.table
    table.first_row = False     # 关掉库默认主题样式，填充全部手动控色
    table.horz_banding = False
    for j, w in enumerate(widths):
        table.columns[j].width = Inches(w)
    table.rows[0].height = Inches(head_h)
    for i in range(len(rows)):
        table.rows[i + 1].height = Inches(row_h)

    def fill_cell(cell, text, size, color, bold, fill):
        cell.fill.solid()
        cell.fill.fore_color.rgb = PALETTE[fill]
        cell.margin_left = cell.margin_right = Inches(0.12)
        cell.margin_top = cell.margin_bottom = Inches(0.03)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf = cell.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        r = p.add_run()
        r.text = str(text)
        set_font(r, size=size, color=color, bold=bold)

    for j, h in enumerate(headers):
        fill_cell(table.cell(0, j), h, FS_CAPTION + 2, "on_deep", True, "deep")
    for i, row in enumerate(rows):
        # banding 按全局行号交替，跨页不跳色（每页 8 行恰为偶数时与页内起算等价，
        # 写全局号是为了页容量改成奇数时也不断带）
        band = "card" if (band_offset + i) % 2 == 0 else "bg"
        for j, val in enumerate(row):
            fill_cell(table.cell(i + 1, j), val, FS_CAPTION + 2, "ink", False, band)
    footer(s, page_no, total, note=source)
    return s


def table_page(prs, title, headers, rows, page_no, total, kicker=None,
               col_widths=None, source=""):
    """原生表格页：headers=[列名]，rows=[[单元格,...],...]，col_widths 为英寸列表（默认均分）。

    用 python-pptx 原生 table（PowerPoint 里可改数改字），表头主色底白字，
    数据行白/底色交替带（banding），不画假表格、不拼矩形。

    数据行 ≤8：一页，返回该 slide（与 v1.14.0 及之前逐字节一致）。
    数据行 >8：自动分页，每页 8 行、重复表头，标题加「（1/N）」「（续 i/N）」，
    返回 slide 列表。page_no/total 按「表格占 1 页」传即可——页脚页码逐页
    递增、total 自动加上多出的页数；但后续页面的 page_no 需调用方按
    len(返回值)-1 自行后移（组件改不了已排好的后续页码）。
    """
    ncols = len(headers)
    widths = col_widths or [CONTENT_W / ncols] * ncols
    assert len(widths) == ncols and abs(sum(widths) - CONTENT_W) < 0.05, \
        "col_widths 必须与列数一致且总和 = 内容宽 12.0in"
    rows = list(rows)
    chunks = [rows[i:i + TABLE_ROWS_PER_PAGE]
              for i in range(0, len(rows), TABLE_ROWS_PER_PAGE)] or [[]]
    npages = len(chunks)
    # 行高按满页（8 行）定，末页行数少也不放大，跨页行高一致；
    # ≤8 行时与旧公式 min(0.62, 可用高/行数) 完全相同
    avail = FOOTER_Y - (BODY_TOP + 0.2) - 0.25
    row_h = min(0.62, (avail - 0.55) / max(1, min(len(rows), TABLE_ROWS_PER_PAGE)))
    slides = []
    for i, chunk in enumerate(chunks):
        if npages == 1:
            page_title = title
        elif i == 0:
            page_title = f"{title}（1/{npages}）"
        else:
            page_title = f"{title}（续 {i + 1}/{npages}）"
        slides.append(_table_slide(
            prs, page_title, headers, chunk,
            page_no + i, total + npages - 1, kicker, widths, source,
            row_h, band_offset=i * TABLE_ROWS_PER_PAGE))
    return slides[0] if npages == 1 else slides


def vs_page(prs, title, left, right, page_no, total, kicker=None):
    """对比页：left/right = (栏标题, [要点,...])，左右两栏卡片对照，中央 VS 圆标。

    左栏辅色头、右栏强调色头，要点条数两边尽量对齐（版式规范见 design-spec）。
    """
    s = _content_slide(prs)
    bg_fill(s)
    header(s, title, kicker)
    cw, y, h = 5.72, BODY_TOP + 0.25, 4.55
    for side_i, (label, points) in enumerate((left, right)):
        x = MARGIN + side_i * (cw + 0.56)
        # 右栏头用 accent_text 而非 accent：头上压 bg 色 22pt 粗体字，
        # accent 橙底白字只有 2.6:1（v1.29.0 对比度实测），加深版 ≥3.7:1
        head_color = "secondary" if side_i == 0 else "accent_text"
        rect(s, x, y, cw, h, fill="card", line="line")
        rect(s, x, y, cw, 0.78, fill=head_color)
        add_text(s, x + 0.3, y + 0.16, cw - 0.6, 0.5,
                 [(label, dict(size=22, color="bg", bold=True))])
        py = y + 1.05
        for pt in points:
            rect(s, x + 0.3, py + 0.11, 0.14, 0.14, fill=head_color)
            add_text(s, x + 0.62, py, cw - 0.92, 0.75,
                     [(pt, dict(size=FS_CAPTION + 2, color="ink"))], line_spacing=1.25)
            py += 0.82
    # 中央 VS 圆标（椭圆形状 + 白字），压在两卡间隙正中
    d = 0.78
    cx, cy = SLIDE_W / 2 - d / 2, y + h / 2 - d / 2
    circ = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx), Inches(cy), Inches(d), Inches(d))
    circ.fill.solid()
    circ.fill.fore_color.rgb = PALETTE["deep"]
    circ.line.color.rgb = PALETTE["bg"]
    circ.line.width = Pt(2.25)
    circ.shadow.inherit = False
    tf = circ.text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = "VS"
    set_font(r, size=20, color="on_deep", bold=True)
    footer(s, page_no, total)
    return s


# ---------- 图片版式（v1.4.0） ----------

def _validate_alt(alt):
    """alt 校验（v1.24.0）：None = 不写（旧行为逐字节不变）；给了就须是
    非空文本——空 alt 在读屏里等于没写，静默接受只会掩盖漏写。"""
    if alt is not None and not str(alt).strip():
        raise ValueError("alt 须为非空文本（不写替代文本就传 None）")


def _set_alt(shape, alt):
    """把替代文本写进形状的 p:cNvPr/@descr（v1.24.0，PowerPoint 无障碍
    检查器与读屏读的就是这个属性）。图片在 p:nvPicPr、图表 graphicFrame
    在 p:nvGraphicFramePr 下，取元素内第一个 cNvPr 两者通用。
    alt=None 不动 XML，保证旧输出逐字节不变。"""
    if alt is None:
        return
    _validate_alt(alt)
    for el in shape._element.iter():
        if el.tag == qn("p:cNvPr"):
            el.set("descr", str(alt).strip())
            return
    raise ValueError(f"形状 {shape.shape_id} 无 p:cNvPr，写不了 alt")


def add_image_cover(slide, path, x, y, w, h, alt=None):
    """把图片按目标框 cover-crop 填充：不变形、不拉伸，超出部分居中裁掉。

    原理：用 python-pptx 的 crop 属性（写入 DrawingML 的 srcRect），不预裁剪文件。
    先按框尺寸插入图片（frame = 框），再比较源图宽高比与框宽高比：图更宽就左右
    各裁 (1 - 框比/图比)/2，图更高就上下各裁 (1 - 图比/框比)/2。渲染端只显示
    srcRect 区域并缩放进 frame；裁后区域宽高比与框一致，所以不变形。
    原图只存一份、换框只改 crop 数值，是选 crop 路线而非 PIL 预裁剪的原因。
    alt：替代文本（v1.24.0），写 cNvPr/@descr；说清图传达的信息，
    不复述标题/caption。None 不写。
    """
    _validate_alt(alt)
    from PIL import Image
    iw, ih = Image.open(path).size
    img_ratio, box_ratio = iw / ih, w / h
    pic = slide.shapes.add_picture(path, Inches(x), Inches(y), Inches(w), Inches(h))
    if img_ratio > box_ratio:        # 图更宽：裁左右
        crop = (1 - box_ratio / img_ratio) / 2
        pic.crop_left = crop
        pic.crop_right = crop
    elif img_ratio < box_ratio:      # 图更高：裁上下
        crop = (1 - img_ratio / box_ratio) / 2
        pic.crop_top = crop
        pic.crop_bottom = crop
    _set_alt(pic, alt)
    return pic


def _set_fill_alpha(shape, opacity_pct):
    """给实色填充设不透明度（0–100）。python-pptx 无此 API，直接在 solidFill 的
    srgbClr 下挂 a:alpha 子元素（val 单位为千分之一百分比，100% = 100000）。"""
    solidFill = shape.fill._xPr.find(qn("a:solidFill"))
    srgb = solidFill.find(qn("a:srgbClr"))
    alpha = srgb.makeelement(qn("a:alpha"), {"val": str(int(opacity_pct * 1000))})
    srgb.append(alpha)


def image_full(prs, image, title, caption="", page_no=None, total=None,
               alt=None):
    """全幅图片页：图铺满整个画布（cover-crop），底部压一条半透明深色标题条，
    条内标题 + 一行说明。适合章节封面、实景展示页；主体别放在画面最下 1.3in。
    alt 为图片替代文本（v1.24.0），None 不写。"""
    _validate_alt(alt)
    s = blank(prs)
    add_image_cover(s, image, 0, 0, SLIDE_W, SLIDE_H, alt=alt)
    bar_h = 1.30
    bar = rect(s, 0, SLIDE_H - bar_h, SLIDE_W, bar_h, fill="deep")
    _set_fill_alpha(bar, 78)
    add_text(s, MARGIN, SLIDE_H - bar_h + 0.16, CONTENT_W - 1.3, 0.62,
             [(title, dict(size=28, color="on_deep", bold=True))])
    if caption:
        add_text(s, MARGIN, SLIDE_H - bar_h + 0.80, CONTENT_W - 1.3, 0.4,
                 [(caption, dict(size=FS_CAPTION, color="on_deep_dim"))])
    if page_no and total:
        add_text(s, SLIDE_W - MARGIN - 1.0, SLIDE_H - 0.52, 1.0, 0.3,
                 [(f"{page_no} / {total}", dict(size=FS_FOOT, color="on_deep_dim"))],
                 align=PP_ALIGN.RIGHT)
    return s


def image_side(prs, title, points, image, page_no, total, kicker=None,
               side="right", alt=None):
    """图文侧栏页：图占一侧全高（5.75in ≈ 43% 宽，cover-crop），另一侧结论句
    标题 + 要点列表。points 同 bullets：[(小标题, 正文), ...]，最多 3 条。
    side="right" 图在右（默认），"left" 图在左；页眉与页脚都收进文本侧，不压图。
    alt 为图片替代文本（v1.24.0），None 不写。"""
    assert side in ("left", "right")
    _validate_alt(alt)
    s = blank(prs)
    bg_fill(s)
    img_w = 5.75
    if side == "right":
        add_image_cover(s, image, SLIDE_W - img_w, 0, img_w, SLIDE_H, alt=alt)
        tx, tw = MARGIN, SLIDE_W - img_w - MARGIN - 0.55
    else:
        add_image_cover(s, image, 0, 0, img_w, SLIDE_H, alt=alt)
        tx, tw = img_w + 0.55, SLIDE_W - img_w - 0.55 - MARGIN
    rect(s, tx, TITLE_TOP + 0.08, 0.09, 0.62, fill="accent")
    hx = tx + 0.28
    if kicker:
        add_text(s, hx, TITLE_TOP - 0.02, tw - 0.3, 0.3,
                 [(kicker, dict(size=FS_CAPTION, color="secondary", bold=True))])
        add_text(s, hx, TITLE_TOP + 0.26, tw - 0.3, 0.62,
                 [(title, dict(size=FS_TITLE, color="primary", bold=True))])
    else:
        add_text(s, hx, TITLE_TOP, tw - 0.3, TITLE_H,
                 [(title, dict(size=FS_TITLE, color="primary", bold=True))])
    y = BODY_TOP + 0.2
    for head, body in points:
        rect(s, tx + 0.05, y + 0.13, 0.16, 0.16, fill="secondary")
        add_text(s, tx + 0.42, y, tw - 0.42, 0.45,
                 [(head, dict(size=FS_BODY, color="ink", bold=True))])
        add_text(s, tx + 0.42, y + 0.48, tw - 0.42, 0.85,
                 [(body, dict(size=FS_CAPTION + 2, color="gray"))], line_spacing=1.25)
        y += 1.52
    add_text(s, tx, FOOTER_Y, tw, 0.3,
             [(f"{page_no} / {total}", dict(size=FS_FOOT, color="gray"))],
             align=PP_ALIGN.LEFT if side == "right" else PP_ALIGN.RIGHT)
    return s


def gallery4(prs, title, items, page_no, total, kicker=None):
    """四宫格图页：items = [(图片路径, caption), ...] 恰好 4 项，2×2 排列。
    每格图片 cover-crop 填充（格子 5.85×2.02in），下方一行 caption（≤ 一行）。
    每项可带第三元 alt 替代文本 (图片, caption, alt)（v1.24.0），
    二元组旧写法不变。"""
    assert len(items) == 4, "gallery4 需要恰好 4 项 (图片, caption)"
    for item in items:  # 建页前先验 alt，非法不留半页
        _validate_alt(item[2] if len(item) > 2 else None)
    s = _content_slide(prs)
    bg_fill(s)
    header(s, title, kicker)
    gap, img_h, cap_h = 0.30, 2.02, 0.34
    cw = (CONTENT_W - gap) / 2
    y0, pitch = BODY_TOP + 0.18, img_h + cap_h + 0.30
    for i, item in enumerate(items):
        path, cap = item[0], item[1]
        alt = item[2] if len(item) > 2 else None
        r, c = divmod(i, 2)
        x, y = MARGIN + c * (cw + gap), y0 + r * pitch
        add_image_cover(s, path, x, y, cw, img_h, alt=alt)
        add_text(s, x, y + img_h + 0.06, cw, cap_h,
                 [(cap, dict(size=FS_CAPTION, color="gray"))])
    footer(s, page_no, total)
    return s


# ---------- 叙事版式（v1.9.0，调研驱动） ----------

def timeline_page(prs, title, events, page_no, total, kicker=None):
    """时间线页：横向轴 + 节点圆点，日期在轴上方、事件名与说明在轴下方。

    events = [(日期, 事件名, 一句说明), ...]，2–6 个节点等距分布。
    版式取舍：日期统一放轴上方成行（咨询式时间线的常见排法），避免上下交错
    时标签与页眉标题的碰撞；节点 ≤6 是硬上限，再多拆页或转表格。
    规范见 design-spec「版式规范：叙事版式」。
    """
    n = len(events)
    assert 2 <= n <= 6, "timeline_page 节点数须在 2–6 之间"
    s = _content_slide(prs)
    bg_fill(s)
    header(s, title, kicker)
    axis_y = 3.05
    x0, x1 = MARGIN + 0.6, SLIDE_W - MARGIN - 0.6
    rect(s, x0, axis_y - 0.022, x1 - x0, 0.045, fill="line")
    step = (x1 - x0) / (n - 1)
    label_w = min(step * 0.92, 3.4)
    d = 0.22
    for i, (date, head, desc) in enumerate(events):
        cx = x0 + i * step
        lx = min(max(cx - label_w / 2, MARGIN), SLIDE_W - MARGIN - label_w)
        add_text(s, lx, axis_y - 0.62, label_w, 0.42,
                 [(date, dict(size=18, color="accent_text", bold=True))],
                 align=PP_ALIGN.CENTER)
        dot = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - d / 2),
                                 Inches(axis_y - d / 2), Inches(d), Inches(d))
        dot.fill.solid()
        dot.fill.fore_color.rgb = PALETTE["accent"]
        dot.line.color.rgb = PALETTE["bg"]
        dot.line.width = Pt(2)
        dot.shadow.inherit = False
        rect(s, cx - 0.015, axis_y + d / 2, 0.03, 0.28, fill="line")
        add_text(s, lx, axis_y + 0.52, label_w, 0.4,
                 [(head, dict(size=18, color="ink", bold=True))],
                 align=PP_ALIGN.CENTER)
        add_text(s, lx, axis_y + 0.95, label_w, 1.05,
                 [(desc, dict(size=FS_CAPTION, color="gray"))],
                 align=PP_ALIGN.CENTER, line_spacing=1.25)
    footer(s, page_no, total)
    return s


def quote_page(prs, quote, attribution="", page_no=None, total=None, dark=True):
    """大引言页：一句引文占满一页（keynote 风，一页一事）。

    深底（deep）+ 40 pt 引文 + 强调色大引号；引文 >60 字自动降到 32 pt、
    >100 字降到 28 pt——再长就不是引言页了，调用方应改用正文页。
    dark=False 时用浅底深字。适合客户原话、核心结论句、章节扉页。
    """
    s = blank(prs)
    bg_fill(s, "deep" if dark else "bg")
    main = "on_deep" if dark else "ink"
    dim = "on_deep_dim" if dark else "gray"
    size = 40 if len(quote) <= 60 else (32 if len(quote) <= 100 else 28)
    add_text(s, MARGIN, 0.95, 1.2, 1.5,
             [("“", dict(size=72, bold=True,
                         color="accent" if dark else "accent_text"))])
    add_text(s, MARGIN, 2.15, CONTENT_W, 2.6,
             [(quote, dict(size=size, color=main, bold=True))], line_spacing=1.3)
    if attribution:
        rect(s, MARGIN + 0.02, 5.28, 0.55, 0.07, fill="accent")
        add_text(s, MARGIN, 5.52, CONTENT_W, 0.45,
                 [(attribution, dict(size=16, color=dim))])
    if page_no and total:
        add_text(s, SLIDE_W - MARGIN - 1.0, FOOTER_Y, 1.0, 0.3,
                 [(f"{page_no} / {total}", dict(size=FS_FOOT, color=dim))],
                 align=PP_ALIGN.RIGHT)
    return s


def kpi_band(prs, title, kpis, page_no, total, kicker=None, source="", points=None):
    """KPI 指标带页：3–5 个大数字指标横排（标签在上、数字居中、变化量在下），
    指标间细竖线分隔。kpis = [(数值, 标签, 变化量说明), ...]，变化量可为空串。

    两种模式（design-spec 写明）：独立成页（points=None，指标带居中）；
    组合模式（points=[(小标题, 正文), ...] ≤2 条，指标带上移、下方放要点，
    适合「指标 + 解读」一页完）。融资 deck 的 TAM/SAM/SOM、经营复盘的
    核心指标组都是这一页型。
    """
    n = len(kpis)
    assert 3 <= n <= 5, "kpi_band 指标数须在 3–5 之间"
    if points is not None:
        assert len(points) <= 2, "kpi_band 组合模式要点 ≤2 条，更多请拆页"
    s = _content_slide(prs)
    bg_fill(s)
    header(s, title, kicker)
    band_y = 2.55 if points is None else 2.0
    cell_w = CONTENT_W / n
    vsize = 44 if n <= 4 else 36
    rect(s, MARGIN, band_y - 0.3, CONTENT_W, 0.03, fill="line")
    for i, (value, label, delta) in enumerate(kpis):
        x = MARGIN + i * cell_w
        if i > 0:
            rect(s, x - 0.011, band_y + 0.12, 0.022, 1.55, fill="line")
        add_text(s, x + 0.25, band_y, cell_w - 0.5, 0.35,
                 [(label, dict(size=FS_CAPTION, color="gray", bold=True))])
        add_text(s, x + 0.25, band_y + 0.4, cell_w - 0.5, 1.0,
                 [(value, dict(size=vsize, color="primary", bold=True))])
        if delta:
            add_text(s, x + 0.25, band_y + 1.42, cell_w - 0.5, 0.35,
                     [(delta, dict(size=FS_CAPTION, color="secondary", bold=True))])
    rect(s, MARGIN, band_y + 1.95, CONTENT_W, 0.03, fill="line")
    if points:
        y = band_y + 2.35
        for head, body in points:
            rect(s, MARGIN + 0.05, y + 0.12, 0.16, 0.16, fill="secondary")
            add_text(s, MARGIN + 0.42, y, CONTENT_W - 0.42, 0.4,
                     [(head, dict(size=FS_BODY, color="ink", bold=True))])
            add_text(s, MARGIN + 0.42, y + 0.44, CONTENT_W - 0.42, 0.6,
                     [(body, dict(size=FS_CAPTION + 2, color="gray"))],
                     line_spacing=1.25)
            y += 1.15
    footer(s, page_no, total, note=source)
    return s


# ---------- 幻灯片转场（v1.6.0） ----------

# kind -> (子元素 tag, 属性)。push/wipe/cover 的 dir 用八方向枚举，默认自左向右。
_TRANSITIONS = {
    "fade": ("fade", {"thruBlk": "1"}),
    "push": ("push", {"dir": "l"}),
    "wipe": ("wipe", {"dir": "l"}),
    "cover": ("cover", {"dir": "l"}),
}


def set_transition(slide, kind="fade", duration_ms=1200):
    """给一页设置幻灯片转场，返回 transition 元素（kind="none" 时返回 None）。

    python-pptx 没有转场 API，直接写 slide XML 的 <p:transition> 元素。
    位置是硬约束：CT_Slide 子元素序为 cSld → clrMapOvr → transition →
    timing → extLst，插错位置 PowerPoint 会判文件损坏——本函数把元素固定
    插在 cSld/clrMapOvr 之后。重复调用先删旧元素再写，不叠加。
    spd 由时长粗分（<800ms fast / <2000ms med / 其余 slow），dur 写毫秒。
    转场是放映期效果，PDF/图片导出不可见，验证边界见 pitfalls 第 11 条。
    """
    if kind != "none" and kind not in _TRANSITIONS:
        raise ValueError(f"未知转场 {kind!r}，可选：{sorted(_TRANSITIONS)} 或 'none'")
    sld = slide._element
    for el in sld.findall(qn("p:transition")):
        sld.remove(el)
    if kind == "none":
        return None
    spd = "fast" if duration_ms < 800 else ("med" if duration_ms < 2000 else "slow")
    trans = sld.makeelement(qn("p:transition"),
                            {"spd": spd, "dur": str(int(duration_ms)), "advClick": "1"})
    tag, attrs = _TRANSITIONS[kind]
    trans.append(trans.makeelement(qn(f"p:{tag}"), attrs))
    idx = 0
    for i, child in enumerate(sld):
        if child.tag in (qn("p:cSld"), qn("p:clrMapOvr")):
            idx = i + 1
    sld.insert(idx, trans)
    return trans


def apply_transitions(prs, kind="fade", duration_ms=1200):
    """给整个 deck 每一页设同一转场——所有页都建完之后再调用。
    不调用时 deck 里没有任何 transition 元素，与旧版输出逐字节一致。"""
    for slide in prs.slides:
        set_transition(slide, kind, duration_ms)


# ---------- 进入动画（v1.20.0，v1.19.0 spike 收进主线；v1.23.0 触发档；
# v1.30.0 第二档 appear） ----------

# kind -> (presetID, animEffect filter)。只收已实测档：fade（v1.19.0
# spike）与 appear（v1.30.0 spike，presetID=1、无 filter、只有 set
# 置可见，时长写在 preset cTn 的 dur 上作效果槽位）；其余 preset 的
# presetID/filter 对照未逐个验证，不许凭表批量上（pitfalls §14）。
_ENTRANCE_PRESETS = {
    "fade": (10, "fade"),
    "appear": (1, None),
}

# trigger -> preset cTn 的 nodeType（ECMA-376 ST_TLTimeNodeType）。
# click=点击触发（新点击步）；with_previous=与上一效果同时；
# after_previous=上一效果结束后自动接续（同点击步内新开一个并行组）。
_ENTRANCE_TRIGGERS = {
    "click": "clickEffect",
    "with_previous": "withEffect",
    "after_previous": "afterEffect",
}


def _timing_el(parent, tag, **attrs):
    el = parent.makeelement(qn(tag), {k: str(v) for k, v in attrs.items()})
    parent.append(el)
    return el


def _timing_cond(parent, delay, evt=None):
    attrs = {"delay": delay}
    if evt:
        attrs["evt"] = evt
    return _timing_el(parent, "p:cond", **attrs)


def _main_seq_children(timing):
    """在已有 timing 树里找 mainSeq 的 childTnLst（点击 par 的挂载点）。

    找不到 mainSeq 返回 None——调用方据此拒绝合并，绝不覆盖重建已有树：
    外来 timing（别的工具写的动画）被整棵换掉等于静默删用户动画。
    """
    for ctn in timing.iter(qn("p:cTn")):
        if ctn.get("nodeType") == "mainSeq":
            children = ctn.find(qn("p:childTnLst"))
            if children is None:
                children = _timing_el(ctn, "p:childTnLst")
            return children
    return None


def _new_timing(sld, alloc_id):
    """新建 timing 骨架（tnLst → tmRoot → mainSeq），返回 (timing, seq 子节点表)。

    结构与 v1.19.0 spike 逐节点一致（已过检查器 + LibreOffice 往返保留）；
    效果 par 由 add_entrance 统一追加，新建/合并共用同一条追加路径。
    """
    timing = sld.makeelement(qn("p:timing"), {})
    tn_lst = _timing_el(timing, "p:tnLst")
    root_par = _timing_el(tn_lst, "p:par")
    root = _timing_el(root_par, "p:cTn", id=alloc_id(), dur="indefinite",
                      restart="never", nodeType="tmRoot")
    root_children = _timing_el(root, "p:childTnLst")
    seq = _timing_el(root_children, "p:seq", concurrent=1, nextAc="seek")
    seq_ctn = _timing_el(seq, "p:cTn", id=alloc_id(), dur="indefinite",
                         nodeType="mainSeq")
    seq_children = _timing_el(seq_ctn, "p:childTnLst")
    for lst_tag, evt in (("p:prevCondLst", "onPrev"),
                         ("p:nextCondLst", "onNext")):
        cond = _timing_cond(_timing_el(seq, lst_tag), "indefinite", evt=evt)
        _timing_el(_timing_el(cond, "p:tgtEl"), "p:sldTgt")
    return timing, seq_children


def _append_preset(group_children, alloc_id, shape, preset_id, filter_name,
                   duration_ms, node_type):
    """往一个并行组的 childTnLst 追加一个 preset 效果 par。

    效果子树（set 置可见 + animEffect 淡入）与 v1.19.0 spike 逐节点一致，
    三种触发档共用，只差 preset cTn 的 nodeType——click 档输出因此与
    v1.20.0 逐字节一致。filter_name=None（appear）时无 animEffect，
    preset cTn 带 dur=duration_ms 作效果槽位（形状在槽位开始即出现，
    时长只决定 after_previous 的接续节奏，v1.30.0 spike 实测 LO
    往返保留该 dur）。
    """
    preset_attrs = {}
    if filter_name is None:
        preset_attrs["dur"] = duration_ms
    preset = _timing_el(
        _timing_el(group_children, "p:par"),
        "p:cTn", id=alloc_id(), **preset_attrs, presetID=preset_id,
        presetClass="entr", presetSubtype=0, fill="hold", grpId=0,
        nodeType=node_type)
    _timing_cond(_timing_el(preset, "p:stCondLst"), 0)
    preset_children = _timing_el(preset, "p:childTnLst")

    set_el = _timing_el(preset_children, "p:set")
    set_bhvr = _timing_el(set_el, "p:cBhvr")
    set_ctn = _timing_el(set_bhvr, "p:cTn", id=alloc_id(), dur=1, fill="hold")
    _timing_cond(_timing_el(set_ctn, "p:stCondLst"), 0)
    _timing_el(_timing_el(set_bhvr, "p:tgtEl"), "p:spTgt", spid=shape.shape_id)
    attr = _timing_el(_timing_el(set_bhvr, "p:attrNameLst"), "p:attrName")
    attr.text = "style.visibility"
    _timing_el(_timing_el(set_el, "p:to"), "p:strVal", val="visible")

    if filter_name is not None:
        eff = _timing_el(preset_children, "p:animEffect",
                         transition="in", filter=filter_name)
        eff_bhvr = _timing_el(eff, "p:cBhvr")
        _timing_el(eff_bhvr, "p:cTn", id=alloc_id(), dur=duration_ms)
        _timing_el(_timing_el(eff_bhvr, "p:tgtEl"), "p:spTgt",
                   spid=shape.shape_id)


def _last_click_step(seq_children):
    """定位 mainSeq 最后一个点击步，返回 (click cTn 的 childTnLst, 末组
    childTnLst)；结构不合预期（无点击步/无并行组/组内无 preset 效果）
    返回 None——with/after 无前置效果可挂时调用方据此报错，不生成悬空档。
    """
    steps = [c for c in seq_children if c.tag == qn("p:par")]
    if not steps:
        return None
    click_ctn = steps[-1].find(qn("p:cTn"))
    if click_ctn is None:
        return None
    step_children = click_ctn.find(qn("p:childTnLst"))
    if step_children is None:
        return None
    groups = [c for c in step_children if c.tag == qn("p:par")]
    if not groups:
        return None
    if not any(c.get("presetClass") for c in steps[-1].iter(qn("p:cTn"))):
        return None
    group_ctn = groups[-1].find(qn("p:cTn"))
    if group_ctn is None:
        return None
    group_children = group_ctn.find(qn("p:childTnLst"))
    if group_children is None:
        return None
    return step_children, group_children


def add_entrance(slide, shape, kind="fade", duration_ms=700, trigger="click"):
    """给 slide 上的 shape 加一个进入动画，返回该页的 p:timing 元素。

    python-pptx 没有动画 API，直接手写 p:timing 时间轴（结构与验证边界
    见 pitfalls §14）。kind 只支持已实测两档："fade"（presetID=10、
    animEffect filter=fade，淡入）与 "appear"（presetID=1、无 filter、
    点击即出现，v1.30.0），其余 kind 直接报错，不凭 preset 表猜。
    appear 的 duration_ms 是效果槽位时长（写在 preset cTn 的 dur 上）：
    形状在槽位开始即出现，时长只影响 after_previous 的接续节奏；
    fade 的 duration_ms 是淡入时长。
    trigger 三档（v1.23.0）： "click" 点击触发（默认，新开一个点击步）；
    "with_previous" 与上一效果同时开始（挂进上一效果所在的并行组）；
    "after_previous" 上一效果结束后自动接续（同一点击步内新开并行组，
    不用再点）。with/after 要求本页已有前置效果（先有一次 click 调用），
    否则报错，不生成悬空的 with/after。duration_ms 为正整数毫秒。

    同页多次调用合并进同一棵 timing 树，cTn id 从已有最大值续排、页内
    唯一。页上已有 timing（本函数或外来工具写的）时只追加、绝不覆盖
    重建；已有树里没有 mainSeq 则报错停手，不动原树。shape 必须是本页
    顶层形状（spTgt 按 shape_id 指认，跨页形状会指向悬空）。opt-in：
    不调用的页没有任何 timing 元素，slide XML 与旧版逐字节一致；
    trigger="click" 的输出与 v1.20.0 逐字节一致。动画只在放映期存在，
    PowerPoint 实机放映未验（本机无 PowerPoint），交付演讲型 deck 前
    请在 PowerPoint 里放映确认。
    """
    if kind not in _ENTRANCE_PRESETS:
        raise ValueError(f"未知进入动画 {kind!r}，可选：{sorted(_ENTRANCE_PRESETS)}"
                         "（只收已实测档，见 pitfalls §14）")
    if trigger not in _ENTRANCE_TRIGGERS:
        raise ValueError(f"未知触发方式 {trigger!r}，可选："
                         f"{sorted(_ENTRANCE_TRIGGERS)}（见 pitfalls §14）")
    if isinstance(duration_ms, bool) or not isinstance(duration_ms, int) \
            or duration_ms <= 0:
        raise ValueError(f"duration_ms={duration_ms!r} 不是正整数毫秒")
    if not any(sh._element is shape._element for sh in slide.shapes):
        raise ValueError("shape 不在本页顶层形状里，动画目标会指向悬空")
    preset_id, filter_name = _ENTRANCE_PRESETS[kind]
    sld = slide._element
    existing = sld.findall(qn("p:timing"))
    if len(existing) > 1:
        raise ValueError(f"本页已有 {len(existing)} 个 p:timing（结构非法），"
                         "拒绝再追加，先修原文件")
    if existing:
        timing = existing[0]
        seq_children = _main_seq_children(timing)
        if seq_children is None:
            raise ValueError("本页已有 p:timing 但无 mainSeq，拒绝覆盖重建；"
                             "请先确认原动画结构")
        ids = []
        for ctn in timing.iter(qn("p:cTn")):
            cid = ctn.get("id")
            if cid is None or not cid.isdigit() or int(cid) <= 0:
                raise ValueError(f"已有 timing 的 p:cTn id={cid!r} 不是正整数，"
                                 "拒绝在其上续排")
            ids.append(int(cid))
        next_id = max(ids, default=0) + 1
    else:
        timing, seq_children, next_id = None, None, 1

    def alloc_id():
        nonlocal next_id
        nid, next_id = next_id, next_id + 1
        return nid

    node_type = _ENTRANCE_TRIGGERS[trigger]
    if trigger == "click":
        if timing is None:
            timing, seq_children = _new_timing(sld, alloc_id)
        # 一次点击 = 一个 par：onClick 条件 + hold 并行组 + preset par，
        # 与 spike 的单效果子树逐节点一致（click 档输出不变）。
        click_ctn = _timing_el(_timing_el(seq_children, "p:par"), "p:cTn",
                               id=alloc_id(), fill="hold")
        _timing_cond(_timing_el(click_ctn, "p:stCondLst"),
                     "indefinite", evt="onClick")
        hold_ctn = _timing_el(
            _timing_el(_timing_el(click_ctn, "p:childTnLst"), "p:par"),
            "p:cTn", id=alloc_id(), fill="hold")
        _timing_cond(_timing_el(hold_ctn, "p:stCondLst"), 0)
        _append_preset(_timing_el(hold_ctn, "p:childTnLst"), alloc_id, shape,
                       preset_id, filter_name, duration_ms, node_type)
    else:
        # with/after 挂在上一效果上：页上无前置效果（或末点击步结构不合
        # 预期）直接报错，不生成悬空档、不动原树。
        step = _last_click_step(seq_children) if timing is not None else None
        if step is None:
            raise ValueError(
                f"trigger={trigger!r} 需要本页已有前置动画效果"
                "（先用 trigger='click' 加一个），不生成悬空的 with/after")
        step_children, group_children = step
        if trigger == "after_previous":
            # 同一点击步内新开并行组：组间按序接续，组内同时。
            hold_ctn = _timing_el(_timing_el(step_children, "p:par"),
                                  "p:cTn", id=alloc_id(), fill="hold")
            _timing_cond(_timing_el(hold_ctn, "p:stCondLst"), 0)
            group_children = _timing_el(hold_ctn, "p:childTnLst")
        _append_preset(group_children, alloc_id, shape,
                       preset_id, filter_name, duration_ms, node_type)

    if not existing:
        # timing 位：cSld/clrMapOvr/transition 之后、extLst 之前，插错判损坏。
        idx = 0
        for i, child in enumerate(sld):
            if child.tag in (qn("p:cSld"), qn("p:clrMapOvr"),
                             qn("p:transition")):
                idx = i + 1
        sld.insert(idx, timing)
    return timing


# ---------- 演讲者备注（v1.7.0） ----------

def add_notes(slide, text):
    """给一页写演讲者备注，返回 notes_slide。text 按换行分段（一行一段）。

    备注写讲稿要点而非页面文字复述：讲什么（口头展开的例子、过渡句）、
    时长提示（这页建议讲多久）、数据出处（图表页把数据来源与口径写进备注）。
    规范全文见 SKILL.md。首次调用会自动建 notes slide 与 notes master。
    """
    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = text.strip()
    return notes_slide


def closing(prs, line1, line2, meta=""):
    s = blank(prs)
    bg_fill(s, "deep")
    add_text(s, MARGIN, 2.6, CONTENT_W, 1.2,
             [(line1, dict(size=44, color="on_deep", bold=True))], align=PP_ALIGN.CENTER)
    add_text(s, MARGIN, 3.9, CONTENT_W, 0.7,
             [(line2, dict(size=22, color="on_deep_dim"))], align=PP_ALIGN.CENTER)
    if meta:
        add_text(s, MARGIN, 6.6, CONTENT_W, 0.4,
                 [(meta, dict(size=FS_CAPTION, color="on_deep_dim"))], align=PP_ALIGN.CENTER)
    return s
