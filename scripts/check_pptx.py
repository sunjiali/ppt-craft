#!/usr/bin/env python3
"""ppt-craft 结构校验：页数 / 16:9 尺寸 / 占位符残留 / 形状越界 / 文本估算溢出 / 东亚字体缺失 /
字号下限 / 调色板外颜色 / 图片缺失破图 / 图片有效 DPI 与拉伸（v1.22.0：<100 DPI /
宽高比偏差 >2% WARN，crop 计入有效像素）/ 转场结构（v1.6.0）/
动画 timing 结构（v1.19.0：有 p:timing 时验位置序、cTn id 唯一、spTgt 指向、
preset/dur/nodeType 枚举与触发档组合，非法 FAIL）/ 备注覆盖（v1.7.0）/
alt 覆盖（v1.24.0：图片+图表 cNvPr/@descr 只统计不报警）/
链接（v1.25.0 内部跳转 + v1.27.0 外部链接：a:hlinkClick 的 r:id 须能解析、
内部跳转须指向 slide part、外部 target 只许 http/https/mailto，
悬空/action 非法/死链接 FAIL）/
group 子形状全覆盖（v1.26.0：主循环递归展开 group，越界/调色板/图片/
文本/表格检查对子形状同样生效；子形状坐标是子坐标系值，须按 grpSpPr
xfrm 的 off/ext/chOff/chExt 换算到画布，缩放 group 内图片按换算后
显示尺寸判 DPI，见 pitfalls §17）/
图表截断轴（v1.28.0：柱/条形图值轴下限 >0 WARN，折线不报；
v1.31.0 堆积条同判——chart_type 含 BAR 即覆盖 BAR_STACKED）/
文本对比度（v1.29.0：WCAG 相对亮度比，普通字 <4.5:1 / 大字
≥18pt 或 14pt 粗体 <3:1 WARN，只查能确定底色的情形——形状自身
实色填充、完整垫在文字框下的实色形状、或页/版式/母版实色背景；
图片/渐变/透明/主题色/部分重叠一律跳过，宁漏报不误报）/
文本框重叠（v1.32.0：同页两个带非空文本的形状包围盒交叠面积
>较小框 30% WARN，阈值由三主题全版式 deck 标定——合法版式名义框
最大交叠 25%，见 pitfalls §19；文字压无字卡面/标题条/图不报）/
标题行数（v1.10.0：内容页标题估算 >2 行 WARN）/
标题质量启发式（v1.11.0：标题过短 / 缺动词且无量化数字 WARN，只 WARN 不 FAIL）/
页面元素密度（v1.12.0：内容区包围盒并集占用率，关键页 >60% / 普通页 >85% WARN）/
母版面（v1.16.0：母版背景色与内容版式页脚 slidenum 域，旧 deck 无此结构不报）。

用法：check_pptx.py <file.pptx> [--expect-pages N]
退出码：0 = PASS（可含 WARN），1 = FAIL。

字号规则（v1.2.0）：任一 run 显式字号 < 12pt → FAIL（脚注下限）；
正文型段落（总字数 ≥ 40）最大 run 字号 < 18pt → WARN（正文下限）。
未显式设字号的 run（继承主题）跳过，不误报。
配色规则：填充/线条/字体/表格单元格/图表系列的实色 RGB 必须落在该 deck
主题的色板内（THEME_HEX 与 deck_lib.THEMES 同步，改色板时两处一起改），超出 → WARN。
主题判定顺序：--theme 参数 > deck core properties 里的 ppt-craft-theme:<名>
标记（deck_lib.new_deck 写入）> default。未知主题跳过配色检查并给一条 WARN。
图片规则：图片形状的 blob 为空或 Pillow 解码失败 → FAIL；图片占位符未填充 → FAIL。
图片质量（v1.22.0）：按 crop 后的有效像素 ÷ 显示英寸算有效 DPI，<100 WARN；
显示宽高比与 crop 后源图宽高比偏差 >2% WARN（疑似非等比拉伸）。只 WARN 不 FAIL：
模糊/变形是质量判断不是文件损坏。100 DPI 是报警值，pitfalls §8 的 150 DPI
是制作建议值——低于建议但 ≥100 不报警，避免把「够用但不富余」刷成黄。
溢出为启发式估算（按字宽≈字号、CJK 全宽计），抓明显塞爆，最终以渲染目检为准。
"""
import sys, math, io, re
from pptx import Presentation
from pptx.util import Emu
from pptx.oxml.ns import qn
from pptx.enum.shapes import MSO_SHAPE_TYPE

RESIDUE = ["click to add", "单击此处", "点击添加", "lorem ipsum"]
EMU_W, EMU_H = 12192000, 6858000  # 13.333" x 7.5"

FONT_FLOOR_PT = 12     # 脚注下限：低于此值 FAIL
BODY_MIN_PT = 18       # 正文下限：正文型段落低于此值 WARN
BODY_MIN_CHARS = 40    # 判定「正文型段落」的最小字数

# 与 deck_lib.THEMES 各预设的 palette 同步（十六进制大写）。
# default 集与 v1.2.0 的 PALETTE_HEX 逐一相同（deep/on_deep/on_deep_dim 与
# primary/bg/line 同值，去重后不变），旧 deck 校验结果不受影响。
THEME_HEX = {
    "default": {
        "FAFAF7", "1A1A1A", "1B2A4A", "2E7D6B",
        "E8833A", "6B7280", "D8D8D2", "FFFFFF", "CE621F",
    },
    "inkblue-windows": {
        "FFFFFF", "1F2328", "0F4C81", "2E75B6",
        "ED7D31", "595959", "D0D7E3", "F2F5F9", "CE621F",
    },
    "dark": {
        "15171C", "EDEEF0", "8FB4DE", "4CC2A8",
        "F0954A", "9AA3AD", "33383F", "1E222A",
        "0C0E11", "8A919C",
    },
}


def has_cjk(t):
    return any('一' <= c <= '鿿' for c in t)


# ---------- group 子形状坐标变换（v1.26.0，探针结论见 pitfalls §17） ----------
# python-pptx 返回的 group 子形状 left/top/width/height 是子坐标系
# （chOff/chExt 空间）的值，不是画布绝对坐标；group 未缩放且
# chOff==off 时两者恰好相等，掩盖了这一点。画布坐标换算：
#   x_canvas = off_x + (x_child - chOff_x) * ext_cx / chExt_cx
# flipH/flipV 在 ext 矩形内镜像，rot 绕 ext 矩形中心旋转（顺时针，
# 单位 60000 分之一度）。嵌套 group 逐层复合。用仿射变换
# (a, b, c, d, e, f)：X = a*x + b*y + e，Y = c*x + d*y + f（EMU）。

_IDENTITY = (1.0, 0.0, 0.0, 1.0, 0.0, 0.0)


def _compose(outer, inner):
    """outer ∘ inner：先 inner 后 outer。"""
    a1, b1, c1, d1, e1, f1 = outer
    a2, b2, c2, d2, e2, f2 = inner
    return (a1 * a2 + b1 * c2, a1 * b2 + b1 * d2,
            c1 * a2 + d1 * c2, c1 * b2 + d1 * d2,
            a1 * e2 + b1 * f2 + e1, c1 * e2 + d1 * f2 + f1)


def _group_child_transform(shape):
    """group 形状子坐标系 → 父坐标系的仿射变换。xfrm 缺失/异常时退回
    恒等变换（宁可按子坐标查，也不让检查器崩在外来 deck 上）。"""
    try:
        xfrm = shape._element.find(qn("p:grpSpPr")).find(qn("a:xfrm"))
        off, ext = xfrm.find(qn("a:off")), xfrm.find(qn("a:ext"))
        choff, chext = xfrm.find(qn("a:chOff")), xfrm.find(qn("a:chExt"))
        off_x, off_y = int(off.get("x")), int(off.get("y"))
        ext_cx, ext_cy = int(ext.get("cx")), int(ext.get("cy"))
        ch_x, ch_y = int(choff.get("x")), int(choff.get("y"))
        ch_cx, ch_cy = int(chext.get("cx")), int(chext.get("cy"))
    except Exception:
        return _IDENTITY
    sx = ext_cx / ch_cx if ch_cx else 1.0
    sy = ext_cy / ch_cy if ch_cy else 1.0
    flip_h = xfrm.get("flipH") in ("1", "true")
    flip_v = xfrm.get("flipV") in ("1", "true")
    a = -sx if flip_h else sx
    d = -sy if flip_v else sy
    e = off_x + (ext_cx + ch_x * sx if flip_h else -ch_x * sx)
    f = off_y + (ext_cy + ch_y * sy if flip_v else -ch_y * sy)
    local = (a, 0.0, 0.0, d, float(e), float(f))
    rot = xfrm.get("rot")
    if rot:
        theta = math.radians(int(rot) / 60000.0)
        cos_t, sin_t = math.cos(theta), math.sin(theta)
        cx, cy = off_x + ext_cx / 2, off_y + ext_cy / 2
        # 绕 ext 中心顺时针旋转（y 向下坐标系里 [cos -sin; sin cos] 即顺时针）
        rot_t = (cos_t, -sin_t, sin_t, cos_t,
                 cx - cos_t * cx + sin_t * cy,
                 cy - sin_t * cx - cos_t * cy)
        local = _compose(rot_t, local)
    return local


def _iter_shapes_transformed(shapes, transform=_IDENTITY):
    """递归展开 group，逐个产出叶子形状的画布几何：
    (shape, (left, top, right, bottom) 画布包围盒 EMU 或 None,
     显示宽 EMU 或 None, 显示高 EMU 或 None)。
    包围盒由四角变换后取 min/max（翻转/旋转都成立）；显示宽高是
    形状自身宽高乘变换的列范数（旋转不改变图片的实际显示尺寸，
    DPI/拉伸按它判）。形状自身 rot 不计入包围盒（与顶层形状既有
    口径一致）。"""
    for sh in shapes:
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _iter_shapes_transformed(
                sh.shapes, _compose(transform, _group_child_transform(sh)))
            continue
        bbox = disp_w = disp_h = None
        try:
            if None not in (sh.left, sh.top, sh.width, sh.height):
                a, b, c, d, e, f = transform
                corners = [(a * x + b * y + e, c * x + d * y + f)
                           for x in (sh.left, sh.left + sh.width)
                           for y in (sh.top, sh.top + sh.height)]
                bbox = (min(p[0] for p in corners), min(p[1] for p in corners),
                        max(p[0] for p in corners), max(p[1] for p in corners))
                disp_w = sh.width * math.hypot(a, c)
                disp_h = sh.height * math.hypot(b, d)
        except Exception:
            pass
        yield sh, bbox, disp_w, disp_h


def est_overflow(shape, disp_w_in=None, disp_h_in=None):
    """返回估算溢出说明或 None。disp_w_in/disp_h_in 为 group 换算后的
    显示尺寸（v1.26.0）：字号不随 group 缩放（LO 实测，见 pitfalls
    §17），框的显示尺寸变了、字没变，溢出须按显示框判。"""
    tf = shape.text_frame
    w_in = (disp_w_in if disp_w_in is not None
            else shape.width / 914400) - 0.2   # 扣内边距
    h_in = (disp_h_in if disp_h_in is not None
            else shape.height / 914400) - 0.1
    if w_in <= 0 or h_in <= 0:
        return None
    total_h = 0.0
    paras = list(tf.paragraphs)
    for pi, p in enumerate(paras):
        text = "".join(r.text for r in p.runs)
        if not text:
            total_h += 0.12
            continue
        max_size = max([(r.font.size.pt if r.font.size else 18) for r in p.runs] or [18])
        ls = p.line_spacing if isinstance(p.line_spacing, float) else 1.15
        # 宽度逐 run 按各自字号算（混排时不能全按最大字号）
        eff_w = 0.0
        for r in p.runs:
            sz = r.font.size.pt if r.font.size else 18
            cw = sz / 72.0
            eff_w += sum(cw if has_cjk(ch) else cw * 0.55 for ch in r.text)
        lines = max(1, math.ceil(eff_w / w_in))
        total_h += lines * (max_size / 72.0) * 1.22 * ls
        if p.space_after and pi < len(paras) - 1:  # 末段的段后距不需要空间
            total_h += p.space_after.pt / 72.0
    # 短标签框高度多为名义值，文本略超框不构成视觉溢出；只报明显塞爆
    if total_h > h_in * 1.3 and total_h - h_in > 0.25:
        return f"估算文本高 {total_h:.2f}in > 框高 {h_in:.2f}in"
    return None


def rgb_hex(color_format):
    """取实色 RGB 的十六进制串；非 RGB（主题色/未设）返回 None。"""
    try:
        c = color_format.rgb
        return str(c) if c is not None else None
    except Exception:
        return None


def check_text_frame(tf, page, fails, warns, where=""):
    """对一个 text_frame 跑残留 / a:ea / 字号三类检查。"""
    for p in tf.paragraphs:
        sizes = []
        for r in p.runs:
            low = r.text.lower()
            if any(k in low for k in RESIDUE):
                fails.append(f"p{page}: 占位符残留{where}「{r.text[:30]}」")
            if has_cjk(r.text):
                rPr = r._r.find(qn("a:rPr"))
                ea = rPr.find(qn("a:ea")) if rPr is not None else None
                if ea is None or not ea.get("typeface"):
                    warns.append(f"p{page}: 中文 run 未设 a:ea 东亚字体{where}「{r.text[:12]}」")
            if r.font.size is not None:
                sz = r.font.size.pt
                sizes.append(sz)
                if sz < FONT_FLOOR_PT:
                    fails.append(
                        f"p{page}: 字号 {sz:g}pt 低于下限 {FONT_FLOOR_PT}pt{where}「{r.text[:12]}」")
        text_len = sum(len(r.text) for r in p.runs)
        if sizes and text_len >= BODY_MIN_CHARS and max(sizes) < BODY_MIN_PT:
            warns.append(
                f"p{page}: 正文型段落（{text_len} 字）最大字号 {max(sizes):g}pt "
                f"低于正文下限 {BODY_MIN_PT}pt{where}")


def collect_colors(shape, page, warns, seen, palette_hex):
    """递归收集形状的填充/线条/字体实色，主题色板外 → WARN（按页+色去重）。"""
    def note(hexv, what):
        if hexv and hexv not in palette_hex and (page, hexv) not in seen:
            seen.add((page, hexv))
            warns.append(f"p{page}: 调色板外颜色 #{hexv}（{what}，"
                         f"id {shape.shape_id}）")

    if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
        for sub in shape.shapes:
            collect_colors(sub, page, warns, seen, palette_hex)
        return
    try:
        if shape.fill is not None and shape.fill.type is not None and int(shape.fill.type) == 1:
            note(rgb_hex(shape.fill.fore_color), "填充")
    except Exception:
        pass
    try:
        if shape.line is not None:
            note(rgb_hex(shape.line.color), "线条")
    except Exception:
        pass
    if getattr(shape, "has_text_frame", False):
        for p in shape.text_frame.paragraphs:
            for r in p.runs:
                try:
                    note(rgb_hex(r.font.color), "字体")
                except Exception:
                    pass
    if getattr(shape, "has_table", False) and shape.has_table:
        for row in shape.table.rows:
            for cell in row.cells:
                try:
                    if int(cell.fill.type) == 1:
                        note(rgb_hex(cell.fill.fore_color), "表格填充")
                except Exception:
                    pass
    if getattr(shape, "has_chart", False) and shape.has_chart:
        for ser in shape.chart.series:
            try:
                if int(ser.format.fill.type) == 1:
                    note(rgb_hex(ser.format.fill.fore_color), "图表系列")
            except Exception:
                pass


PICTURE_MIN_DPI = 100        # 有效 DPI 报警值（制作建议 150，见 pitfalls §8）
PICTURE_ASPECT_TOL = 0.02    # 显示比 vs crop 后源图比偏差 >2% 视为疑似拉伸


def picture_quality_issues(px_w, px_h, crop_l, crop_r, crop_t, crop_b,
                           disp_w_in, disp_h_in):
    """图片有效 DPI / 非等比拉伸判定（v1.22.0）：返回 WARN 文本列表（不带页码）。

    有效像素 = 源图像素 × (1 - 对边 crop 之和)：add_image_cover 把图裁进框时
    显示的只是 srcRect 区域，按整图像素算 DPI 会高估、按整图宽高比算拉伸会
    把正常裁切误报成变形——crop 必须计入，这是本函数的核心口径。
    有效 DPI 取横/纵两向较小者（糊的那一向决定观感）。显示尺寸或有效像素
    非正（极端 crop）时返回空，不猜。
    """
    eff_w = px_w * (1 - crop_l - crop_r)
    eff_h = px_h * (1 - crop_t - crop_b)
    if eff_w <= 0 or eff_h <= 0 or disp_w_in <= 0 or disp_h_in <= 0:
        return []
    issues = []
    dpi = min(eff_w / disp_w_in, eff_h / disp_h_in)
    if dpi < PICTURE_MIN_DPI:
        issues.append(
            f"图片有效 DPI {dpi:.0f} < {PICTURE_MIN_DPI}（crop 后有效像素 "
            f"{eff_w:.0f}×{eff_h:.0f} 显示于 {disp_w_in:.2f}×{disp_h_in:.2f}in，"
            "投影会糊——换高清图或缩小显示，制作建议 ≥150 DPI，见 pitfalls §8）")
    disp_ratio = disp_w_in / disp_h_in
    src_ratio = eff_w / eff_h
    dev = abs(disp_ratio / src_ratio - 1)
    if dev > PICTURE_ASPECT_TOL:
        issues.append(
            f"图片疑似非等比拉伸：显示宽高比 {disp_ratio:.3f} 与 crop 后源图比 "
            f"{src_ratio:.3f} 偏差 {dev * 100:.1f}% > {PICTURE_ASPECT_TOL * 100:.0f}%"
            "（只给一个维度等比缩放、需要填框走 add_image_cover 裁切）")
    return issues


def check_picture(shape, page, fails, warns=None,
                  disp_w_in=None, disp_h_in=None):
    """图片形状：blob 空/解码失败 → FAIL；图片占位符未填充 → FAIL；
    有效 DPI <100 / 宽高比偏差 >2% → WARN（v1.22.0，warns 为空时不查质量）。
    disp_w_in/disp_h_in 为 group 换算后的显示尺寸（v1.26.0）：缩放
    group 内图片的 width/height 是子坐标系值，按它判 DPI 会系统性
    错判（探针：2×/0.5× 缩放下真实显示 4×1in、子坐标报 2×2in）。"""
    if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
        try:
            blob = shape.image.blob
        except Exception:
            fails.append(f"p{page}: 图片无法读取 image part（id {shape.shape_id}）")
            return
        if not blob:
            fails.append(f"p{page}: 图片数据为空（id {shape.shape_id}）")
            return
        try:
            from PIL import Image
            Image.open(io.BytesIO(blob)).verify()
            px_w, px_h = Image.open(io.BytesIO(blob)).size
        except Exception as e:
            fails.append(f"p{page}: 图片已损坏，解码失败（id {shape.shape_id}）: {e}")
            return
        w_in = disp_w_in if disp_w_in is not None else \
            (shape.width / 914400 if shape.width else None)
        h_in = disp_h_in if disp_h_in is not None else \
            (shape.height / 914400 if shape.height else None)
        if warns is not None and w_in and h_in:
            for issue in picture_quality_issues(
                    px_w, px_h,
                    shape.crop_left or 0, shape.crop_right or 0,
                    shape.crop_top or 0, shape.crop_bottom or 0,
                    w_in, h_in):
                warns.append(f"p{page}: {issue}（id {shape.shape_id}）")
    elif shape.shape_type == MSO_SHAPE_TYPE.PLACEHOLDER:
        ph = shape._element.find(qn("p:nvPr"))
        ph_el = shape._element.find(f".//{qn('p:ph')}")
        if ph_el is not None and ph_el.get("type") == "pic":
            fails.append(f"p{page}: 图片占位符未填充（id {shape.shape_id}）")


_FILENAME_DESCR = re.compile(
    r"^[^/\\]+\.(png|jpe?g|gif|bmp|webp|svg|tiff?|emf|wmf)$", re.I)


def alt_coverage(prs):
    """alt 覆盖统计（v1.24.0）：图片 + 图表形状中 cNvPr/@descr 非空的
    个数 / 总数。只统计不报警——旧 deck 无 alt 不该一夜全黄，覆盖行
    让缺口可见即可（同备注覆盖口径，但备注缺失给 WARN、alt 不给：
    装饰图本可无 alt，检查器无从区分）。
    文件名式 descr 不算覆盖：python-pptx add_picture 默认把源文件名
    写进 descr（如 "alt.png"），读屏念文件名等于没写，PowerPoint
    无障碍检查器同样不认。"""
    covered = total = 0
    for slide in prs.slides:
        for shape in _iter_shapes(slide.shapes):
            if shape.shape_type != MSO_SHAPE_TYPE.PICTURE and \
                    not getattr(shape, "has_chart", False):
                continue
            total += 1
            for el in shape._element.iter():
                if el.tag == qn("p:cNvPr"):
                    descr = (el.get("descr") or "").strip()
                    if descr and not _FILENAME_DESCR.match(descr):
                        covered += 1
                    break
    return covered, total


# 转场（v1.6.0）：ECMA-376 CT_SlideTransition 的合法子元素与属性枚举。
TRANSITION_CHILDREN = {
    "blinds", "checker", "circle", "comb", "cover", "cut", "dissolve",
    "fade", "flashOnce", "newsflash", "plus", "pull", "push",
    "random", "randomBar", "split", "strips", "wedge", "wheel", "wipe", "zoom",
}
TRANSITION_DIRS = {"l", "r", "u", "d", "lu", "ld", "ru", "rd"}
TRANSITION_SPDS = {"slow", "med", "fast"}
_SLIDE_CHILD_ORDER = {"cSld": 0, "clrMapOvr": 1, "transition": 2, "timing": 3, "extLst": 4}


def check_transition(slide, page, fails):
    """有 p:transition 时验三件事：元素位置序、恰好一个合法子元素、属性枚举合法。
    无转场不报错（转场是可选叠加）。结构非法 → FAIL：位置插错 PowerPoint 会判损坏。"""
    sld = slide._element
    trans = sld.find(qn("p:transition"))
    if trans is None:
        return
    ranks = [_SLIDE_CHILD_ORDER[c.tag.split("}")[-1]] for c in sld
             if c.tag.split("}")[-1] in _SLIDE_CHILD_ORDER]
    if ranks != sorted(ranks):
        fails.append(f"p{page}: p:transition 位置错误（须在 cSld/clrMapOvr 之后、timing/extLst 之前）")
    children = list(trans)
    if len(children) != 1:
        fails.append(f"p{page}: p:transition 应有恰好 1 个子元素，实际 {len(children)}")
        return
    child = children[0]
    kind = child.tag.split("}")[-1]
    if kind not in TRANSITION_CHILDREN:
        fails.append(f"p{page}: 未知转场子元素 p:{kind}")
    d = child.get("dir")
    if d is not None and d not in TRANSITION_DIRS:
        fails.append(f"p{page}: 转场 dir={d!r} 不合法")
    spd = trans.get("spd")
    if spd is not None and spd not in TRANSITION_SPDS:
        fails.append(f"p{page}: 转场 spd={spd!r} 不合法")
    dur = trans.get("dur")
    if dur is not None and (not dur.isdigit() or int(dur) <= 0):
        fails.append(f"p{page}: 转场 dur={dur!r} 不是正整数毫秒")


# 动画 timing（v1.19.0 spike 后落的检查器面，结论见 pitfalls §14）：
# ECMA-376 CT_SlideTiming 的结构硬约束。只验结构、不验放映效果——
# 动画是放映期行为，静态导出看不到，本机也无 PowerPoint。
TIMING_PRESET_CLASSES = {"entr", "emph", "exit", "path"}
TIMING_NODE_TYPES = {
    "tmRoot", "mainSeq", "interactiveSeq", "clickPar", "withPar",
    "afterPar", "clickEffect", "withEffect", "afterEffect",
}
# 已实测进入 preset 的 presetID -> animEffect filter 配对（v1.30.0）：
# fade=10 须带且只带 filter=fade；appear=1 无 filter（只有 set 置可见）。
# 只判这两档已知配对——未知 presetID 只验结构不判配对，外来 deck 用了
# 我们没实测的 preset 不误杀（pitfalls §14 扩档纪律）。
TIMING_KNOWN_ENTR_FILTERS = {10: "fade", 1: None}


def check_timing(slide, page, fails):
    """有 p:timing 时验：位置序、tnLst 唯一、cTn id 正整数且不重复、
    dur 为 indefinite 或正整数毫秒、presetClass/nodeType 枚举合法、
    spTgt 指向本页存在的形状。返回 preset 效果数；无动画返回 0 不报错。
    结构非法 → FAIL：id 重复/指向悬空 PowerPoint 会丢动画甚至判损坏。"""
    sld = slide._element
    timing = sld.find(qn("p:timing"))
    if timing is None:
        return 0
    ranks = [_SLIDE_CHILD_ORDER[c.tag.split("}")[-1]] for c in sld
             if c.tag.split("}")[-1] in _SLIDE_CHILD_ORDER]
    if ranks != sorted(ranks):
        fails.append(f"p{page}: p:timing 位置错误（须在 transition 之后、extLst 之前）")
    tn_lsts = timing.findall(qn("p:tnLst"))
    if len(tn_lsts) != 1:
        fails.append(f"p{page}: p:timing 应有恰好 1 个 p:tnLst，实际 {len(tn_lsts)}")
        return 0
    shape_ids = {sh.shape_id for sh in slide.shapes}
    shape_ids |= {sh.shape_id for sh in _iter_shapes(slide.shapes)}
    seen_ids, effects = set(), 0
    for ctn in timing.iter(qn("p:cTn")):
        cid = ctn.get("id")
        if cid is None or not cid.isdigit() or int(cid) <= 0:
            fails.append(f"p{page}: p:cTn id={cid!r} 不是正整数")
        elif cid in seen_ids:
            fails.append(f"p{page}: p:cTn id={cid} 重复（时间轴节点 id 须页内唯一）")
        else:
            seen_ids.add(cid)
        dur = ctn.get("dur")
        if dur is not None and dur != "indefinite" and \
                (not dur.isdigit() or int(dur) <= 0):
            fails.append(f"p{page}: p:cTn dur={dur!r} 不是 indefinite 或正整数毫秒")
        node_type = ctn.get("nodeType")
        if node_type is not None and node_type not in TIMING_NODE_TYPES:
            fails.append(f"p{page}: p:cTn nodeType={node_type!r} 不合法")
        preset_class = ctn.get("presetClass")
        if preset_class is not None:
            effects += 1
            if preset_class not in TIMING_PRESET_CLASSES:
                fails.append(f"p{page}: presetClass={preset_class!r} 不合法")
            preset_id = ctn.get("presetID")
            if preset_id is None or not preset_id.isdigit() or int(preset_id) <= 0:
                fails.append(f"p{page}: presetID={preset_id!r} 不是正整数")
            elif preset_class == "entr" and \
                    int(preset_id) in TIMING_KNOWN_ENTR_FILTERS:
                # 已知档配对：子树 animEffect filter 须与实测配对一致，
                # 配错（fade 带 wipe、appear 带 filter、fade 缺 filter）
                # 放映期效果与 preset 名义不符，FAIL。
                expected = TIMING_KNOWN_ENTR_FILTERS[int(preset_id)]
                filters = [e.get("filter")
                           for e in ctn.iter(qn("p:animEffect"))]
                want = [] if expected is None else [expected]
                if filters != want:
                    fails.append(
                        f"p{page}: presetID={preset_id} 的 animEffect "
                        f"filter={filters} 与已知配对 {want} 不符")
    for sp_tgt in timing.iter(qn("p:spTgt")):
        spid = sp_tgt.get("spid")
        if spid is None or not spid.isdigit() or int(spid) not in shape_ids:
            fails.append(f"p{page}: p:spTgt spid={spid!r} 不指向本页任何形状")
    for eff in timing.iter(qn("p:animEffect")):
        trans = eff.get("transition")
        if trans is not None and trans not in ("in", "out"):
            fails.append(f"p{page}: animEffect transition={trans!r} 不合法")
    # 触发档组合（v1.23.0）：mainSeq 每个点击步内首个 preset 须是
    # clickEffect——with/after 打头是悬空档（无前置效果可挂）；步内其后
    # 不许再出现 clickEffect（点击触发须新开点击步）。preset 的
    # nodeType 只许三档（缺省不判，外来 deck 可能不写）。
    for ctn in timing.iter(qn("p:cTn")):
        if ctn.get("nodeType") != "mainSeq":
            continue
        seq_children = ctn.find(qn("p:childTnLst"))
        if seq_children is None:
            continue
        for step in seq_children:
            if step.tag != qn("p:par"):
                continue
            presets = [c for c in step.iter(qn("p:cTn"))
                       if c.get("presetClass")]
            for i, preset in enumerate(presets):
                nt = preset.get("nodeType")
                if nt is not None and nt not in (
                        "clickEffect", "withEffect", "afterEffect"):
                    fails.append(f"p{page}: preset nodeType={nt!r} 不是"
                                 " click/with/afterEffect 三档之一")
                elif i == 0 and nt in ("withEffect", "afterEffect"):
                    fails.append(f"p{page}: 点击步首个效果 nodeType={nt} "
                                 "悬空（with/after 须有前置效果）")
                elif i > 0 and nt == "clickEffect":
                    fails.append(f"p{page}: 同一点击步内出现第二个 "
                                 "clickEffect（点击触发须新开点击步）")
    return effects


# 链接（v1.25.0 内部跳转 + v1.27.0 外部链接）：a:hlinkClick 挂在 run 的
# rPr 或形状 cNvPr 下。内部跳转 = action="ppaction://hlinksldjump" +
# r:id 指向目标 slide part 的 rel；外部链接 = 无 action + r:id 指向
# external rel，target 只许 http/https/mailto（javascript:/file:/本地
# 路径混进交付 deck 是安全与观感双问题，生成面 add_link 已拦，检查器
# 对外来 deck 同样 FAIL）。只验结构可解析性，不验目标页/URL 内容对不对
# （那是作者的事）。
_SLIDE_CONTENT_TYPE = \
    "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"
_LINK_SCHEMES = ("http", "https", "mailto")


def check_links(slide, page, fails):
    """验本页全部 a:hlinkClick：r:id 若有须在本页 rels 里解析得到
    （悬空 → FAIL，PowerPoint 点了没反应或判损坏）；action 若有须是
    ppaction:// 形式（其它写法 → FAIL）；内部跳转
    （ppaction://hlinksldjump）必须带 r:id 且目标 part 是 slide
    （指到版式/图片等非 slide part → FAIL）；r:id 指向 external rel
    时 target scheme 须是 http/https/mailto（其余 → FAIL）；无 r:id
    又无 action 是死链接 → FAIL。其余 ppaction 值（hlinkshowjump 等
    外来 deck 的合法动作）只验 r:id 可解析、不判非法。
    返回 (hlinkClick 总数, 内部跳转数, 外部链接数)；无链接 (0, 0, 0)。"""
    total = jumps = external = 0
    for el in slide._element.iter(qn("a:hlinkClick")):
        total += 1
        action = el.get("action")
        r_id = el.get(qn("r:id"))
        if action is not None and not action.startswith("ppaction://"):
            fails.append(f"p{page}: hlinkClick action={action!r} 非法"
                         "（须为 ppaction:// 形式或缺省）")
        rel = None
        if r_id is not None:
            if r_id not in slide.part.rels:
                fails.append(f"p{page}: hlinkClick r:id={r_id} 悬空"
                             "（本页 rels 里无此关系）")
            else:
                rel = slide.part.rels[r_id]
        elif action is None:
            fails.append(f"p{page}: hlinkClick 缺 r:id 且无 action"
                         "（死链接）")
        if rel is not None and rel.is_external:
            external += 1
            target = rel.target_ref or ""
            scheme = target.partition(":")[0].lower()
            if scheme not in _LINK_SCHEMES:
                fails.append(f"p{page}: 外部链接 target={target!r} 非法"
                             "（只许 http/https/mailto）")
        if action == "ppaction://hlinksldjump":
            jumps += 1
            if r_id is None:
                fails.append(f"p{page}: 内部跳转 hlinkClick 缺 r:id"
                             "（无目标页）")
            elif rel is not None and (rel.is_external or
                                      rel.target_part.content_type
                                      != _SLIDE_CONTENT_TYPE):
                fails.append(f"p{page}: 内部跳转 r:id={r_id} 目标不是"
                             " slide part")
    return total, jumps, external


# ---------- 文本对比度（v1.29.0） ----------
# WCAG 2.x 相对亮度对比度。阈值：普通字 4.5:1，大字（≥18pt，或
# ≥14pt 且粗体）3:1。只 WARN 不 FAIL：低对比是可读性判断不是文件
# 损坏（同图片 DPI 口径）。
# 底色判定宁漏报不误报——只查能确定的情形：
#   1. 形状自身实色填充（a:solidFill/a:srgbClr 无 alpha）；
#   2. 文字框无填充时，z 序在其下方、包围盒完整包含文字框的最近
#      一层不透明形状（卡面/栏头这类垫底矩形——只看页背景会把
#      「bg 色字压 accent 栏头」误判成 bg 压 bg）；
#   3. 无垫底形状时页背景：slide → layout → master 的 p:bg 实色。
# 以下一律跳过不猜：垫底是图片/图表/表格/渐变/图案/半透明（alpha
# <100%）/主题色（schemeClr 未解析）、垫底形状只与文字框部分重叠
# （底色不单一）、run 字色非显式 srgbClr、表格单元格无显式填充
# （表格样式决定底色）。字号未显式时只按大字线 3:1 判（低于它
# 无论字号都不过）；14–18pt 且粗体未显式时同理。
CONTRAST_MIN_NORMAL = 4.5
CONTRAST_MIN_LARGE = 3.0
CONTRAST_LARGE_PT = 18
CONTRAST_LARGE_BOLD_PT = 14
_CONTRAST_TOL = 10000  # EMU ≈0.011in，包含/重叠判定的舍入容差


def relative_luminance(hexv):
    """WCAG 相对亮度：sRGB 通道线性化后按 0.2126/0.7152/0.0722 加权。"""
    def lin(c):
        c = c / 255.0
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
    r, g, b = (int(hexv[i:i + 2], 16) for i in (0, 2, 4))
    return 0.2126 * lin(r) + 0.7152 * lin(g) + 0.0722 * lin(b)


def contrast_ratio(fg_hex, bg_hex):
    """两实色（RRGGBB 十六进制）的 WCAG 对比度，1:1（同色）到 21:1（黑白）。"""
    lf, lb = relative_luminance(fg_hex), relative_luminance(bg_hex)
    hi, lo = max(lf, lb), min(lf, lb)
    return (hi + 0.05) / (lo + 0.05)


def _srgb_hex_no_alpha(clr_parent):
    """a:solidFill 元素 → RRGGBB；非 srgbClr 或带 alpha<100% 返回 None。"""
    if clr_parent is None:
        return None
    srgb = clr_parent.find(qn("a:srgbClr"))
    if srgb is None or not srgb.get("val"):
        return None
    alpha = srgb.find(qn("a:alpha"))
    if alpha is not None:
        try:
            if int(alpha.get("val")) < 100000:
                return None
        except (TypeError, ValueError):
            return None
    return srgb.get("val").upper()


def _fill_state(sp_pr):
    """spPr 的填充状态：("solid", hex) / ("none", None) / ("unknown", None)。
    无填充元素时看 a:style 的 fillRef——idx>0 表示填充来自形状样式
    矩阵（主题决定），判 unknown 不猜；无 style 或 idx=0 为 none。"""
    if sp_pr is None:
        return "unknown", None
    for child in sp_pr:
        tag = child.tag.split("}")[-1]
        if tag == "solidFill":
            hexv = _srgb_hex_no_alpha(child)
            return ("solid", hexv) if hexv else ("unknown", None)
        if tag == "noFill":
            return "none", None
        if tag in ("gradFill", "blipFill", "pattFill", "grpFill"):
            return "unknown", None
    return "none", None


def _shape_fill_state(shape):
    """形状填充状态（同 _fill_state 三档）。图片/图表/表格是
    不透明但底色不可知 → unknown；连接线不是面，不作垫底。"""
    if shape.shape_type == MSO_SHAPE_TYPE.PICTURE or \
            getattr(shape, "has_chart", False) or \
            getattr(shape, "has_table", False):
        return "unknown", None
    if shape.shape_type == MSO_SHAPE_TYPE.LINE:
        return "none", None
    el = shape._element
    state, hexv = _fill_state(el.find(qn("p:spPr")))
    if state == "none":
        style = el.find(qn("p:style"))
        if style is not None:
            fill_ref = style.find(qn("a:fillRef"))
            if fill_ref is not None and fill_ref.get("idx") not in (None, "0"):
                return "unknown", None
    return state, hexv


def _bg_hex_of(element):
    """cSld/p:bg 的实色背景：返回 (有无 p:bg, hex 或 None)。
    有 p:bg 但非实色 srgb（渐变/图片/主题色引用）→ (True, None)，
    表示背景被这一层定死但不可知，不再往上层找。"""
    csld = element.find(qn("p:cSld"))
    bg = csld.find(qn("p:bg")) if csld is not None else None
    if bg is None:
        return False, None
    bg_pr = bg.find(qn("p:bgPr"))
    if bg_pr is not None:
        return True, _srgb_hex_no_alpha(bg_pr.find(qn("a:solidFill")))
    return True, None


def _page_bg_hex(slide):
    """页背景实色：slide → layout → master 逐层找 p:bg；
    任一层有 p:bg 即以该层为准（不可知则返回 None 跳过）；
    三层都无 p:bg 也返回 None——渲染器默认白底只是惯例，不猜。"""
    for element in (slide._element, slide.slide_layout._element,
                    slide.slide_layout.slide_master._element):
        has_bg, hexv = _bg_hex_of(element)
        if has_bg:
            return hexv
    return None


def _run_fg_hex(run):
    """run 显式字色 RRGGBB；未设/主题色/带 alpha 返回 None（跳过）。"""
    r_pr = run._r.find(qn("a:rPr"))
    if r_pr is None:
        return None
    return _srgb_hex_no_alpha(r_pr.find(qn("a:solidFill")))


def _contrast_threshold(size_pt, bold):
    """该 run 的对比度阈值。大字（≥18pt，或 ≥14pt 粗体）3:1，
    其余 4.5:1；字号未显式、或 14–18pt 粗体未显式时只能确定
    「低于 3:1 必不过」，按 3:1 判，宁漏报不误报。"""
    if size_pt is None:
        return CONTRAST_MIN_LARGE
    if size_pt >= CONTRAST_LARGE_PT:
        return CONTRAST_MIN_LARGE
    if size_pt >= CONTRAST_LARGE_BOLD_PT:
        if bold is True:
            return CONTRAST_MIN_LARGE
        if bold is None:
            return CONTRAST_MIN_LARGE
    return CONTRAST_MIN_NORMAL


def _text_bg_hex(shape, bbox, flat, idx, page_bg):
    """文字形状的实际底色 hex，判不准返回 None。
    flat 为本页 (shape, bbox, ...) 的 z 序列表，idx 为本形状位置。"""
    state, hexv = _shape_fill_state(shape)
    if state == "solid":
        return hexv
    if state == "unknown" or bbox is None:
        return None
    tol = _CONTRAST_TOL
    for below, bb, _w, _h in reversed(flat[:idx]):
        if bb is None:
            continue
        b_state, b_hex = _shape_fill_state(below)
        if b_state == "none":
            continue
        contains = (bb[0] <= bbox[0] + tol and bb[1] <= bbox[1] + tol
                    and bb[2] >= bbox[2] - tol and bb[3] >= bbox[3] - tol)
        if contains:
            return b_hex if b_state == "solid" else None
        overlap_w = min(bb[2], bbox[2]) - max(bb[0], bbox[0])
        overlap_h = min(bb[3], bbox[3]) - max(bb[1], bbox[1])
        if overlap_w > tol and overlap_h > tol:
            return None  # 部分重叠：底色不单一，不猜
    return page_bg


def check_contrast(slide, page, warns, seen):
    """文本对比度检查（v1.29.0）：命中 WARN 报实测比值与页码，
    按（页，字色，底色，阈值）去重——同一组合一页只报一次。
    表格单元格只查显式实色填充的格；图表内部文字不在本检查面
    （刻度/标签色由 deck_lib 主题保证，实测表见 design-spec）。"""
    flat = list(_iter_shapes_transformed(slide.shapes))
    page_bg = _page_bg_hex(slide)

    def judge(tf, bg_hex, where):
        if bg_hex is None:
            return
        for p in tf.paragraphs:
            for r in p.runs:
                if not r.text.strip():
                    continue
                fg = _run_fg_hex(r)
                if fg is None:
                    continue
                size = r.font.size.pt if r.font.size else None
                thr = _contrast_threshold(size, r.font.bold)
                ratio = contrast_ratio(fg, bg_hex)
                if ratio >= thr:
                    continue
                key = (page, fg, bg_hex, thr)
                if key in seen:
                    continue
                seen.add(key)
                size_desc = (f"{size:g}pt" if size else "字号未显式") + \
                    ("粗体" if r.font.bold else "")
                warns.append(
                    f"p{page}: 文本对比度 {ratio:.2f}:1 < {thr:g}:1"
                    f"（#{fg} on #{bg_hex}，{size_desc}「{r.text[:12]}」"
                    f"{where}；WCAG 大字线 3:1 / 普通字线 4.5:1）")

    for idx, (shape, bbox, _w, _h) in enumerate(flat):
        where = f"（id {shape.shape_id}）"
        if getattr(shape, "has_table", False) and shape.has_table:
            for row in shape.table.rows:
                for cell in row.cells:
                    tc_pr = cell._tc.find(qn("a:tcPr"))
                    state, hexv = _fill_state(tc_pr)
                    if state == "solid":
                        judge(cell.text_frame, hexv, f"·表格{where}")
            continue
        if not getattr(shape, "has_text_frame", False):
            continue
        judge(shape.text_frame,
              _text_bg_hex(shape, bbox, flat, idx, page_bg), where)


# ---------- 文本框重叠（v1.32.0） ----------
# 重叠是渲染目检头号硬伤，但密度检查用包围盒并集——两个文本框互相
# 压字占用率反而更低，机器面此前全盲。本检查只判同页两个都带非空
# 文本的形状（文本框/带字 autoshape/非空表格）的画布包围盒交叠：
# 交叠面积 > 较小框面积的 30% → WARN（只 WARN 不 FAIL：名义框交叠
# 不等于字形相压，最终以渲染目检为准）。
# 阈值标定（2027-01-01 三主题 × 25 页全版式 deck 实测，版式几何与
# 主题无关、三主题数值逐项相同）：合法版式的名义框交叠最大 25%
# （cover 标题框 1.6in 高、副题在其下 1.45in 处起，交叠占副题框
# 25%，54pt 字形实际只占上半框、不压副题）；其余依次为 quote_page
# 大引号压引文框 20%、big_number size=150 数字框压说明框 16%、
# timeline 6 节点两端标签框互压 11%（居中文字、字形不碰）、toc
# 条目标题/说明 8%、header kicker/标题 6.7%。30% = 合法最大值
# 25% + 5pt 余量；同尺寸标题框错开半个框高（50%）、小标签整框
# 落进大文本框（100%）都命中。≤30% 的名义交叠不报——含字形已
# 相压但框垫得厚的情形，这是本口径的已知漏报面，目检兜底。
# 刻意叠放面靠结构规则排除、不设形状名白名单：VS 圆标压卡片、
# image_full 标题压半透明标题条与全幅图、卡片文字压卡面、栏头
# 文字压栏头矩形——被压的都是无字形状（矩形/图片），不在双文本
# 判定面内，实测全版式 deck 这些面零命中。图表框不算带文本形状
# （内部刻度/标签不在形状层，标注框压图表是常见自觉做法）；
# 表格算（单元格是真文本，标题压表格须报）。group 子形状走
# _iter_shapes_transformed 的仿射变换几何（§17），与越界/密度同源。
TEXT_OVERLAP_MAX_RATIO = 0.30


def overlap_ratio(bbox_a, bbox_b):
    """两包围盒交叠面积 / 较小框面积（0–1）；相邻/相切为 0，
    小框整框落进大框为 1。任一框面积非正返回 0，不猜。"""
    iw = min(bbox_a[2], bbox_b[2]) - max(bbox_a[0], bbox_b[0])
    ih = min(bbox_a[3], bbox_b[3]) - max(bbox_a[1], bbox_b[1])
    if iw <= 0 or ih <= 0:
        return 0.0
    area_a = (bbox_a[2] - bbox_a[0]) * (bbox_a[3] - bbox_a[1])
    area_b = (bbox_b[2] - bbox_b[0]) * (bbox_b[3] - bbox_b[1])
    smaller = min(area_a, area_b)
    if smaller <= 0:
        return 0.0
    return iw * ih / smaller


def _shape_text_snippet(shape):
    """形状的非空文本首段（截断供报告）；无文本返回空串。
    表格取首个非空单元格。"""
    if getattr(shape, "has_table", False) and shape.has_table:
        for row in shape.table.rows:
            for cell in row.cells:
                text = cell.text_frame.text.strip()
                if text:
                    return text[:14]
        return ""
    if getattr(shape, "has_text_frame", False):
        return shape.text_frame.text.strip()[:14]
    return ""


def check_text_overlap(slide, page, warns):
    """文本框重叠检查（v1.32.0）：同页双文本形状包围盒交叠
    >较小框 30% → WARN 报页码+两形状 id+交叠占比。"""
    flat = []
    for shape, bbox, _w, _h in _iter_shapes_transformed(slide.shapes):
        if bbox is None:
            continue
        snippet = _shape_text_snippet(shape)
        if snippet:
            flat.append((shape, bbox, snippet))
    for i in range(len(flat)):
        for j in range(i + 1, len(flat)):
            shape_a, bbox_a, text_a = flat[i]
            shape_b, bbox_b, text_b = flat[j]
            ratio = overlap_ratio(bbox_a, bbox_b)
            if ratio > TEXT_OVERLAP_MAX_RATIO:
                warns.append(
                    f"p{page}: 文本框重叠 id {shape_a.shape_id}「{text_a}」与 "
                    f"id {shape_b.shape_id}「{text_b}」交叠占较小框 "
                    f"{ratio * 100:.0f}% > {TEXT_OVERLAP_MAX_RATIO * 100:.0f}%"
                    "（两处文字可能互压——挪开或缩框，渲染目检确认字形）")

def check_charts(slide, page, warns):
    """图表截断轴检查（v1.28.0）：柱/条形图值轴下限 >0 → WARN。

    条长编码数值，下限不为 0 时条长比不再等于数值比，差距被视觉
    放大——可以是自觉选择（如只看增量区间），但必须被看见并在
    注解/备注说明，口径见 design-spec。只 WARN 不 FAIL。折线图
    位置编码、下限不为 0 是常规做法，不报。堆积条（BAR_STACKED，
    v1.31.0）条长编码总量、下限 >0 同样误导，chart_type 含 BAR
    的判定天然覆盖，有回归用例钉住。group 内图表同等检查；
    读不出值轴的外来图表跳过不猜。"""
    for shape, _bbox, _w, _h in _iter_shapes_transformed(slide.shapes):
        if not (getattr(shape, "has_chart", False) and shape.has_chart):
            continue
        try:
            chart = shape.chart
            kind = str(chart.chart_type)
            axis_min = chart.value_axis.minimum_scale
        except Exception:
            continue
        if axis_min is None or axis_min <= 0:
            continue
        if "COLUMN" in kind or "BAR" in kind:
            warns.append(
                f"p{page}: 柱/条形图值轴下限 {axis_min:g} > 0（截断轴，"
                "条长比不再等于数值比；须是自觉选择并在注解/备注说明）")


def _find_content_title_geom(slide):
    """find_content_title 的几何版：返回 (shape, 显示宽 in) 或 (None, None)。
    位置/宽度按 group 换算后的画布几何判（v1.26.0），标题在 group 里
    也能找到。"""
    cands = []
    for shape, bbox, disp_w, _disp_h in _iter_shapes_transformed(slide.shapes):
        if not getattr(shape, "has_text_frame", False) or bbox is None:
            continue
        if bbox[1] > 0.85 * 914400 or bbox[0] > 2.2 * 914400:
            continue
        sizes = [r.font.size.pt for p in shape.text_frame.paragraphs
                 for r in p.runs if r.font.size]
        if sizes and max(sizes) >= 28:
            cands.append((bbox[1], shape, disp_w))
    if not cands:
        return None, None
    _top, shape, disp_w = min(cands, key=lambda c: c[0])
    return shape, (disp_w / 914400 if disp_w else None)


def find_content_title(slide):
    """找内容页标题：顶部带（top ≤0.85"）、靠左（left ≤2.2"）、最大字号 ≥28pt
    的文本框里最靠上的一个；无则返回 None。正好覆盖 header() 的锁定位置，
    又避开封面（top 2.3"）、章节页与大数字页（top ≥1.5"）的大字元素。"""
    return _find_content_title_geom(slide)[0]


def check_title_lines(slide, page, warns):
    """标题行数检查（v1.10.0）：内容页标题估算 >2 行 → WARN。

    依据：咨询风 action title 上限两行（genppt/McKinsey 拆解），且 Duarte
    「三秒测试」下两行以上的标题读不完。行数估算与 est_overflow 同口径
    （CJK 全宽、拉丁 0.55 倍字号宽）。只 WARN 不 FAIL：标题长短最终是
    内容判断，机器只负责把可疑的挑出来。
    """
    shape, disp_w_in = _find_content_title_geom(slide)
    if shape is None:
        return
    w_in = (disp_w_in if disp_w_in is not None
            else shape.width / 914400) - 0.2
    if w_in <= 0:
        return
    lines = 0
    for p in shape.text_frame.paragraphs:
        eff_w = 0.0
        for r in p.runs:
            sz = r.font.size.pt if r.font.size else 18
            cw = sz / 72.0
            eff_w += sum(cw if has_cjk(ch) else cw * 0.55 for ch in r.text)
        if eff_w:
            lines += max(1, math.ceil(eff_w / w_in))
    if lines > 2:
        warns.append(f"p{page}: 标题估算 {lines} 行 > 2 行"
                     "（action title 应 ≤2 行，三秒读不完的标题不是结论句）")


# ---------- 标题质量启发式（v1.11.0） ----------

TITLE_MIN_CHARS = 6        # 有效字数 ≤6 视为话题词（不是结论句）
STRUCTURAL_TITLES = {"目录", "大纲", "议程", "附录"}  # 结构页标题不参与质量检查
_TITLE_PUNCT = " ，。！？；：、·—-()（）《》\"\"''「」　 \t\n"
_TITLE_NUMERALS = "一二三四五六七八九十百千万亿两"
# 动词性词（结论句的信号）：变化 / 判断 / 动作 / 认知 / 比较类。
# 词表刻意收窄，宁漏报不误报：不在表里的动词只会漏报，不会把好标题误判。
# 单字动词只收两个：懂（「不懂硬件」类判断句）、是（「X 是 Y」判断句）。
# 其余单字动词（管/排/差/看/选/做/靠/省/赚/花/赢）一律不收——它们都撞
# 名词（管理/安排/差距/看法/选择/做法/可靠/省份/赚钱/花费/赢利），
# 收进来会把话题词放过；示例 deck 的相关标题另有数词或双字动词兜底。
TITLE_VERBS = (
    "提升", "增长", "下降", "降低", "减少", "增加", "翻倍", "翻番", "扩大",
    "缩小", "改变", "改善", "优化", "升级", "加速", "逆转", "反转", "回升",
    "回落", "上涨", "下跌", "决定", "成为", "超过", "低于", "等于", "优于",
    "胜过", "意味着", "表明", "证明", "说明", "反映", "体现", "揭示",
    "实现", "推动", "驱动", "支撑", "达到", "解决", "避免", "防止", "抓住",
    "错过", "告别", "取代", "替代", "颠覆", "重构", "重塑", "打破", "打通",
    "落地", "交付", "完成", "打造", "建立", "搭建", "构建", "形成", "产生",
    "创造", "带来", "导致", "引发", "造成", "影响", "左右", "了解", "知道",
    "认识", "看清", "记住", "学会", "掌握", "避开", "绕过", "跨过", "快于",
    "慢于", "高于", "多于", "少于", "强于", "弱于", "好于", "差于",
    "托管", "对照", "采购", "选型",
    "懂", "是",
)


def title_quality_issue(title):
    """标题质量启发式（v1.11.0）：返回 WARN 文本或 None。

    action title 应是完整结论句——有动词、最好含量化比较（design-research §4）。
    三档判断，宁漏报不误报：
    1. 结构页标题（目录/大纲/议程/附录）不查；
    2. 有效字数（去标点空格后）≤6 → 话题词；
    3. 既无动词性词、又无量化数字（阿拉伯数字/中文数词/%/‰/倍）→ 疑似话题词。
    只 WARN 不 FAIL：标题措辞最终是内容判断，机器只负责把可疑的挑出来。
    """
    t = (title or "").strip()
    if t in STRUCTURAL_TITLES:
        return None
    core = "".join(ch for ch in t if ch not in _TITLE_PUNCT)
    if len(core) <= TITLE_MIN_CHARS:
        return (f"标题过短（{len(core)} 字）「{t[:20]}」，像话题词而非结论句"
                "（action title 应是完整判断句，见 design-spec）")
    if any(ch.isdigit() or ch in _TITLE_NUMERALS for ch in core) \
            or "%" in core or "‰" in core or "倍" in core:
        return None
    if any(v in core for v in TITLE_VERBS):
        return None
    return (f"标题缺少动词/量化数字「{t[:20]}」，疑似话题词"
            "（建议改写为含动词或量化比较的结论句）")


def check_title_quality(slide, page, warns):
    """标题质量启发式检查（v1.11.0）：只 WARN 不 FAIL。"""
    shape = find_content_title(slide)
    if shape is None:
        return
    issue = title_quality_issue(shape.text_frame.text)
    if issue:
        warns.append(f"p{page}: {issue}")


# ---------- 页面元素密度 / 留白比例（v1.12.0） ----------

# 内容区带：x ∈ [0.67", 12.67"]（左右页边距内），y ∈ [0.45", 6.9"]（标题顶
# 到页脚带上方，页脚 7.08" 不计入）。与 BACKLOG 条目口径一致。
CONTENT_BAND = (0.67, 0.45, 12.67, 6.9)
BAND_AREA = (CONTENT_BAND[2] - CONTENT_BAND[0]) * (CONTENT_BAND[3] - CONTENT_BAND[1])  # 77.4 in²
KEY_PAGE_MAX = 0.60        # 关键页（封面/章节/引言/大数字）占用 >60% → WARN
CONTENT_PAGE_MAX = 0.85    # 普通内容页占用 >85% → WARN
KEY_BIG_RUN_PT = 90        # ≥90pt 的 run 视为大数字页信号（big_number 主数字 110pt）
BG_MIN_FRACTION = 0.95     # 包围盒面积 ≥95% 画布的形状视为背景，不计入占用


def union_area(rects):
    """轴对齐矩形并集面积（平方英寸）：按 x 边扫带，带内合并 y 区间。

    重叠形状只计一次——这是本检查的核心口径：卡片上的文字框与卡片矩形
    重叠时不重复计面积，否则 cards3/vs 这类卡片页会虚高到 100%+。
    """
    xs = sorted({x for r in rects for x in (r[0], r[2])})
    total = 0.0
    for a, b in zip(xs, xs[1:]):
        if b <= a:
            continue
        ys = sorted((r[1], r[3]) for r in rects if r[0] <= a and r[2] >= b)
        covered, cur0, cur1 = 0.0, None, None
        for y0, y1 in ys:
            if cur0 is None:
                cur0, cur1 = y0, y1
            elif y0 <= cur1:
                cur1 = max(cur1, y1)
            else:
                covered += cur1 - cur0
                cur0, cur1 = y0, y1
        if cur0 is not None:
            covered += cur1 - cur0
        total += (b - a) * covered
    return total


def _iter_shapes(shapes):
    """递归展开 group 形状，只产出叶子形状。注意：子形状的
    left/top/width/height 是子坐标系值、不是画布绝对坐标（v1.26.0
    探针实测，旧注释写反了，见 pitfalls §17）；需要画布几何时用
    _iter_shapes_transformed。"""
    for sh, _bbox, _w, _h in _iter_shapes_transformed(shapes):
        yield sh


def is_key_page(slide):
    """关键页判定（v1.12.0）：两条信号任一命中即关键页——
    1. 无锁定标题：顶部（top ≤0.85"）没有最大字号 ≥28pt 的文本框
       → 封面/章节/引言/结尾/全幅图页（都不走 header()）；
    2. 有 ≥90pt 的 run → 大数字页（big_number 的 110pt 主数字；
       section_divider 的 110pt 章号也命中，但它本就无标题）。
    标题判定不看 left：image_side 左图版式的标题在 x=6.3"，仍算普通页，
    避免左右版式分类不一致。只影响阈值（60% vs 85%），不影响 FAIL。"""
    has_title = False
    max_size = 0.0
    for sh, bbox, _w, _h in _iter_shapes_transformed(slide.shapes):
        if not getattr(sh, "has_text_frame", False):
            continue
        sizes = [r.font.size.pt for p in sh.text_frame.paragraphs
                 for r in p.runs if r.font.size]
        if sizes:
            max_size = max(max_size, max(sizes))
        if bbox is not None and bbox[1] <= 0.85 * 914400:
            if sizes and max(sizes) >= 28:
                has_title = True
    return (not has_title) or max_size >= KEY_BIG_RUN_PT


def slide_occupancy(slide, slide_w_in=13.333, slide_h_in=7.5):
    """内容区占用率：每页形状包围盒裁到内容带后求并集面积 / 带面积。

    口径（改口径要同步改 design-spec「留白比例」与本函数）：
    - 内容带：x ∈ [0.67", 12.67"]，y ∈ [0.45", 6.9"]——标题顶到页脚带上方；
      页脚（y ≥ 7.08"）不计，页边距外的出血图也不计。
    - 背景排除：包围盒面积 ≥95% 画布的形状（bg_fill 整页矩形、全幅图）
      是底不是内容，不计入；否则每页都从 100% 起算，检查无意义。
    - 重叠只计一次（并集），但包围盒本身会高估：文本框内的留白、卡片内
      的空行都算作占用——所以这是粗粒度「塞满探测器」，不是精确留白测量；
      阈值（60%/85%）按此口径标定，只 WARN 不 FAIL。
    返回 (占用率 0–1, 是否关键页)。
    """
    x0, y0, x1, y1 = CONTENT_BAND
    slide_area = slide_w_in * slide_h_in
    rects = []
    for _sh, bbox, _dw, _dh in _iter_shapes_transformed(slide.shapes):
        if bbox is None:
            continue
        l, t = bbox[0] / 914400, bbox[1] / 914400
        w, h = (bbox[2] - bbox[0]) / 914400, (bbox[3] - bbox[1]) / 914400
        if w <= 0 or h <= 0:
            continue
        if w * h >= BG_MIN_FRACTION * slide_area:
            continue  # 背景
        cx0, cy0 = max(l, x0), max(t, y0)
        cx1, cy1 = min(l + w, x1), min(t + h, y1)
        if cx1 > cx0 and cy1 > cy0:
            rects.append((cx0, cy0, cx1, cy1))
    return union_area(rects) / BAND_AREA, is_key_page(slide)


def check_density(slide, page, warns, slide_w_in=13.333, slide_h_in=7.5):
    """密度检查（v1.12.0）：占用超阈值 → WARN（只 WARN 不 FAIL）。
    返回 (占用率, 是否关键页)，供汇总行打印。"""
    ratio, key = slide_occupancy(slide, slide_w_in, slide_h_in)
    limit = KEY_PAGE_MAX if key else CONTENT_PAGE_MAX
    if ratio > limit:
        kind = "关键页" if key else "普通内容页"
        warns.append(f"p{page}: {kind}内容占用 {ratio * 100:.0f}% > {limit * 100:.0f}%"
                     "（留白不足——删内容或拆页，见 design-spec 留白比例）")
    return ratio, key


def detect_theme(prs):
    """从 core properties 的 keywords 里读 deck_lib 写入的主题标记。"""
    kw = prs.core_properties.keywords or ""
    for token in kw.replace(",", " ").split():
        if token.startswith("ppt-craft-theme:"):
            return token.split(":", 1)[1]
    return None


def check_master(prs, palette_hex, warns):
    """母版面检查（v1.16.0）：背景已母版化、标准页脚在内容版式层，
    单页形状扫描看不到它们，这里补查。只在结构存在时查（旧 deck /
    外部文件无 ppt-craft-content 版式、母版背景非实色时不报，
    保持旧 deck 零 WARN 基线）。返回汇总行文本。"""
    master = prs.slide_masters[0]
    bg_hex = None
    try:
        if master.background.fill.type is not None and \
                int(master.background.fill.type) == 1:
            bg_hex = rgb_hex(master.background.fill.fore_color)
    except Exception:
        pass
    if bg_hex and palette_hex is not None and bg_hex not in palette_hex:
        warns.append(f"母版背景 #{bg_hex} 不在主题色板内")
    footer_desc = "无内容版式页脚"
    for layout in master.slide_layouts:
        if layout.name != "ppt-craft-content":
            continue
        pageno = None
        for sp in layout.shapes._spTree.findall(qn("p:sp")):
            cNvPr = sp.find(qn("p:nvSpPr")).find(qn("p:cNvPr"))
            if cNvPr.get("name") == "ppt-craft-pageno":
                pageno = sp
        if pageno is None:
            warns.append("ppt-craft-content 版式缺 ppt-craft-pageno 页脚形状")
            footer_desc = "内容版式缺页脚形状"
            break
        fld = pageno.find(".//" + qn("a:fld"))
        if fld is None or fld.get("type") != "slidenum":
            warns.append("版式页脚缺 slidenum 页码域（页码不会按页序渲染）")
        total_text = "".join(t.text or "" for t in
                             pageno.findall(".//" + qn("a:r") + "/" + qn("a:t")))
        for srgb in pageno.findall(".//" + qn("a:srgbClr")):
            hexv = srgb.get("val")
            if palette_hex is not None and hexv not in palette_hex:
                warns.append(f"版式页脚颜色 #{hexv} 不在主题色板内")
                break
        footer_desc = f"内容版式页脚「‹#›{total_text}」"
        break
    return f"母版背景 {'#' + bg_hex if bg_hex else '未设实色'} · {footer_desc}"


def main():
    path = sys.argv[1]
    expect = None
    if "--expect-pages" in sys.argv:
        expect = int(sys.argv[sys.argv.index("--expect-pages") + 1])
    theme_arg = None
    if "--theme" in sys.argv:
        theme_arg = sys.argv[sys.argv.index("--theme") + 1]
    prs = Presentation(path)
    fails, warns = [], []

    detected = detect_theme(prs)
    theme = theme_arg or detected or "default"
    theme_src = "--theme 参数" if theme_arg else ("core properties" if detected else "默认")
    palette_hex = THEME_HEX.get(theme)
    if palette_hex is None:
        warns.append(f"未知主题「{theme}」，配色检查已跳过（其余检查照常）")

    n = len(prs.slides._sldIdLst)
    if expect and n != expect:
        fails.append(f"页数 {n} != 期望 {expect}")
    if abs(prs.slide_width - EMU_W) > 20000 or abs(prs.slide_height - EMU_H) > 20000:
        fails.append(f"画布 {prs.slide_width}x{prs.slide_height} EMU 不是 16:9 标准尺寸")
    ratio = prs.slide_width / prs.slide_height
    if abs(ratio - 16 / 9) > 0.01:
        fails.append(f"宽高比 {ratio:.3f} 不是 16:9")

    color_seen = set()
    contrast_seen = set()
    anim_effects = 0
    link_total = link_jumps = link_external = 0
    occ_summary = []  # (占用率, 是否关键页)，逐页汇总打印
    slide_w_in = prs.slide_width / 914400
    slide_h_in = prs.slide_height / 914400
    for i, slide in enumerate(prs.slides, 1):
        check_transition(slide, i, fails)
        anim_effects += check_timing(slide, i, fails)
        check_charts(slide, i, warns)
        check_contrast(slide, i, warns, contrast_seen)
        check_text_overlap(slide, i, warns)
        lt, lj, le = check_links(slide, i, fails)
        link_total += lt
        link_jumps += lj
        link_external += le
        check_title_lines(slide, i, warns)
        check_title_quality(slide, i, warns)
        occ_summary.append(check_density(slide, i, warns, slide_w_in, slide_h_in))
        # v1.26.0：递归展开 group，子形状与顶层形状同等检查；
        # 越界/图片/溢出按换算后的画布几何判（见 pitfalls §17）
        for shape, bbox, disp_w, disp_h in \
                _iter_shapes_transformed(slide.shapes):
            where = f"（id {shape.shape_id}）"
            # 越界
            if bbox is not None:
                if bbox[0] < -20000 or bbox[1] < -20000 or \
                   bbox[2] > prs.slide_width + 20000 or \
                   bbox[3] > prs.slide_height + 20000:
                    fails.append(f"p{i}: 形状越界 ({shape.shape_id})")
            if palette_hex is not None:
                collect_colors(shape, i, warns, color_seen, palette_hex)
            check_picture(shape, i, fails, warns,
                          disp_w / 914400 if disp_w else None,
                          disp_h / 914400 if disp_h else None)
            if getattr(shape, "has_table", False) and shape.has_table:
                for row in shape.table.rows:
                    for cell in row.cells:
                        check_text_frame(cell.text_frame, i, fails, warns,
                                         where=f"·表格{where}")
                continue
            if not shape.has_text_frame:
                continue
            check_text_frame(shape.text_frame, i, fails, warns, where=where)
            ov = est_overflow(shape,
                              disp_w / 914400 if disp_w else None,
                              disp_h / 914400 if disp_h else None)
            if ov:
                warns.append(f"p{i}: 疑似文本溢出{where} — {ov}")

    # 备注覆盖（v1.7.0）：只统计不阻断——未覆盖给 WARN，覆盖率单独打印一行。
    notes_covered = sum(
        1 for slide in prs.slides
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame.text.strip())
    if notes_covered < n:
        warns.append(f"演讲者备注覆盖 {notes_covered}/{n} 页，其余页无备注（WARN 不阻断）")

    print(f"文件: {path}")
    print(f"页数: {n} | 画布: {prs.slide_width / 914400:.3f} x {prs.slide_height / 914400:.3f} in")
    print(f"主题: {theme}（来源：{theme_src}）")
    print(check_master(prs, palette_hex, warns))
    print(f"备注覆盖: {notes_covered} / {n}")
    alt_covered, alt_total = alt_coverage(prs)
    print(f"alt 覆盖: {alt_covered} / {alt_total}（图片+图表）")
    if anim_effects:
        print(f"动画: {anim_effects} 个 preset 效果（timing 结构已验，放映效果未验）")
    if link_total:
        print(f"链接: {link_total} 个 hlinkClick（内部跳转 {link_jumps} 个，"
              f"外部链接 {link_external} 个，r:id 已解析到目标）")
    occ_parts = [f"p{i} {ratio * 100:.0f}%" + ("（关键页）" if key else "")
                 for i, (ratio, key) in enumerate(occ_summary, 1)]
    print("内容占用: " + " · ".join(occ_parts))
    for w in warns:
        print("WARN:", w)
    for f in fails:
        print("FAIL:", f)
    print("结果:", "FAIL" if fails else "PASS")
    sys.exit(1 if fails else 0)


if __name__ == "__main__":
    main()
