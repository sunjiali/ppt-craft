#!/usr/bin/env python3
"""ppt-craft 结构校验：页数 / 16:9 尺寸 / 占位符残留 / 形状越界 / 文本估算溢出 / 东亚字体缺失。

用法：check_pptx.py <file.pptx> [--expect-pages N]
退出码：0 = PASS（可含 WARN），1 = FAIL。
溢出为启发式估算（按字宽≈字号、CJK 全宽计），抓明显塞爆，最终以渲染目检为准。
"""
import sys, math
from pptx import Presentation
from pptx.util import Emu
from pptx.oxml.ns import qn

RESIDUE = ["click to add", "单击此处", "点击添加", "lorem ipsum"]
EMU_W, EMU_H = 12192000, 6858000  # 13.333" x 7.5"


def has_cjk(t):
    return any('一' <= c <= '鿿' for c in t)


def est_overflow(shape):
    """返回估算溢出说明或 None。"""
    tf = shape.text_frame
    w_in = shape.width / 914400 - 0.2   # 扣内边距
    h_in = shape.height / 914400 - 0.1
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


def main():
    path = sys.argv[1]
    expect = None
    if "--expect-pages" in sys.argv:
        expect = int(sys.argv[sys.argv.index("--expect-pages") + 1])
    prs = Presentation(path)
    fails, warns = [], []

    n = len(prs.slides._sldIdLst)
    if expect and n != expect:
        fails.append(f"页数 {n} != 期望 {expect}")
    if abs(prs.slide_width - EMU_W) > 20000 or abs(prs.slide_height - EMU_H) > 20000:
        fails.append(f"画布 {prs.slide_width}x{prs.slide_height} EMU 不是 16:9 标准尺寸")
    ratio = prs.slide_width / prs.slide_height
    if abs(ratio - 16 / 9) > 0.01:
        fails.append(f"宽高比 {ratio:.3f} 不是 16:9")

    for i, slide in enumerate(prs.slides, 1):
        for shape in slide.shapes:
            name = shape.shape_type
            # 越界
            try:
                if shape.left is not None and shape.width is not None:
                    if shape.left < -20000 or shape.top < -20000 or \
                       shape.left + shape.width > prs.slide_width + 20000 or \
                       shape.top + shape.height > prs.slide_height + 20000:
                        fails.append(f"p{i}: 形状越界 ({shape.shape_id})")
            except Exception:
                pass
            if not shape.has_text_frame:
                continue
            for p in shape.text_frame.paragraphs:
                for r in p.runs:
                    low = r.text.lower()
                    if any(k in low for k in RESIDUE):
                        fails.append(f"p{i}: 占位符残留「{r.text[:30]}」")
                    if has_cjk(r.text):
                        rPr = r._r.find(qn("a:rPr"))
                        ea = rPr.find(qn("a:ea")) if rPr is not None else None
                        if ea is None or not ea.get("typeface"):
                            warns.append(f"p{i}: 中文 run 未设 a:ea 东亚字体「{r.text[:12]}」")
            ov = est_overflow(shape)
            if ov:
                warns.append(f"p{i}: 疑似文本溢出 — {ov}")

    print(f"文件: {path}")
    print(f"页数: {n} | 画布: {prs.slide_width / 914400:.3f} x {prs.slide_height / 914400:.3f} in")
    for w in warns:
        print("WARN:", w)
    for f in fails:
        print("FAIL:", f)
    print("结果:", "FAIL" if fails else "PASS")
    sys.exit(1 if fails else 0)


if __name__ == "__main__":
    main()
