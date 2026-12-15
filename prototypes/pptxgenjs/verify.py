#!/usr/bin/env python3
"""用 python-pptx 打开原型产物（及 python 版示例）做对象级统计对比。

用法（仓库根目录）：.venv/bin/python prototypes/pptxgenjs/verify.py
统计：每页形状/文本框/图片/图表/表格数、备注有无、a:ea 东亚字体节点数、
图表系列与类目、文件大小。只读，不改文件。
"""
import os
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn

HERE = os.path.dirname(os.path.abspath(__file__))
FILES = [
    ("PptxGenJS 原型", os.path.join(HERE, "server-hardware-intro-pptxgenjs.pptx")),
    ("python-pptx 版", os.path.join(HERE, "..", "..", "examples",
                                  "server-hardware-intro.pptx")),
]


def stats(path):
    prs = Presentation(path)
    print(f"\n== {os.path.basename(path)}  {os.path.getsize(path)} bytes  "
          f"{prs.slide_width.inches:.3f}x{prs.slide_height.inches:.3f}in  "
          f"{len(prs.slides)} 页 ==")
    tot = dict(shapes=0, text=0, pics=0, charts=0, tables=0, notes=0, ea=0, latin=0)
    for i, slide in enumerate(prs.slides, 1):
        text = pics = charts = tables = 0
        for sh in slide.shapes:
            if sh.has_text_frame and sh.text_frame.text.strip():
                text += 1
            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                pics += 1
            if sh.has_chart:
                charts += 1
                ch = sh.chart
                for ser in ch.series:
                    cats = [str(c.label) for c in ch.plots[0].categories]
                    print(f"   图表系列 {ser.name!r} values={list(ser.values)} "
                          f"categories={cats}")
            if sh.has_table:
                tables += 1
        ea = len(slide._element.findall(f".//{qn('a:ea')}"))
        latin = len(slide._element.findall(f".//{qn('a:latin')}"))
        notes = bool(slide.has_notes_slide
                     and slide.notes_slide.notes_text_frame.text.strip())
        print(f" p{i}: shapes={len(slide.shapes)} text={text} pics={pics} "
              f"charts={charts} tables={tables} notes={'Y' if notes else '-'} "
              f"a:ea={ea} a:latin={latin}")
        tot["shapes"] += len(slide.shapes); tot["text"] += text
        tot["pics"] += pics; tot["charts"] += charts; tot["tables"] += tables
        tot["notes"] += notes; tot["ea"] += ea; tot["latin"] += latin
    print(" 合计:", tot)
    return tot


if __name__ == "__main__":
    for _label, path in FILES:
        stats(os.path.normpath(path))
