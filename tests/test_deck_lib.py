"""deck_lib 最小测试：字体节点 / 画布尺寸 / 各版式可生成。

跑法（仓库根目录）：
    python3 -m venv .venv && .venv/bin/pip install -r requirements.txt pytest
    .venv/bin/python -m pytest tests/ -q
"""
import os, sys

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "scripts"))

import pytest
from pptx.util import Inches
from pptx.oxml.ns import qn

import deck_lib as dl


def test_set_font_writes_ea_and_latin():
    prs = dl.new_deck()
    s = dl.blank(prs)
    box = dl.add_text(s, 0.5, 0.5, 5, 1, [("中文测试", dict(size=20))])
    run = box.text_frame.paragraphs[0].runs[0]
    rPr = run._r.find(qn("a:rPr"))
    assert rPr is not None
    ea = rPr.find(qn("a:ea"))
    latin = rPr.find(qn("a:latin"))
    assert ea is not None and ea.get("typeface") == dl.FONT_ZH
    assert latin is not None and latin.get("typeface") == dl.FONT_ZH


def test_new_deck_canvas_is_16_9():
    prs = dl.new_deck()
    assert prs.slide_width == Inches(dl.SLIDE_W)
    assert prs.slide_height == Inches(dl.SLIDE_H)
    assert abs(prs.slide_width / prs.slide_height - 16 / 9) < 0.01


def _one_slide_count(fn):
    prs = dl.new_deck()
    fn(prs)
    return len(prs.slides._sldIdLst)


LAYOUT_CASES = [
    ("cover", lambda p: dl.cover(p, "标题", "副题", "meta")),
    ("toc", lambda p: dl.toc(p, [("条目", "说明")], 1, 1)),
    ("section_divider", lambda p: dl.section_divider(p, 1, "章节", "副题", 1, 1)),
    ("bullets", lambda p: dl.bullets(p, "标题", [("小标题", "正文")], 1, 1)),
    ("cards3", lambda p: dl.cards3(p, "标题", [("卡", "大", "说明")] * 3, 1, 1)),
    ("table_page", lambda p: dl.table_page(p, "标题", ["列一", "列二"],
                                           [["甲", "乙"]], 1, 1)),
    ("vs_page", lambda p: dl.vs_page(p, "标题", ("左", ["要点"]), ("右", ["要点"]), 1, 1)),
    ("chart_page", lambda p: dl.chart_page(p, "标题", ["A", "B"],
                                           [("系列", [1, 2], "secondary")], ["注解"], 1, 1)),
    ("big_number", lambda p: dl.big_number(p, "标题", "42", "次", "说明", 1, 1)),
    ("closing", lambda p: dl.closing(p, "结尾一", "结尾二", "meta")),
]


@pytest.mark.parametrize("name,fn", LAYOUT_CASES, ids=[c[0] for c in LAYOUT_CASES])
def test_layout_builds_one_slide(name, fn):
    assert _one_slide_count(fn) == 1


def _make_img(tmp_path, name, w, h):
    from PIL import Image
    p = tmp_path / name
    Image.new("RGB", (w, h), (40, 80, 120)).save(str(p))
    return str(p)


def test_cover_crop_wide_image_crops_left_right(tmp_path):
    # 3:1 全景图进 16:9 全幅框：图比 3.0 > 框比 1.778 → 左右各裁 (1 - 1.778/3)/2 ≈ 0.2037
    img = _make_img(tmp_path, "pano.png", 2400, 800)
    prs = dl.new_deck()
    s = dl.blank(prs)
    pic = dl.add_image_cover(s, img, 0, 0, dl.SLIDE_W, dl.SLIDE_H)
    assert abs(pic.crop_left - 0.2037) < 0.001
    assert abs(pic.crop_right - 0.2037) < 0.001
    assert pic.crop_top == 0 and pic.crop_bottom == 0


def test_cover_crop_tall_image_crops_top_bottom_less(tmp_path):
    # 2:3 竖图进 5.75×7.5 侧栏框：图比 0.667 < 框比 0.767 → 上下各裁 ≈ 0.0652
    img = _make_img(tmp_path, "port.png", 600, 900)
    prs = dl.new_deck()
    s = dl.blank(prs)
    pic = dl.add_image_cover(s, img, 0, 0, 5.75, 7.5)
    assert abs(pic.crop_top - 0.0652) < 0.001
    assert pic.crop_left == 0


def test_cover_crop_flat_box_crops_top_bottom(tmp_path):
    # 4:3 图进 5.85×2.02 四宫格框：图比 1.333 < 框比 2.896 → 上下各裁 (1 - 1.333/2.896)/2 ≈ 0.2698
    img = _make_img(tmp_path, "std.png", 800, 600)
    prs = dl.new_deck()
    s = dl.blank(prs)
    pic = dl.add_image_cover(s, img, 0, 0, 5.85, 2.02)
    assert abs(pic.crop_top - 0.2698) < 0.001
    assert abs(pic.crop_bottom - 0.2698) < 0.001
    assert pic.crop_left == 0


def test_image_layouts_build(tmp_path):
    img = _make_img(tmp_path, "a.png", 800, 600)
    prs = dl.new_deck()
    dl.image_full(prs, img, "全幅", "说明", 1, 4)
    dl.image_side(prs, "右图", [("点", "文")], img, 2, 4)
    dl.image_side(prs, "左图", [("点", "文")], img, 3, 4, side="left")
    dl.gallery4(prs, "四宫格", [(img, f"图{i}") for i in range(4)], 4, 4)
    assert len(prs.slides._sldIdLst) == 4
    pics = [sh for sl in prs.slides for sh in sl.shapes
            if sh.shape_type == 13]  # PICTURE
    assert len(pics) == 1 + 1 + 1 + 4


def test_table_page_creates_native_table():
    prs = dl.new_deck()
    s = dl.table_page(prs, "标题", ["列一", "列二"], [["甲", "乙"], ["丙", "丁"]], 1, 1)
    tables = [sh for sh in s.shapes if getattr(sh, "has_table", False) and sh.has_table]
    assert len(tables) == 1
    assert len(tables[0].table.rows) == 3  # 表头 + 2 数据行
