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


def test_table_page_creates_native_table():
    prs = dl.new_deck()
    s = dl.table_page(prs, "标题", ["列一", "列二"], [["甲", "乙"], ["丙", "丁"]], 1, 1)
    tables = [sh for sh in s.shapes if getattr(sh, "has_table", False) and sh.has_table]
    assert len(tables) == 1
    assert len(tables[0].table.rows) == 3  # 表头 + 2 数据行
