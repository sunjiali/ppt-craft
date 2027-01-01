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


@pytest.fixture(autouse=True)
def _reset_theme():
    """主题是进程级状态：每个用例后复位 default，避免污染后续用例。"""
    yield
    dl.new_deck()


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


# ---------- 主题（v1.5.0） ----------

def test_theme_presets_exist():
    for name in ("default", "inkblue-windows", "dark"):
        assert name in dl.THEMES
        t = dl.THEMES[name]
        for key in ("bg", "ink", "primary", "secondary", "accent", "gray",
                    "line", "card", "deep", "on_deep", "on_deep_dim"):
            assert key in t["palette"]
        assert t["font_zh"] and t["font_en"]


def test_default_theme_is_legacy_behavior():
    prs = dl.new_deck()   # 无参 = default
    assert dl.THEME_NAME == "default"
    assert str(dl.PALETTE["primary"]) == "1B2A4A"
    assert str(dl.PALETTE["bg"]) == "FAFAF7"
    assert dl.FONT_ZH == "Noto Sans CJK SC"
    s = dl.cover(prs, "标题", "副题")
    # v1.16.0 起封面底是单页 p:bg 覆盖（不再是整页矩形形状）
    assert str(s.background.fill.fore_color.rgb) == "1B2A4A"   # deep = 原 primary
    assert "ppt-craft-theme:default" in (prs.core_properties.keywords or "")


def test_dark_theme_applies_and_marks():
    prs = dl.new_deck(theme="dark")
    assert dl.THEME_NAME == "dark"
    assert str(dl.PALETTE["bg"]) == "15171C"
    s = dl.cover(prs, "标题", "副题")
    assert str(s.background.fill.fore_color.rgb) == "0C0E11"   # deep（单页 p:bg）
    title_run = s.shapes[1].text_frame.paragraphs[0].runs[0]
    assert str(title_run.font.color.rgb) == "EDEEF0"          # on_deep
    assert "ppt-craft-theme:dark" in (prs.core_properties.keywords or "")


def test_windows_theme_font_written_to_ea():
    prs = dl.new_deck(theme="inkblue-windows")
    assert dl.FONT_ZH == "微软雅黑"
    s = dl.blank(prs)
    box = dl.add_text(s, 0.5, 0.5, 5, 1, [("中文测试", dict(size=20))])
    run = box.text_frame.paragraphs[0].runs[0]
    ea = run._r.find(qn("a:rPr")).find(qn("a:ea"))
    assert ea.get("typeface") == "微软雅黑"


def test_unknown_theme_raises():
    with pytest.raises(ValueError):
        dl.new_deck(theme="no-such-theme")


def test_checker_respects_deck_theme(tmp_path):
    """暗色 deck 用自身主题校验零配色误报；强行按 default 校验应报调色板外。"""
    import subprocess
    prs = dl.new_deck(theme="dark")
    dl.cover(prs, "标题", "副题")
    dl.cards3(prs, "标题", [("卡", "大", "说明")] * 3, 1, 1)
    p = tmp_path / "dark.pptx"
    prs.save(str(p))
    checker = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                           "..", "scripts", "check_pptx.py")
    r1 = subprocess.run([sys.executable, checker, str(p)],
                        capture_output=True, text=True)
    assert r1.returncode == 0 and "调色板外" not in r1.stdout
    assert "主题: dark" in r1.stdout
    r2 = subprocess.run([sys.executable, checker, str(p), "--theme", "default"],
                        capture_output=True, text=True)
    assert "调色板外" in r2.stdout


# ---------- 转场（v1.6.0） ----------

def _child_tags(el):
    return [c.tag.split("}")[-1] for c in el]


def test_set_transition_writes_element_in_order():
    prs = dl.new_deck()
    s = dl.cover(prs, "标题", "副题")
    dl.set_transition(s, "fade", 1200)
    sld = s._element
    trans = sld.find(qn("p:transition"))
    assert trans is not None
    assert trans.get("dur") == "1200" and trans.get("spd") == "med"
    assert _child_tags(trans) == ["fade"]
    tags = _child_tags(sld)
    assert tags.index("cSld") < tags.index("clrMapOvr") < tags.index("transition")


def test_set_transition_kinds_and_none():
    prs = dl.new_deck()
    s = dl.cover(prs, "标题", "副题")
    for kind in ("push", "wipe", "cover"):
        dl.set_transition(s, kind, 500)
        trans = s._element.find(qn("p:transition"))
        assert _child_tags(trans) == [kind]
        assert trans.get("spd") == "fast"          # 500ms < 800 → fast
        assert list(trans)[0].get("dir") == "l"
    dl.set_transition(s, "none")
    assert s._element.find(qn("p:transition")) is None


def test_apply_transitions_covers_all_slides():
    prs = dl.new_deck()
    dl.cover(prs, "标题", "副题")
    dl.closing(prs, "一", "二")
    dl.apply_transitions(prs, "fade")
    for sl in prs.slides:
        assert sl._element.find(qn("p:transition")) is not None


def test_set_transition_unknown_kind_raises():
    prs = dl.new_deck()
    s = dl.cover(prs, "标题", "副题")
    with pytest.raises(ValueError):
        dl.set_transition(s, "spin")


def test_checker_catches_misplaced_transition(tmp_path):
    """把 transition 挪到 cSld 之前 → 校验器必须 FAIL 并指出位置错误。"""
    import subprocess
    prs = dl.new_deck()
    s = dl.cover(prs, "标题", "副题")
    dl.set_transition(s, "fade")
    sld = s._element
    trans = sld.find(qn("p:transition"))
    sld.remove(trans)
    sld.insert(0, trans)
    p = tmp_path / "bad.pptx"
    prs.save(str(p))
    checker = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                           "..", "scripts", "check_pptx.py")
    r = subprocess.run([sys.executable, checker, str(p)],
                       capture_output=True, text=True)
    assert r.returncode == 1 and "位置错误" in r.stdout


# ---------- 演讲者备注（v1.7.0） ----------

def test_add_notes_roundtrip(tmp_path):
    from pptx import Presentation as _P
    prs = dl.new_deck()
    s = dl.cover(prs, "标题", "副题")
    dl.add_notes(s, "第一段要点。\n第二段要点。")
    assert s.has_notes_slide
    assert "第二段要点" in s.notes_slide.notes_text_frame.text
    p = tmp_path / "n.pptx"
    prs.save(str(p))
    sl = list(_P(str(p)).slides)[0]      # 存盘重开后备注仍在
    assert "第一段要点" in sl.notes_slide.notes_text_frame.text


def test_checker_reports_notes_coverage(tmp_path):
    """无备注 deck：校验器打印覆盖 0/N 且只 WARN 不 FAIL（退出码 0）。"""
    import subprocess
    prs = dl.new_deck()
    dl.cover(prs, "标题", "副题")
    p = tmp_path / "nonotes.pptx"
    prs.save(str(p))
    checker = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                           "..", "scripts", "check_pptx.py")
    r = subprocess.run([sys.executable, checker, str(p)],
                       capture_output=True, text=True)
    assert r.returncode == 0
    assert "备注覆盖: 0 / 1" in r.stdout


# ---------- 叙事版式（v1.9.0） ----------

def test_timeline_builds_with_aligned_nodes():
    from pptx.enum.shapes import MSO_SHAPE_TYPE as _ST
    prs = dl.new_deck()
    events = [("2024 Q1", "立项", "说明一"), ("2024 Q3", "内测", "说明二"),
              ("2025 Q2", "上线", "说明三"), ("2025 Q4", "规模化", "说明四")]
    s = dl.timeline_page(prs, "标题", events, 1, 1)
    dots = [sh for sh in s.shapes if sh.shape_type == _ST.AUTO_SHAPE
            and sh.width == sh.height and abs(sh.width - Inches(0.22)) < 1000]
    assert len(dots) == 4
    centers = sorted((sh.left + sh.width / 2) / 914400 for sh in dots)
    steps = [b - a for a, b in zip(centers, centers[1:])]
    assert max(steps) - min(steps) < 0.01          # 等距
    tops = {(sh.top) for sh in dots}
    assert len(tops) == 1                          # 同一水平线


def test_timeline_rejects_too_many_nodes():
    prs = dl.new_deck()
    with pytest.raises(AssertionError):
        dl.timeline_page(prs, "标题", [("d", "h", "x")] * 7, 1, 1)


def test_quote_page_text_and_size_stepdown():
    prs = dl.new_deck()
    s = dl.quote_page(prs, "短引言一句话", "—— 出处")
    texts = [sh.text_frame.text for sh in s.shapes if sh.has_text_frame]
    assert any("短引言一句话" in t for t in texts)
    quote_box = [sh for sh in s.shapes if sh.has_text_frame
                 and "短引言一句话" in sh.text_frame.text][0]
    run = quote_box.text_frame.paragraphs[0].runs[0]
    assert run.font.size.pt == 40
    s2 = dl.quote_page(prs, "长" * 70, "")
    q2 = [sh for sh in s2.shapes if sh.has_text_frame
          and "长" * 10 in sh.text_frame.text][0]
    assert q2.text_frame.paragraphs[0].runs[0].font.size.pt == 32


def test_kpi_band_modes_and_guards():
    prs = dl.new_deck()
    kpis = [("32%", "付费转化率", "▲ 4pt"), ("¥860", "客单价", "▲ 6%"),
            ("4.6x", "投入产出比", ""), ("12 天", "回本周期", "▼ 3 天")]
    dl.kpi_band(prs, "标题", kpis, 1, 2)
    dl.kpi_band(prs, "标题", kpis[:3], 2, 2,
                points=[("解读一", "正文"), ("解读二", "正文")])
    assert len(prs.slides._sldIdLst) == 2
    with pytest.raises(AssertionError):
        dl.kpi_band(prs, "标题", kpis[:2], 1, 1)          # 少于 3 个
    with pytest.raises(AssertionError):
        dl.kpi_band(prs, "标题", kpis + kpis[:2], 1, 1)   # 多于 5 个
    with pytest.raises(AssertionError):
        dl.kpi_band(prs, "标题", kpis[:3], 1, 1,
                    points=[("a", "b")] * 3)              # 组合模式要点超限


# ---------- 设计系统升级（v1.10.0） ----------

def test_cover_hero_title_size_tiers():
    prs = dl.new_deck()
    s = dl.cover_hero(prs, "少即是多", "一句副题")
    box = [sh for sh in s.shapes if sh.has_text_frame
           and "少即是多" in sh.text_frame.text][0]
    assert box.text_frame.paragraphs[0].runs[0].font.size.pt == 72
    s2 = dl.cover_hero(prs, "这是一个十三字的封面标题啊", "副题")
    box2 = [sh for sh in s2.shapes if sh.has_text_frame
            and "十三字" in sh.text_frame.text][0]
    assert box2.text_frame.paragraphs[0].runs[0].font.size.pt == 66


def test_section_divider_progress_dots():
    from pptx.enum.shapes import MSO_SHAPE_TYPE as _ST
    prs = dl.new_deck()
    s = dl.section_divider(prs, 2, "章节", "", 3, 9, sections=4)
    dots = [sh for sh in s.shapes if sh.shape_type == _ST.AUTO_SHAPE
            and sh.width == sh.height and abs(sh.width - Inches(0.14)) < 1000]
    assert len(dots) == 4
    fills = [str(sh.fill.fore_color.rgb) for sh in
             sorted(dots, key=lambda sh: sh.left)]
    assert fills[1] == str(dl.PALETTE["accent"])       # 当前章高亮
    assert fills[0] == str(dl.PALETTE["on_deep_dim"])  # 其余弱色
    s2 = dl.section_divider(prs, 1, "章节", "", 1, 9)  # 不传 sections：无圆点
    dots2 = [sh for sh in s2.shapes if sh.shape_type == _ST.AUTO_SHAPE
             and abs(sh.width - Inches(0.14)) < 1000]
    assert dots2 == []
    with pytest.raises(AssertionError):
        dl.section_divider(prs, 5, "章节", sections=4)


def test_checker_warns_long_title(tmp_path):
    """60 字标题在 32pt 下必然超过两行 → 校验器 WARN；正常标题不 WARN。"""
    import subprocess
    checker = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                           "..", "scripts", "check_pptx.py")
    prs = dl.new_deck()
    dl.bullets(prs, "这是一个被故意写得很长的结论句标题用来验证标题行数检查" * 2,
               [("小标题", "正文")], 1, 1)
    p = tmp_path / "long.pptx"
    prs.save(str(p))
    r = subprocess.run([sys.executable, checker, str(p)],
                       capture_output=True, text=True)
    assert r.returncode == 0 and "标题估算" in r.stdout
    prs2 = dl.new_deck()
    dl.bullets(prs2, "短标题说明问题", [("小标题", "正文")], 1, 1)
    p2 = tmp_path / "short.pptx"
    prs2.save(str(p2))
    r2 = subprocess.run([sys.executable, checker, str(p2)],
                        capture_output=True, text=True)
    assert "标题估算" not in r2.stdout


def test_table_page_creates_native_table():
    prs = dl.new_deck()
    s = dl.table_page(prs, "标题", ["列一", "列二"], [["甲", "乙"], ["丙", "丁"]], 1, 1)
    tables = [sh for sh in s.shapes if getattr(sh, "has_table", False) and sh.has_table]
    assert len(tables) == 1
    assert len(tables[0].table.rows) == 3  # 表头 + 2 数据行


def _slide_table(slide):
    tables = [sh for sh in slide.shapes
              if getattr(sh, "has_table", False) and sh.has_table]
    assert len(tables) == 1
    return tables[0].table


def _slide_texts(slide):
    return [sh.text_frame.text for sh in slide.shapes
            if sh.has_text_frame and sh.text_frame.text]


def _layout_pageno_text(prs):
    """内容版式页脚形状的全部文本（fld 占位 + 静态 total）。"""
    for layout in prs.slide_layouts:
        if layout.name == dl.CONTENT_LAYOUT_NAME:
            sp = dl._find_pageno_sp(layout)
            assert sp is not None
            return "".join(t.text or "" for t in sp.iter(qn("a:t")))
    raise AssertionError("无 ppt-craft-content 版式")


@pytest.mark.parametrize("nrows,expected_pages", [(1, 1), (8, 1), (9, 2), (20, 3)])
def test_table_page_auto_paginates_over_8_rows(nrows, expected_pages):
    """v1.15.0：>8 行自动分页（每页 8 行、重复表头）；≤8 行单页且返回 slide 本身。"""
    prs = dl.new_deck()
    rows = [[f"行{i + 1}", str(i)] for i in range(nrows)]
    ret = dl.table_page(prs, "数据一张表看清", ["名称", "数值"], rows, 3, 10)
    assert len(prs.slides._sldIdLst) == expected_pages
    if expected_pages == 1:
        assert not isinstance(ret, list)          # 旧行为：返回 slide
        slides = [ret]
    else:
        assert isinstance(ret, list) and len(ret) == expected_pages
        slides = ret
    # 每页都有表头行，数据行数按 8 切分（20 → 8+8+4）
    assert [len(_slide_table(s).rows) - 1 for s in slides] == \
        [min(8, nrows - 8 * i) for i in range(expected_pages)]
    for s in slides:
        t = _slide_table(s)
        assert [t.cell(0, j).text for j in range(2)] == ["名称", "数值"]
    # 数据不丢不重：按页拼回原始顺序
    flat = [_slide_table(s).cell(i + 1, 0).text
            for s in slides for i in range(len(_slide_table(s).rows) - 1)]
    assert flat == [r[0] for r in rows]
    if expected_pages > 1:
        # 标题序号/续标记 + 页脚页码递增、total 按多出页数修正（10 → 10+N-1）
        assert any("（1/%d）" % expected_pages in t for t in _slide_texts(slides[0]))
        assert any("（续 %d/%d）" % (expected_pages, expected_pages) in t
                   for t in _slide_texts(slides[-1]))
        # v1.16.0 起页码在版式层：slidenum 域按实际页序渲染，
        # 版式静态文本只带修正后的 total（10 → 10+N-1）
        for s in slides:
            assert s.slide_layout.name == dl.CONTENT_LAYOUT_NAME
        assert _layout_pageno_text(prs) == f"‹#› / {10 + expected_pages - 1}"


# ---------- 标题质量启发式（v1.11.0） ----------

def _load_checker():
    import importlib.util
    spec = importlib.util.spec_from_file_location(
        "check_pptx", os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                   "..", "scripts", "check_pptx.py"))
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def test_title_quality_topic_words_warn():
    """话题词标题命中 WARN：过短（≤6 字）与缺动词/量化数字两档各 ≥3 例。"""
    chk = _load_checker()
    for t in ("市场情况", "成本分析", "行业竞争格局"):
        assert "过短" in (chk.title_quality_issue(t) or ""), t
    for t in ("用户画像与行为特征", "供应链管理现状", "产品功能与使用场景"):
        assert "缺少动词" in (chk.title_quality_issue(t) or ""), t


def test_title_quality_conclusion_titles_pass():
    """结论句标题不命中：动词 / 量化数字 / 结构页豁免各有覆盖。"""
    chk = _load_checker()
    for t in ("内存带宽而非容量决定大模型推理上限",   # 动词「决定」
              "存储介质速度差出一个数量级",          # 动词「差」+ 数词「一」
              "三类工具各管一段，不能互相替代",       # 动词「管/替代」+ 数词「三」
              "99.9% 可用性，翻译成时间",             # 阿拉伯数字 + %
              "选型先过三条标准，产品名单最后看"):    # 动词「选型/看」+ 数词「三」
        assert chk.title_quality_issue(t) is None, t
    assert chk.title_quality_issue("目录") is None     # 结构页豁免
    assert chk.title_quality_issue("大纲") is None


def test_checker_title_quality_end_to_end(tmp_path):
    """端到端：话题词标题页 WARN、结论句标题页不 WARN；示例 deck 零新增误报。"""
    import subprocess
    checker = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                           "..", "scripts", "check_pptx.py")
    prs = dl.new_deck()
    dl.bullets(prs, "市场情况", [("小标题", "正文")], 1, 3)
    dl.bullets(prs, "用户画像与行为特征", [("小标题", "正文")], 2, 3)
    dl.bullets(prs, "三类工具各管一段，不能互相替代", [("小标题", "正文")], 3, 3)
    p = tmp_path / "titles.pptx"
    prs.save(str(p))
    r = subprocess.run([sys.executable, checker, str(p)],
                       capture_output=True, text=True)
    assert r.returncode == 0
    assert "p1: 标题过短" in r.stdout
    assert "p2: 标题缺少动词" in r.stdout
    assert "p3: 标题过短" not in r.stdout
    assert "p3: 标题缺少动词" not in r.stdout
    # 两个示例 deck：不新增标题质量 WARN（基线为零 WARN）
    ex_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                          "..", "examples")
    for name in ("server-hardware-intro.pptx", "ai-tools-selection.pptx"):
        r2 = subprocess.run([sys.executable, checker,
                             os.path.join(ex_dir, name)],
                            capture_output=True, text=True)
        assert r2.returncode == 0
        assert "标题过短" not in r2.stdout, name
        assert "标题缺少动词" not in r2.stdout, name


# ---------- 页面元素密度 / 留白比例（v1.12.0） ----------

def test_union_area_counts_overlap_once():
    """并集面积：重叠部分只计一次；不重叠部分相加。"""
    chk = _load_checker()
    assert chk.union_area([(0, 0, 2, 2), (1, 1, 3, 3)]) == pytest.approx(7.0)
    assert chk.union_area([(0, 0, 1, 1), (2, 0, 3, 1)]) == pytest.approx(2.0)
    assert chk.union_area([]) == pytest.approx(0.0)
    # 完全包含：外框面积即并集
    assert chk.union_area([(0, 0, 4, 4), (1, 1, 2, 2)]) == pytest.approx(16.0)


def test_is_key_page_classification(tmp_path):
    """关键页判定：无锁定标题的页（封面/章节/引言）与 ≥90pt 大数字页为关键页；
    走 header() 的内容页为普通页；image_side 左图版式标题在 x=6.3" 仍算普通页。"""
    chk = _load_checker()
    img = _make_img(tmp_path, "side.png", 800, 600)
    prs = dl.new_deck()
    dl.cover(prs, "封面", "副题")
    dl.section_divider(prs, 1, "章节", "", 1, 1)
    dl.quote_page(prs, "一句引言", "—— 出处")
    dl.big_number(prs, "标题", "42", "次", "说明", 1, 1)
    dl.bullets(prs, "内容页标题", [("小标题", "正文")], 1, 1)
    dl.toc(prs, [("条目", "说明")], 1, 1)
    dl.image_side(prs, "左图页标题", [("点", "文")], img, 1, 1, side="left")
    kinds = [chk.is_key_page(sl) for sl in prs.slides]
    assert kinds == [True, True, True, True, False, False, False]


def test_density_background_excluded():
    """背景不计入：纯封面占用 ≈37%（标题+副题+装饰条），整页 bg 矩形本身为 0。"""
    chk = _load_checker()
    prs = dl.new_deck()
    s = dl.cover(prs, "封面", "副题")
    ratio, key = chk.slide_occupancy(s)
    assert key is True
    assert 0.30 < ratio < 0.45
    s2 = dl.blank(prs)
    dl.bg_fill(s2)
    ratio2, _ = chk.slide_occupancy(s2)
    assert ratio2 == pytest.approx(0.0)


def _build_density_validation_deck(tmp_path):
    """验证 deck：p1 塞满的普通页（header + 5 个通栏文本框，约 90%），
    p2 塞满的关键页（cover + 12×2.4in 矩形，约 69%）。"""
    prs = dl.new_deck()
    s = dl.blank(prs)
    dl.bg_fill(s)
    dl.header(s, "塞满五段文字导致页面占用超过阈值")
    y = dl.BODY_TOP
    for i in range(5):
        dl.add_text(s, dl.MARGIN, y, dl.CONTENT_W, 1.0,
                    [(f"第{i+1}行塞满内容 " * 12, dict(size=20, color="ink"))])
        y += 1.05
    dl.footer(s, 1, 2)
    s = dl.cover(prs, "塞满的关键页", "副题")
    dl.rect(s, dl.MARGIN, 4.5, dl.CONTENT_W, 2.4, fill="secondary")
    p = tmp_path / "density.pptx"
    prs.save(str(p))
    return p


def test_checker_warns_stuffed_pages(tmp_path):
    """端到端：塞满的普通页命中 >85% WARN、塞满的关键页命中 >60% WARN，只 WARN 不 FAIL。"""
    import subprocess
    checker = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                           "..", "scripts", "check_pptx.py")
    p = _build_density_validation_deck(tmp_path)
    r = subprocess.run([sys.executable, checker, str(p)],
                       capture_output=True, text=True)
    assert r.returncode == 0
    assert "p1: 普通内容页内容占用 90% > 85%" in r.stdout
    assert "p2: 关键页内容占用 69% > 60%" in r.stdout


def test_checker_density_no_warn_on_examples(tmp_path):
    """回归：两个示例 deck 全部页不命中密度 WARN（基线零 WARN 不变）。"""
    import subprocess
    checker = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                           "..", "scripts", "check_pptx.py")
    ex_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                          "..", "examples")
    for name in ("server-hardware-intro.pptx", "ai-tools-selection.pptx"):
        r = subprocess.run([sys.executable, checker,
                            os.path.join(ex_dir, name)],
                           capture_output=True, text=True)
        assert r.returncode == 0
        # 汇总行（"内容占用: p1 ..."）允许出现，但不得有密度 WARN 行
        assert "普通内容页内容占用" not in r.stdout, name
        assert "关键页内容占用" not in r.stdout, name


# ---------- big_number 字号参数化（v1.13.0） ----------

def _big_number_runs(slide):
    """返回 (主数字 run, 单位 run, 说明 shape, 主数字 shape)。"""
    num_run = unit_run = desc_shape = num_shape = None
    for sh in slide.shapes:
        if not sh.has_text_frame:
            continue
        for p in sh.text_frame.paragraphs:
            for r in p.runs:
                if r.text == "8.76":
                    num_run, num_shape = r, sh
                elif r.text.strip() == "小时 / 年":
                    unit_run = r
                elif r.text.startswith("三个 9"):
                    desc_shape = sh
    return num_run, unit_run, desc_shape, num_shape


def _big_number_slide(**kw):
    prs = dl.new_deck()
    return dl.big_number(prs, "99.9% 可用性，翻译成时间", "8.76", "小时 / 年",
                         "三个 9 意味着一年最多停机 8.76 小时。", 1, 1, **kw)


def test_big_number_default_size_unchanged():
    """默认 size=110：主数字 110pt、单位 36pt、旧几何（数字左/说明右）不变。"""
    num, unit, desc, num_shape = _big_number_runs(_big_number_slide())
    assert num.font.size.pt == 110
    assert unit.font.size.pt == 36
    assert num_shape.left == Inches(dl.MARGIN)
    assert num_shape.top == Inches(2.2)
    assert num_shape.width == Inches(7.2)
    assert desc.left == Inches(dl.MARGIN + 7.6)
    assert desc.top == Inches(2.55)


def test_big_number_size_150_keynote_layout():
    """size=150：主数字 150pt、单位按比例 49pt；改堆叠布局——说明移到
    数字下方（同左缘），数字框不越出内容区右缘。"""
    num, unit, desc, num_shape = _big_number_runs(_big_number_slide(size=150))
    assert num.font.size.pt == 150
    assert unit.font.size.pt == 49          # round(36*150/110)
    assert desc.left == Inches(dl.MARGIN)
    assert desc.top > num_shape.top
    assert num_shape.left + num_shape.width <= Inches(dl.MARGIN + dl.CONTENT_W)
    # 说明框底边在页脚之上
    assert desc.top + desc.height < Inches(dl.FOOTER_Y)


def test_big_number_size_range_guard():
    """size 越界（<40 或 >200）直接断言失败，不生成挤爆版式。"""
    for bad in (39, 201):
        with pytest.raises(AssertionError):
            _big_number_slide(size=bad)


# ---------- 图表颜色主题化（v1.14.0） ----------

def _chart_of(slide):
    return [sh.chart for sh in slide.shapes
            if getattr(sh, "has_chart", False) and sh.has_chart][0]


@pytest.mark.parametrize("theme", ["default", "inkblue-windows", "dark"])
def test_chart_internals_follow_theme(theme):
    """三主题下图表内部元素全部取当前主题色：刻度/图例/轴标题/数据标签
    = ink，轴线 = gray，主网格线 = line；刻度字体 ea 节点 = 主题中文字体。
    暗色主题即验收核心：轴标签 RGB = 浅色 ink，不再是渲染器默认黑字。"""
    prs = dl.new_deck(theme=theme)
    s = dl.chart_page(prs, "两组数据差距拉开到三倍", ["甲类", "乙类"],
                      [("今年", [12, 28], "secondary"),
                       ("去年", [9, 20], "accent")],
                      ["注解"], 1, 1, unit="万件")
    ch = _chart_of(s)
    ink, gray, line = (str(dl.PALETTE[k]) for k in ("ink", "gray", "line"))
    for axis in (ch.category_axis, ch.value_axis):
        assert str(axis.tick_labels.font.color.rgb) == ink
        assert axis.tick_labels.font.size.pt == 12
        assert str(axis.format.line.color.rgb) == gray
        ea = axis.tick_labels.font._rPr.find(qn("a:ea"))
        assert ea is not None and ea.get("typeface") == dl.FONT_ZH
    grid = ch.value_axis.major_gridlines.format.line
    assert str(grid.color.rgb) == line
    assert str(ch.legend.font.color.rgb) == ink
    assert ch.legend.font.size.pt == 12
    title_run = ch.value_axis.axis_title.text_frame.paragraphs[0].runs[0]
    assert str(title_run.font.color.rgb) == ink
    for ser in ch.series:
        assert str(ser.data_labels.font.color.rgb) == ink


# ---------- 背景/页脚母版化（v1.16.0） ----------

def test_master_background_and_layout_footer():
    """背景进母版、页脚进内容版式：内容页继承母版背景且单页无
    背景/页码形状；封面走 Blank 版式无页脚、深色底是单页 p:bg。"""
    prs = dl.new_deck()
    master = prs.slide_masters[0]
    assert str(master.background.fill.fore_color.rgb) == "FAFAF7"
    dl.cover(prs, "封面", "副题")
    s = dl.bullets(prs, "结论先行标题", [("小标题", "正文")], 2, 3)
    dl.closing(prs, "结尾一", "结尾二")
    cover_s, closing_s = prs.slides[0], prs.slides[2]
    assert cover_s.slide_layout.name == "Blank"
    assert closing_s.slide_layout.name == "Blank"
    assert str(cover_s.background.fill.fore_color.rgb) == "1B2A4A"
    assert s.slide_layout.name == dl.CONTENT_LAYOUT_NAME
    assert s.follow_master_background is True
    assert not any(" / " in t for t in _slide_texts(s))   # 页码不在单页
    assert _layout_pageno_text(prs) == "‹#› / 3"
    layout = [l for l in prs.slide_layouts
              if l.name == dl.CONTENT_LAYOUT_NAME][0]
    fld = dl._find_pageno_sp(layout).find(".//" + qn("a:fld"))
    assert fld is not None and fld.get("type") == "slidenum"


def test_footer_note_only_when_nonempty_and_switches_layout():
    """note 非空才画来源注；footer() 用在 Blank 自定义页上会把该页
    切到内容版式（旧调用方式不失效）。"""
    prs = dl.new_deck()
    s = dl.blank(prs)
    dl.footer(s, 1, 2)
    assert s.slide_layout.name == dl.CONTENT_LAYOUT_NAME
    assert len(s.shapes) == 0                # 无 note → 单页零页脚形状
    dl.footer(s, 1, 2, note="来源：示例")
    assert _slide_texts(s) == ["来源：示例"]
    assert _layout_pageno_text(prs) == "‹#› / 2"


def test_bg_fill_external_presentation_fallback():
    """外部 Presentation()（母版没设背景）上 bg_fill 写单页 p:bg 兜底，
    不画整页矩形、观感与旧版一致。"""
    from pptx import Presentation
    dl.new_deck()                            # 复位 default 主题状态
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    dl.bg_fill(s)
    assert str(s.background.fill.fore_color.rgb) == "FAFAF7"
    assert len(s.shapes) == 0


def test_masterized_shape_counts():
    """形状计数基线（v1.15.0 同内容：封面 5 / 目录 11 / 要点 8 /
    图表 8 / 结尾 3）：背景矩形与单页页脚消失后逐页下降。"""
    prs = dl.new_deck()
    dl.cover(prs, "封面标题", "副题", "meta")
    dl.toc(prs, [("甲", "说明"), ("乙", "说明")], 2, 5)
    dl.bullets(prs, "内容页标题", [("小标题", "正文")], 3, 5)
    dl.chart_page(prs, "图表页标题", ["A", "B"],
                  [("系列", [1, 2], "secondary")], ["注解"], 4, 5,
                  source="来源：示例")
    dl.closing(prs, "结尾一", "结尾二")
    assert [len(s.shapes) for s in prs.slides] == [4, 8, 5, 6, 2]


# ---------- 图标形状库（v1.17.0） ----------

def _icon_shapes(slide, name=None):
    prefix = "ppt-craft-icon-" + (name or "")
    return [sh for sh in slide.shapes if sh.name.startswith(prefix)
            and (name is None or sh.name in (prefix, prefix + "-part"))]


@pytest.mark.parametrize("theme", ["default", "dark"])
def test_icons_generate_with_palette_fills(theme):
    """验收：≥6 个图标在 default/dark 两主题下都能生成，且每个部件的
    填充色 ∈ 当前主题色板（只走 PALETTE，不引外部图片/颜色）。"""
    assert len(dl.ICON_NAMES) >= 6
    prs = dl.new_deck(theme=theme)
    s = dl.blank(prs)
    palette_hex = {str(v) for v in dl.PALETTE.values()}
    for i, name in enumerate(dl.ICON_NAMES):
        shapes = dl.icon(s, name, 0.7 + i * 1.5, 2.0, size=1.0,
                         color="accent" if name in ("warning", "cross")
                         else "secondary")
        assert shapes and _icon_shapes(s, name) == shapes
        for sh in shapes:
            assert int(sh.fill.type) == 1            # 实色填充
            assert str(sh.fill.fore_color.rgb) in palette_hex, (theme, name)
    assert not [sh for sh in s.shapes if sh.shape_type == 13]  # 无图片形状


@pytest.mark.parametrize("theme", ["default", "dark"])
def test_checker_zero_palette_warn_with_icons(theme, tmp_path):
    """验收：带全部图标 + bullets/cards3 图标标记的 deck，check_pptx
    PASS 且零配色 WARN（两主题各一）。"""
    import subprocess
    prs = dl.new_deck(theme=theme)
    s = dl.blank(prs)
    dl.header(s, "八个图标全部只用主题色绘制")
    for i, name in enumerate(dl.ICON_NAMES):
        dl.icon(s, name, 0.7 + (i % 4) * 3.0, 2.0 + (i // 4) * 2.2, size=1.0,
                color="accent" if name in ("warning", "cross") else "secondary")
    dl.add_notes(s, "图标页。\n时长：QA。")
    s2 = dl.bullets(prs, "图标标记让要点性质一眼可分",
                    [("已验证", "对勾。"), ("有风险", "警告。"), ("下一步", "箭头。")],
                    2, 3, icons=["check", "warning", "arrow"])
    dl.add_notes(s2, "要点页。\n时长：QA。")
    s3 = dl.cards3(prs, "三卡图标跟随顶条颜色",
                   [("齿轮卡", "42", "说明。"), ("星标卡", "4.6x", "说明。"),
                    ("时钟卡", "12 天", "说明。")],
                   3, 3, icons=["gear", "star", "clock"])
    dl.add_notes(s3, "三卡页。\n时长：QA。")
    p = tmp_path / f"icons-{theme}.pptx"
    prs.save(str(p))
    checker = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                           "..", "scripts", "check_pptx.py")
    r = subprocess.run([sys.executable, checker, str(p)],
                       capture_output=True, text=True)
    assert r.returncode == 0 and "结果: PASS" in r.stdout
    assert "调色板外" not in r.stdout
    assert "WARN" not in r.stdout


def test_bullets_and_cards3_icons():
    """bullets/cards3 的 icons 接入：逐条/单个字符串/None 回退方块；
    warning 自动 accent；不传 icons 时无图标形状（旧行为不变）。"""
    prs = dl.new_deck()
    s = dl.bullets(prs, "标题", [("甲", "文"), ("乙", "文"), ("丙", "文")], 1, 3,
                   icons=["check", "warning", None])
    assert len(_icon_shapes(s, "check")) == 2        # 圆 + 对勾
    warn = _icon_shapes(s, "warning")
    assert str(warn[0].fill.fore_color.rgb) == str(dl.PALETTE["accent"])
    s2 = dl.bullets(prs, "标题", [("甲", "文")] * 2, 2, 3, icons="arrow")
    assert len(_icon_shapes(s2, "arrow")) == 2       # 单字符串铺满每条
    s3 = dl.bullets(prs, "标题", [("甲", "文")], 3, 3)
    assert _icon_shapes(s3) == []                    # 默认旧小方块
    prs2 = dl.new_deck()
    c = dl.cards3(prs2, "标题", [("卡一", "1", "说明"), ("卡二", "2", "说明"),
                                 ("卡三", "3", "说明")], 1, 1,
                  icons=["gear", "star", "clock"])
    for name in ("gear", "star", "clock"):
        assert _icon_shapes(c, name), name
    star = _icon_shapes(c, "star")[0]
    assert str(star.fill.fore_color.rgb) == str(dl.PALETTE["accent"])  # 中卡
    gear = _icon_shapes(c, "gear")[0]
    assert str(gear.fill.fore_color.rgb) == str(dl.PALETTE["secondary"])
    # 镂空部件 = card 色，与卡面同色
    hole = _icon_shapes(c, "gear")[1]
    assert str(hole.fill.fore_color.rgb) == str(dl.PALETTE["card"])


def test_icon_guards():
    prs = dl.new_deck()
    s = dl.blank(prs)
    with pytest.raises(ValueError):
        dl.icon(s, "rocket", 1, 1)
    with pytest.raises(AssertionError):
        dl.icon(s, "check", 1, 1, size=3.0)
    with pytest.raises(AssertionError):
        dl.bullets(prs, "标题", [("甲", "文")] * 2, 1, 1, icons=["check"])
    with pytest.raises(ValueError):
        dl.cards3(prs, "标题", [("卡", "1", "说明")] * 3, 1, 1,
                  icons=["gear", "star", "rocket"])


# ---------- 动画 timing spike + 检查器（v1.19.0） ----------

def _build_spike(tmp_path):
    import importlib.util
    spec = importlib.util.spec_from_file_location(
        "build_spike",
        os.path.join(os.path.dirname(os.path.abspath(__file__)), "..",
                     "prototypes", "animation-timing", "build_spike.py"))
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod.build(str(tmp_path / "fade-spike.pptx"))


def _run_checker(path):
    import subprocess
    checker = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                           "..", "scripts", "check_pptx.py")
    return subprocess.run([sys.executable, checker, str(path)],
                          capture_output=True, text=True)


def test_animation_timing_spike_passes_checker(tmp_path):
    r = _run_checker(_build_spike(tmp_path))
    assert r.returncode == 0, r.stdout
    assert "动画: 1 个 preset 效果" in r.stdout
    assert "结果: PASS" in r.stdout


def test_checker_fails_on_duplicate_ctn_id_and_dangling_sptgt(tmp_path):
    from pptx import Presentation
    for mutate, needle in (
            (lambda t: t.iter(qn("p:cTn")).__next__().set("id", "2"),
             "重复"),
            (lambda t: [e.set("spid", "9999")
                        for e in t.iter(qn("p:spTgt"))],
             "不指向本页任何形状")):
        p = _build_spike(tmp_path)
        prs = Presentation(p)
        timing = prs.slides[0]._element.find(qn("p:timing"))
        mutate(timing)
        prs.save(p)
        r = _run_checker(p)
        assert r.returncode == 1, r.stdout
        assert needle in r.stdout


# ---------- 进入动画 API（v1.20.0，spike 收进 deck_lib） ----------

def _entrance_deck():
    prs = dl.new_deck()
    s = dl.bullets(
        prs, "两个强调框依次点击淡入，其余内容保持静态",
        [("静态区", "标题与要点不带动画，放映开始即可见"),
         ("动画区", "下方两框各一次点击、700ms 淡入")],
        page_no=1, total=1, kicker="ENTRANCE ANIMATION")
    box1 = dl.add_text(s, 0.67, 5.35, 8.6, 0.55,
                       [("▶ 第一次点击淡入（fade · 700ms）",
                         dict(size=20, bold=True, color="accent_text"))])
    box2 = dl.add_text(s, 0.67, 6.05, 8.6, 0.55,
                       [("▶ 第二次点击淡入（fade · 700ms）",
                         dict(size=20, bold=True, color="secondary"))])
    dl.add_notes(s, "动画页：点击两次，两框依次淡入。\n"
                    "时长提示：本页只验证动画结构，讲 30 秒即可。")
    return prs, s, box1, box2


def test_add_entrance_double_click_merges_one_tree(tmp_path):
    """双形状双点击：同一棵 timing 树、id 续排唯一、检查器动画计数=2。"""
    prs, s, box1, box2 = _entrance_deck()
    assert s._element.find(qn("p:timing")) is None  # opt-in：不调用无 timing
    t1 = dl.add_entrance(s, box1)
    t2 = dl.add_entrance(s, box2, duration_ms=450)
    assert t1 is t2
    assert len(s._element.findall(qn("p:timing"))) == 1
    assert len(t1.findall(qn("p:tnLst"))) == 1
    ids = [int(c.get("id")) for c in t1.iter(qn("p:cTn"))]
    assert ids == list(range(1, 13))  # 骨架 2 + 每效果 5，续排不重号
    presets = [c for c in t1.iter(qn("p:cTn")) if c.get("presetID")]
    assert [c.get("presetID") for c in presets] == ["10", "10"]
    assert all(c.get("presetClass") == "entr"
               and c.get("nodeType") == "clickEffect" for c in presets)
    clicks = [c for c in t1.iter(qn("p:cond")) if c.get("evt") == "onClick"]
    assert len(clicks) == 2  # 每次点击一个 par
    spids = [e.get("spid") for e in t1.iter(qn("p:spTgt"))]
    assert spids == [str(box1.shape_id)] * 2 + [str(box2.shape_id)] * 2
    durs = [c.get("dur") for c in t1.iter(qn("p:cTn"))
            if c.getparent().tag == qn("p:cBhvr")
            and c.getparent().getparent().tag == qn("p:animEffect")]
    assert durs == ["700", "450"]
    p = str(tmp_path / "entrance.pptx")
    prs.save(p)
    r = _run_checker(p)
    assert r.returncode == 0, r.stdout
    assert "动画: 2 个 preset 效果" in r.stdout
    assert "结果: PASS" in r.stdout


def test_add_entrance_merges_into_existing_timing():
    """已有 timing（spike 写的）只追加不重建：同一元素、id 从最大值续排。"""
    import importlib.util
    spec = importlib.util.spec_from_file_location(
        "build_spike",
        os.path.join(os.path.dirname(os.path.abspath(__file__)), "..",
                     "prototypes", "animation-timing", "build_spike.py"))
    spike = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(spike)
    prs, s, box1, box2 = _entrance_deck()
    spike.add_fade_entrance(s, box1)
    before = s._element.find(qn("p:timing"))
    merged = dl.add_entrance(s, box2)
    assert merged is before
    ids = [int(c.get("id")) for c in merged.iter(qn("p:cTn"))]
    assert ids == list(range(1, 13))
    # 无 mainSeq 的外来 timing：报错且原树不动（不许覆盖重建）
    prs2, s2, b1, _ = _entrance_deck()
    sld = s2._element
    timing = sld.makeelement(qn("p:timing"), {})
    tn_lst = timing.makeelement(qn("p:tnLst"), {})
    timing.append(tn_lst)
    sld.append(timing)
    with pytest.raises(ValueError, match="mainSeq"):
        dl.add_entrance(s2, b1)
    assert s2._element.find(qn("p:timing")) is timing
    assert len(list(timing.iter(qn("p:cTn")))) == 0


def test_add_entrance_guards():
    prs, s, box1, _ = _entrance_deck()
    with pytest.raises(ValueError, match="未知进入动画"):
        dl.add_entrance(s, box1, kind="fly")
    with pytest.raises(ValueError, match="触发方式"):
        dl.add_entrance(s, box1, trigger="after")
    for bad in (0, -5, "700", True):
        with pytest.raises(ValueError, match="duration_ms"):
            dl.add_entrance(s, box1, duration_ms=bad)
    other = dl.blank(prs)
    foreign = dl.add_text(other, 0.67, 1, 5, 0.5,
                          [("别页的框", dict(size=20))])
    with pytest.raises(ValueError, match="不在本页"):
        dl.add_entrance(s, foreign)
    assert s._element.find(qn("p:timing")) is None  # 报错不留半棵树


def test_add_entrance_position_with_transition():
    """timing 落在 transition 之后；先动画后转场顺序也不乱。"""
    prs, s, box1, _ = _entrance_deck()
    dl.add_entrance(s, box1)
    dl.set_transition(s, "fade", 600)
    tags = [c.tag.split("}")[-1] for c in s._element]
    assert tags.index("transition") < tags.index("timing")


def _triggers_deck():
    prs = dl.new_deck()
    s = dl.bullets(prs, "一次点击带出三框，同现与接续各一框",
                   [("触发档", "click / with / after")],
                   page_no=1, total=1, kicker="ENTRANCE TRIGGERS")
    boxes = [dl.add_text(s, 0.67, y, 8.6, 0.55,
                         [(t, dict(size=20, bold=True, color=c))])
             for y, t, c in [(4.6, "▶ 点击淡入（click）", "accent_text"),
                             (5.3, "▶ 与上一框同时（with_previous）",
                              "secondary"),
                             (6.0, "▶ 上一框后自动接续（after_previous）",
                              "accent_text")]]
    dl.add_notes(s, "触发档验证页：点一次，三框按 click/with/after 出现。")
    return prs, s, boxes


def test_add_entrance_with_after_triggers(tmp_path):
    """click+with+after：一个点击步、with 同组、after 新组、id 续排。"""
    prs, s, boxes = _triggers_deck()
    dl.add_entrance(s, boxes[0])
    dl.add_entrance(s, boxes[1], trigger="with_previous")
    t = dl.add_entrance(s, boxes[2], trigger="after_previous",
                        duration_ms=450)
    ids = [int(c.get("id")) for c in t.iter(qn("p:cTn"))]
    assert ids == list(range(1, 15))  # 骨架 2 + click 5 + with 3 + after 4
    presets = [c for c in t.iter(qn("p:cTn")) if c.get("presetClass")]
    assert [c.get("nodeType") for c in presets] == [
        "clickEffect", "withEffect", "afterEffect"]
    assert all(c.get("presetID") == "10" for c in presets)
    clicks = [c for c in t.iter(qn("p:cond")) if c.get("evt") == "onClick"]
    assert len(clicks) == 1  # 三档同属一个点击步，只点一次
    # with 与 click 同并行组（同一 childTnLst），after 在同点击步的另一组
    def group_of(preset):
        return preset.getparent().getparent()
    assert group_of(presets[0]) is group_of(presets[1])
    assert group_of(presets[2]) is not group_of(presets[0])
    step_of = lambda g: g.getparent().getparent().getparent()  # noqa: E731
    assert step_of(group_of(presets[2])) is step_of(group_of(presets[0]))
    spids = [e.get("spid") for e in t.iter(qn("p:spTgt"))]
    assert spids == [str(b.shape_id) for b in boxes for _ in range(2)]
    p = str(tmp_path / "triggers.pptx")
    prs.save(p)
    r = _run_checker(p)
    assert r.returncode == 0, r.stdout
    assert "动画: 3 个 preset 效果" in r.stdout
    assert "WARN" not in r.stdout
    assert "结果: PASS" in r.stdout


def test_add_entrance_with_after_require_previous():
    """无前置效果时 with/after 报错且不留半棵树；click 后即可挂。"""
    prs, s, boxes = _triggers_deck()
    for trigger in ("with_previous", "after_previous"):
        with pytest.raises(ValueError, match="前置"):
            dl.add_entrance(s, boxes[0], trigger=trigger)
    assert s._element.find(qn("p:timing")) is None
    dl.add_entrance(s, boxes[0])
    dl.add_entrance(s, boxes[1], trigger="after_previous")
    # after 之后再 with：挂进 after 的组（与接续效果同时），不报错
    t = dl.add_entrance(s, boxes[2], trigger="with_previous")
    presets = [c for c in t.iter(qn("p:cTn")) if c.get("presetClass")]
    assert [c.get("nodeType") for c in presets] == [
        "clickEffect", "afterEffect", "withEffect"]
    group_of = lambda preset: preset.getparent().getparent()  # noqa: E731
    assert group_of(presets[1]) is group_of(presets[2])


def test_check_timing_illegal_trigger_combos(tmp_path):
    """检查器非法组合反例：with 打头悬空、步内第二个 clickEffect 均 FAIL。"""
    for mutate, needle in (
            (lambda ps: ps[0].set("nodeType", "withEffect"), "悬空"),
            (lambda ps: ps[1].set("nodeType", "clickEffect"),
             "第二个 clickEffect")):
        prs, s, boxes = _triggers_deck()
        dl.add_entrance(s, boxes[0])
        dl.add_entrance(s, boxes[1], trigger="with_previous")
        t = s._element.find(qn("p:timing"))
        mutate([c for c in t.iter(qn("p:cTn")) if c.get("presetClass")])
        p = str(tmp_path / "bad.pptx")
        prs.save(p)
        r = _run_checker(p)
        assert r.returncode == 1, r.stdout
        assert needle in r.stdout


def test_add_entrance_appear_three_triggers(tmp_path):
    """appear 档（v1.30.0）：presetID=1、无 animEffect、preset cTn 带
    dur 作效果槽位；三触发档全通，检查器 PASS 零 WARN。"""
    prs, s, boxes = _triggers_deck()
    dl.add_entrance(s, boxes[0], kind="appear")
    dl.add_entrance(s, boxes[1], kind="appear", trigger="with_previous",
                    duration_ms=300)
    t = dl.add_entrance(s, boxes[2], kind="appear",
                        trigger="after_previous", duration_ms=450)
    ids = [int(c.get("id")) for c in t.iter(qn("p:cTn"))]
    # 骨架 2 + click 4（click/hold/preset/set）+ with 2 + after 3（hold/preset/set）
    assert ids == list(range(1, 12))
    presets = [c for c in t.iter(qn("p:cTn")) if c.get("presetClass")]
    assert [c.get("presetID") for c in presets] == ["1", "1", "1"]
    assert [c.get("nodeType") for c in presets] == [
        "clickEffect", "withEffect", "afterEffect"]
    assert [c.get("dur") for c in presets] == ["700", "300", "450"]
    assert list(t.iter(qn("p:animEffect"))) == []  # appear 无 filter
    spids = [e.get("spid") for e in t.iter(qn("p:spTgt"))]
    assert spids == [str(b.shape_id) for b in boxes]  # 每效果只有 set 一处
    p = str(tmp_path / "appear.pptx")
    prs.save(p)
    r = _run_checker(p)
    assert r.returncode == 0, r.stdout
    assert "动画: 3 个 preset 效果" in r.stdout
    assert "WARN" not in r.stdout
    assert "结果: PASS" in r.stdout


def test_check_timing_preset_filter_pairing(tmp_path):
    """检查器 presetID↔filter 配对（v1.30.0）：已知档配错 FAIL，
    未知 presetID 只验结构不判配对（外来 deck 不误杀）。"""
    # fade 带错 filter / fade 缺 filter / appear 带 filter 均 FAIL
    def fade_wrong_filter(t):
        next(t.iter(qn("p:animEffect"))).set("filter", "wipe")

    def fade_no_filter(t):
        eff = next(t.iter(qn("p:animEffect")))
        eff.getparent().remove(eff)

    for mutate in (fade_wrong_filter, fade_no_filter):
        prs, s, boxes = _triggers_deck()
        dl.add_entrance(s, boxes[0])  # fade
        mutate(s._element.find(qn("p:timing")))
        p = str(tmp_path / "bad-pair.pptx")
        prs.save(p)
        r = _run_checker(p)
        assert r.returncode == 1, r.stdout
        assert "已知配对" in r.stdout
    prs, s, boxes = _triggers_deck()
    dl.add_entrance(s, boxes[0], kind="appear")
    t = s._element.find(qn("p:timing"))
    preset = [c for c in t.iter(qn("p:cTn")) if c.get("presetClass")][0]
    eff = preset.makeelement(qn("p:animEffect"),
                             {"transition": "in", "filter": "fade"})
    preset.find(qn("p:childTnLst")).append(eff)
    p = str(tmp_path / "bad-appear.pptx")
    prs.save(p)
    r = _run_checker(p)
    assert r.returncode == 1, r.stdout
    assert "已知配对" in r.stdout
    # 未知 presetID=99 带任意 filter：结构合法即 PASS，不判配对
    prs, s, boxes = _triggers_deck()
    dl.add_entrance(s, boxes[0])
    t = s._element.find(qn("p:timing"))
    [c for c in t.iter(qn("p:cTn"))
     if c.get("presetClass")][0].set("presetID", "99")
    next(t.iter(qn("p:animEffect"))).set("filter", "wipe")
    p = str(tmp_path / "unknown-preset.pptx")
    prs.save(p)
    r = _run_checker(p)
    assert r.returncode == 0, r.stdout
    assert "结果: PASS" in r.stdout


# ---------- chart_page 图表类型扩展（v1.21.0） ----------

def test_chart_page_bar_category_order_and_theme():
    """bar：类目顺序与传入一致靠 reverse_order + valAx crosses=max
    （默认渲染首类目在底、只 reverse 时数值标签跑顶部，pitfalls
    §6.6 实测）；系列填充/标签字体仍跟随主题（含 a:ea）。"""
    prs = dl.new_deck()
    s = dl.chart_page(prs, "长类目名横条更可读", ["第一类目", "第二类目"],
                      [("今年", [42, 28], "secondary")],
                      ["注解"], 1, 1, unit="万件", kind="bar")
    ch = _chart_of(s)
    from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION
    assert ch.chart_type == XL_CHART_TYPE.BAR_CLUSTERED
    assert ch.category_axis.reverse_order is True
    crosses = ch.value_axis._element.find(qn("c:crosses"))
    assert crosses is not None and crosses.get("val") == "max"
    ser = ch.series[0]
    assert str(ser.format.fill.fore_color.rgb) == str(dl.PALETTE["secondary"])
    assert ser.data_labels.position == XL_LABEL_POSITION.OUTSIDE_END
    assert str(ser.data_labels.font.color.rgb) == str(dl.PALETTE["ink"])
    ea = ch.category_axis.tick_labels.font._rPr.find(qn("a:ea"))
    assert ea is not None and ea.get("typeface") == dl.FONT_ZH


def test_chart_page_line_series_styling():
    """line：系列色走线条（2.75pt）+ 圆标记点填充，不走面填充；
    数据标签 ABOVE（OUTSIDE_END 对折线非法）；不平滑。"""
    prs = dl.new_deck()
    s = dl.chart_page(prs, "趋势连续走高三倍", ["一月", "二月", "三月"],
                      [("今年", [12, 28, 42], "secondary"),
                       ("去年", [9, 14, 20], "accent")],
                      ["注解"], 1, 1, kind="line")
    ch = _chart_of(s)
    from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_MARKER_STYLE
    assert ch.chart_type == XL_CHART_TYPE.LINE_MARKERS
    for ser, ckey in zip(ch.series, ("secondary", "accent")):
        assert str(ser.format.line.color.rgb) == str(dl.PALETTE[ckey])
        assert ser.format.line.width.pt == 2.75
        assert ser.marker.style == XL_MARKER_STYLE.CIRCLE
        assert ser.marker.size == 7
        assert str(ser.marker.format.fill.fore_color.rgb) == str(dl.PALETTE[ckey])
        assert ser.smooth is False
        assert ser.data_labels.position == XL_LABEL_POSITION.ABOVE
        assert str(ser.data_labels.font.color.rgb) == str(dl.PALETTE["ink"])


def test_chart_page_unknown_kind_raises_without_slide():
    prs = dl.new_deck()
    with pytest.raises(ValueError, match="kind"):
        dl.chart_page(prs, "标题", ["A"], [("系列", [1], "secondary")],
                      ["注解"], 1, 1, kind="pie")
    assert len(prs.slides._sldIdLst) == 0     # 报错不建页


def test_chart_page_default_kind_is_column():
    prs = dl.new_deck()
    s = dl.chart_page(prs, "默认仍是竖柱图", ["甲类", "乙类"],
                      [("系列", [1, 2], "secondary")], ["注解"], 1, 1)
    from pptx.enum.chart import XL_CHART_TYPE
    ch = _chart_of(s)
    assert ch.chart_type == XL_CHART_TYPE.COLUMN_CLUSTERED
    assert ch.category_axis.reverse_order is False


# ---------- chart_page 数值格式与值轴界（v1.28.0） ----------

@pytest.mark.parametrize("fmt,vals", [
    ("0%", [0.35, 0.62]),
    ("#,##0", [12000, 35000]),
    ('0.0,,"M"', [1200000, 3500000]),
])
def test_chart_value_format_applies_to_labels_and_ticks(fmt, vals):
    """value_format 必须同时落数据标签与值轴刻度（只改一处自相矛盾），
    且 number_format_is_linked=False（不跟随源数据格式）。"""
    prs = dl.new_deck()
    s = dl.chart_page(prs, "格式两处必须一致", ["甲类", "乙类"],
                      [("今年", vals, "secondary"),
                       ("去年", [v / 2 for v in vals], "accent")],
                      ["注解"], 1, 1, value_format=fmt)
    ch = _chart_of(s)
    assert ch.value_axis.tick_labels.number_format == fmt
    assert ch.value_axis.tick_labels.number_format_is_linked is False
    for ser in ch.series:
        assert ser.data_labels.number_format == fmt
        assert ser.data_labels.number_format_is_linked is False


def test_chart_axis_bounds_and_major_unit_readback():
    prs = dl.new_deck()
    s = dl.chart_page(prs, "值轴界按传入生效", ["甲类", "乙类"],
                      [("系列", [0.35, 0.62], "secondary")], ["注解"], 1, 1,
                      value_format="0%", axis_min=0, axis_max=1,
                      axis_major=0.25)
    va = _chart_of(s).value_axis
    assert va.minimum_scale == 0
    assert va.maximum_scale == 1
    assert va.major_unit == 0.25


@pytest.mark.parametrize("kwargs", [
    dict(axis_min=10, axis_max=10),
    dict(axis_min=20, axis_max=10),
    dict(axis_major=0),
    dict(axis_major=-5),
    dict(value_format=""),
    dict(axis_min=float("nan")),
    dict(axis_max="100"),
])
def test_chart_value_options_guard_raises_without_slide(kwargs):
    prs = dl.new_deck()
    with pytest.raises(ValueError):
        dl.chart_page(prs, "标题", ["A"], [("系列", [1], "secondary")],
                      ["注解"], 1, 1, **kwargs)
    assert len(prs.slides._sldIdLst) == 0     # 报错不建页


@pytest.mark.parametrize("kind", ["bar", "line"])
def test_chart_value_options_apply_to_bar_and_line(kind):
    """bar 的值轴是横轴、line 同理：格式与轴界走同一 value_axis。"""
    prs = dl.new_deck()
    s = dl.chart_page(prs, "横条折线同样生效", ["甲类", "乙类"],
                      [("系列", [12000, 35000], "secondary")], ["注解"],
                      1, 1, kind=kind, value_format="#,##0",
                      axis_min=0, axis_max=40000, axis_major=10000)
    ch = _chart_of(s)
    assert ch.value_axis.tick_labels.number_format == "#,##0"
    assert ch.series[0].data_labels.number_format == "#,##0"
    assert ch.value_axis.minimum_scale == 0
    assert ch.value_axis.maximum_scale == 40000
    assert ch.value_axis.major_unit == 10000


def test_checker_warns_on_truncated_bar_axis_not_line(tmp_path):
    """柱/条形 axis_min>0 → WARN（截断轴）；折线同下限不报；
    axis_min=0 不报。只 WARN 不 FAIL。"""
    for kind, axis_min, expect_warn in (
            ("column", 80, True), ("bar", 80, True),
            ("line", 80, False), ("column", 0, False)):
        prs = dl.new_deck()
        s = dl.chart_page(prs, "截断轴必须被看见", ["甲类", "乙类"],
                          [("系列", [92, 98], "secondary")], ["注解"],
                          1, 1, kind=kind, axis_min=axis_min,
                          axis_max=100)
        dl.add_notes(s, "备注：值轴下限为自觉选择，理由写在这里。")
        p = str(tmp_path / f"{kind}-{axis_min}.pptx")
        prs.save(p)
        r = _run_checker(p)
        assert r.returncode == 0, r.stdout
        assert ("值轴下限 80 > 0（截断轴" in r.stdout) is expect_warn, \
            (kind, axis_min, r.stdout)


# ---------- chart_page 堆积条 stacked_bar（v1.31.0） ----------

def test_chart_page_stacked_bar_order_labels_and_theme():
    """stacked_bar：BAR_STACKED 原生类型、类目倒序修正同 bar
    （reverse_order + crosses=max，探针实测默认首类目在底）；
    系列（段）顺序与传入一致；数据标签段内居中 CENTER，标签色
    逐段按对比度选——默认主题 primary/secondary/gray 段浅字
    on_deep、accent 段深字 ink（固定 ink 压 primary 仅 1.22:1）。"""
    prs = dl.new_deck()
    s = dl.chart_page(prs, "构成以首段为主", ["第一类目", "第二类目"],
                      [("甲段", [0.45, 0.30], "primary"),
                       ("乙段", [0.25, 0.35], "secondary"),
                       ("丙段", [0.20, 0.20], "accent"),
                       ("丁段", [0.10, 0.15], "gray")],
                      ["注解"], 1, 1, kind="stacked_bar",
                      value_format="0%", axis_min=0, axis_max=1,
                      axis_major=0.25)
    ch = _chart_of(s)
    from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION
    assert ch.chart_type == XL_CHART_TYPE.BAR_STACKED
    assert ch.category_axis.reverse_order is True
    crosses = ch.value_axis._element.find(qn("c:crosses"))
    assert crosses is not None and crosses.get("val") == "max"
    assert [ser.name for ser in ch.series] == ["甲段", "乙段", "丙段", "丁段"]
    assert ch.has_legend is True
    expect_label = {"primary": "on_deep", "secondary": "on_deep",
                    "accent": "ink", "gray": "on_deep"}
    for ser, ckey in zip(ch.series,
                         ("primary", "secondary", "accent", "gray")):
        assert str(ser.format.fill.fore_color.rgb) == str(dl.PALETTE[ckey])
        assert ser.data_labels.position == XL_LABEL_POSITION.CENTER
        assert str(ser.data_labels.font.color.rgb) == \
            str(dl.PALETTE[expect_label[ckey]])
        assert ser.data_labels.number_format == "0%"
    va = ch.value_axis
    assert va.tick_labels.number_format == "0%"
    assert va.minimum_scale == 0 and va.maximum_scale == 1
    assert va.major_unit == 0.25


def test_chart_page_stacked_bar_over_four_segments_raises_without_slide():
    """规范上限 ≤4 段进守卫：5 段报错且不建页；恰好 4 段可建。"""
    prs = dl.new_deck()
    five = [(f"段{i}", [0.2], "secondary") for i in range(5)]
    with pytest.raises(ValueError, match="≤4"):
        dl.chart_page(prs, "标题", ["A"], five, ["注解"], 1, 1,
                      kind="stacked_bar")
    assert len(prs.slides._sldIdLst) == 0     # 报错不建页
    dl.chart_page(prs, "四段构成看得清", ["A"], five[:4], ["注解"],
                  1, 1, kind="stacked_bar")
    assert len(prs.slides._sldIdLst) == 1


def test_segment_label_color_contrast_all_themes():
    """标签色三候选（ink/on_deep/bg）取对比度最高：常用四色
    primary/secondary/accent/gray 在三主题下实测均 ≥4.5:1；
    暗色主题系列填充偏亮、靠 bg 深字兜底（ink/on_deep 同为浅字，
    只有 1.86–2.20:1）。"""
    def ratio(a, b):
        la, lb = dl._rel_luminance(a), dl._rel_luminance(b)
        hi, lo = max(la, lb), min(la, lb)
        return (hi + 0.05) / (lo + 0.05)

    for theme in ("default", "inkblue-windows", "dark"):
        dl.new_deck(theme=theme)
        for ckey in ("primary", "secondary", "accent", "gray"):
            label = dl._segment_label_color(ckey)
            assert label in ("ink", "on_deep", "bg")
            assert ratio(dl.PALETTE[label], dl.PALETTE[ckey]) >= 4.5, \
                (theme, ckey, label)
        if theme == "dark":
            assert dl._segment_label_color("primary") == "bg"
    dl.new_deck()     # 复位默认主题，不污染后续用例


def test_checker_warns_on_truncated_stacked_bar_axis(tmp_path):
    """堆积条条长编码总量：axis_min>0 同样截断轴 WARN（chart_type
    含 BAR 的既有判定覆盖 BAR_STACKED）；axis_min=0 不报。"""
    for axis_min, expect_warn in ((0.1, True), (0, False)):
        prs = dl.new_deck()
        s = dl.chart_page(prs, "堆积条截断同样误导", ["甲类", "乙类"],
                          [("甲段", [0.6, 0.5], "primary"),
                           ("乙段", [0.4, 0.5], "accent")],
                          ["注解"], 1, 1, kind="stacked_bar",
                          value_format="0%", axis_min=axis_min,
                          axis_max=1)
        dl.add_notes(s, "备注：值轴下限为自觉选择，理由写在这里。")
        p = str(tmp_path / f"stacked-{axis_min}.pptx")
        prs.save(p)
        r = _run_checker(p)
        assert r.returncode == 0, r.stdout
        assert ("（截断轴" in r.stdout) is expect_warn, (axis_min, r.stdout)


# ---------- 图片有效 DPI / 拉伸检查（v1.22.0） ----------

def test_picture_quality_unit_thresholds_and_crop():
    """阈值口径：<100 DPI 报警、100–150（低于制作建议）不报警；
    crop 必须计入有效像素——重裁后有效 DPI 跌破 100 要报，
    按整图像素算（167 DPI）会漏报。"""
    chk = _load_checker()
    q = chk.picture_quality_issues
    # 200×150 显示 4×3in = 50 DPI，比例一致 → 只报 DPI
    issues = q(200, 150, 0, 0, 0, 0, 4, 3)
    assert len(issues) == 1 and "有效 DPI 50" in issues[0]
    # 480×360 显示 4×3in = 120 DPI：低于 150 建议、≥100 报警值 → 不报
    assert q(480, 360, 0, 0, 0, 0, 4, 3) == []
    # 恰好 100 DPI 不报（<100 才报）
    assert q(400, 300, 0, 0, 0, 0, 4, 3) == []
    # 四边各裁 25%：有效 1000×750 显示 12×9in = 83 DPI → 报（整图口径 167 会漏）
    issues = q(2000, 1500, 0.25, 0.25, 0.25, 0.25, 12, 9)
    assert len(issues) == 1 and "有效 DPI 83" in issues[0]
    # 拉伸：1600×1200（4:3）显示 6×3in（2:1），DPI 足够 → 只报拉伸
    issues = q(1600, 1200, 0, 0, 0, 0, 6, 3)
    assert len(issues) == 1 and "拉伸" in issues[0] and "50.0%" in issues[0]
    # 偏差 1% 内不报（2% 容差吸收取整）
    assert q(1600, 1200, 0, 0, 0, 0, 4.04, 3) == []


def test_checker_picture_quality_end_to_end(tmp_path):
    """合成三例：低清大图命中 DPI WARN、拉伸图命中比例 WARN、
    add_image_cover 正常裁切零命中（crop 计入，不许误报）；WARN 不阻断 PASS。"""
    from pptx.util import Inches as _In
    # p1 低清：200×150 显示 4×3in = 50 DPI，比例一致
    # p2 拉伸：1600×1200 显示 6×3in，比例偏差 50%
    # p3 cover：2400×800 全景裁进全幅框，有效 DPI≈107、裁后比例与框一致
    prs = dl.new_deck()
    s1 = dl.blank(prs)
    s1.shapes.add_picture(_make_img(tmp_path, "low.png", 200, 150),
                          _In(0.67), _In(0.5), _In(4), _In(3))
    dl.add_notes(s1, "低清例。\n时长提示：验证页。")
    s2 = dl.blank(prs)
    s2.shapes.add_picture(_make_img(tmp_path, "stretch.png", 1600, 1200),
                          _In(0.67), _In(0.5), _In(6), _In(3))
    dl.add_notes(s2, "拉伸例。\n时长提示：验证页。")
    s3 = dl.blank(prs)
    dl.add_image_cover(s3, _make_img(tmp_path, "pano.png", 2400, 800),
                       0, 0, dl.SLIDE_W, dl.SLIDE_H)
    dl.add_notes(s3, "cover 例。\n时长提示：验证页。")
    p = str(tmp_path / "pic-quality.pptx")
    prs.save(p)
    r = _run_checker(p)
    assert r.returncode == 0, r.stdout          # 只 WARN 不 FAIL
    assert "结果: PASS" in r.stdout
    assert "p1: 图片有效 DPI 50" in r.stdout
    assert "p1: 图片疑似非等比拉伸" not in r.stdout
    assert "p2: 图片疑似非等比拉伸" in r.stdout
    assert "p2: 图片有效 DPI" not in r.stdout
    assert "p3: 图片有效 DPI" not in r.stdout
    assert "p3: 图片疑似非等比拉伸" not in r.stdout


def test_checker_examples_no_new_picture_warns():
    """两示例 deck 回归：零新增图片质量 WARN（基线零 WARN）。"""
    ex_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                          "..", "examples")
    for name in ("server-hardware-intro.pptx", "ai-tools-selection.pptx"):
        r = _run_checker(os.path.join(ex_dir, name))
        assert r.returncode == 0, r.stdout
        assert "WARN" not in r.stdout, (name, r.stdout)


def _descr_of(shape):
    for el in shape._element.iter():
        if el.tag == qn("p:cNvPr"):
            return el.get("descr")
    return None


def test_alt_text_written_to_pictures_and_chart(tmp_path):
    """v1.24.0：image_full/image_side/gallery4 三元组/chart_page 的 alt
    写进 cNvPr/@descr 且实读回一致；gallery4 二元组与不传 alt 不写 descr。"""
    img = _make_img(tmp_path, "alt.png", 1600, 900)
    prs = dl.new_deck()
    s1 = dl.image_full(prs, img, "全幅标题", alt="机房冷通道全景，蓝色照明")
    pics = [sh for sh in s1.shapes if sh.shape_type == 13]
    assert [_descr_of(p) for p in pics] == ["机房冷通道全景，蓝色照明"]
    s2 = dl.image_side(prs, "侧栏标题", [("要点", "正文")], img, 2, 4,
                       alt="服务器前面板特写")
    pics = [sh for sh in s2.shapes if sh.shape_type == 13]
    assert [_descr_of(p) for p in pics] == ["服务器前面板特写"]
    s3 = dl.gallery4(prs, "四宫格", [(img, "甲", "图甲说明"), (img, "乙"),
                                     (img, "丙", "图丙说明"), (img, "丁")],
                     3, 4)
    pics = [sh for sh in s3.shapes if sh.shape_type == 13]
    # 二元组不写 alt：descr 保持 python-pptx 默认的源文件名（不算覆盖，
    # 见 check_pptx.alt_coverage），逐字节兼容旧输出
    assert [_descr_of(p) for p in pics] == ["图甲说明", "alt.png",
                                            "图丙说明", "alt.png"]
    s4 = dl.chart_page(prs, "图表标题", ["A", "B"], [("系列", [1, 2], "primary")],
                       ["注解"], 4, 4, alt="柱状图：B 为 A 的两倍")
    charts = [sh for sh in s4.shapes if getattr(sh, "has_chart", False)]
    assert [_descr_of(c) for c in charts] == ["柱状图：B 为 A 的两倍"]


def test_alt_empty_raises_without_slide(tmp_path):
    """空 alt 报错且不建页（同未知 kind 口径）；add_image_cover 同样。"""
    img = _make_img(tmp_path, "alt2.png", 800, 600)
    prs = dl.new_deck()
    n0 = len(prs.slides._sldIdLst)
    with pytest.raises(ValueError):
        dl.image_full(prs, img, "标题", alt="  ")
    with pytest.raises(ValueError):
        dl.chart_page(prs, "标题", ["A"], [("系列", [1], "primary")],
                      ["注解"], 1, 1, alt="")
    with pytest.raises(ValueError):
        dl.gallery4(prs, "标题", [(img, "甲", "")] + [(img, "x")] * 3, 1, 1)
    assert len(prs.slides._sldIdLst) == n0
    s = dl.blank(prs)
    with pytest.raises(ValueError):
        dl.add_image_cover(s, img, 0, 0, 4, 3, alt="")


def test_checker_alt_coverage_line(tmp_path):
    """check_pptx alt 覆盖行计数正确（图片+图表），缺 alt 不报警。"""
    img = _make_img(tmp_path, "alt3.png", 1600, 900)
    prs = dl.new_deck()
    dl.image_full(prs, img, "有 alt 的全幅页", alt="全幅图说明")
    dl.image_side(prs, "无 alt 的侧栏页", [("要点", "正文")], img, 2, 3)
    dl.chart_page(prs, "有 alt 的图表页", ["A", "B"],
                  [("系列", [1, 2], "primary")], ["注解"], 3, 3,
                  alt="图表说明")
    for s in prs.slides:
        dl.add_notes(s, "验证页。\n时长提示：无。")
    p = str(tmp_path / "alt.pptx")
    prs.save(p)
    r = _run_checker(p)
    assert r.returncode == 0, r.stdout
    assert "alt 覆盖: 2 / 3（图片+图表）" in r.stdout
    assert "结果: PASS" in r.stdout


# ---------- 目录内部跳转（v1.25.0） ----------

def _hlinks(slide):
    return list(slide._element.iter(qn("a:hlinkClick")))


def test_toc_targets_link_to_slides(tmp_path):
    """targets 三形态（slide 对象/页序号/None）：hlinkClick 挂标题 run、
    r:id 解析到目标 slide part、u="none"、rPr 子序在 latin/ea/cs 之后；
    move_slide 把目录挪到封面后链接目标不变；检查器 PASS 零 WARN。"""
    prs = dl.new_deck()
    dl.cover(prs, "跳转验证", "副题", "")
    s_a = dl.bullets(prs, "第一章结论先行，跳转落点正确",
                     [("要点甲", "正文甲")], 3, 5)
    s_b = dl.bullets(prs, "第二章页序号解析，挪页不影响目标",
                     [("要点乙", "正文乙")], 4, 5)
    dl.bullets(prs, "第三章无链接条目保持纯文本", [("要点丙", "正文丙")], 5, 5)
    toc = dl.toc(prs, [("第一章", "slide 对象"), ("第二章", "页序号"),
                       ("第三章", "不挂链接")], 2, 5,
                 targets=[s_a, 3, None])  # 调用时 s_b 是第 3 页
    links = _hlinks(toc)
    assert len(links) == 2
    assert [toc.part.rels[el.get(qn("r:id"))].target_part
            for el in links] == [s_a.part, s_b.part]
    for el in links:
        assert el.get("action") == "ppaction://hlinksldjump"
        r_pr = el.getparent()
        assert r_pr.get("u") == "none"
        tags = [c.tag.split("}")[-1] for c in r_pr]
        assert tags.index("hlinkClick") > tags.index("cs")
    dl.move_slide(prs, toc, 1)
    assert [s.part for s in prs.slides][1] is toc.part
    assert [toc.part.rels[el.get(qn("r:id"))].target_part
            for el in _hlinks(toc)] == [s_a.part, s_b.part]
    for s in prs.slides:
        dl.add_notes(s, "验证页。\n时长提示：无。")
    p = str(tmp_path / "toc-links.pptx")
    prs.save(p)
    r = _run_checker(p)
    assert r.returncode == 0, r.stdout
    assert "链接: 2 个 hlinkClick（内部跳转 2 个" in r.stdout
    assert "WARN" not in r.stdout


def test_toc_without_targets_has_no_links():
    """不传 targets：无 hlinkClick、toc part 无 slide rel（旧行为）。"""
    prs = dl.new_deck()
    dl.cover(prs, "标题", "副题", "")
    toc = dl.toc(prs, [("条目", "说明")], 2, 2)
    assert _hlinks(toc) == []
    assert all("slide" != rel.reltype.split("/")[-1]
               for rel in toc.part.rels.values())


def test_toc_targets_guards_raise_without_slide():
    """长度不符/页序号越界/外来 slide/bool 报错且不建页；
    move_slide 越界/外来 slide 报错不动顺序。"""
    prs = dl.new_deck()
    dl.cover(prs, "标题", "副题", "")
    other = dl.new_deck()
    foreign = dl.cover(other, "外来", "副题", "")
    prs = dl.new_deck()
    dl.cover(prs, "标题", "副题", "")
    n0 = len(prs.slides._sldIdLst)
    for bad in ([1, 2], [99], [0], [foreign], [True], ["2"]):
        with pytest.raises(ValueError):
            dl.toc(prs, [("条目", "说明")], 2, 2, targets=bad)
    assert len(prs.slides._sldIdLst) == n0
    toc = dl.toc(prs, [("条目", "说明")], 2, 2)
    with pytest.raises(ValueError):
        dl.move_slide(prs, toc, 5)
    with pytest.raises(ValueError):
        dl.move_slide(prs, foreign, 0)
    assert [s.part for s in prs.slides][-1] is toc.part


def test_checker_link_counterexamples():
    """检查器链接反例：悬空 r:id / 内部跳转缺 r:id / action 非法 /
    跳转目标非 slide part 均 FAIL；合法跳转不报。"""
    chk = _load_checker()
    prs = dl.new_deck()
    dl.cover(prs, "标题", "副题", "")
    s_a = dl.bullets(prs, "目标页结论完整，跳转可达", [("要点", "正文")], 3, 3)
    toc = dl.toc(prs, [("第一章", "说明")], 2, 3, targets=[s_a])
    fails = []
    assert chk.check_links(toc, 2, fails) == (1, 1, 0) and fails == []
    el = _hlinks(toc)[0]
    good_rid = el.get(qn("r:id"))

    el.set(qn("r:id"), "rId999")
    fails = []
    chk.check_links(toc, 2, fails)
    assert any("悬空" in f for f in fails)

    del el.attrib[qn("r:id")]
    fails = []
    chk.check_links(toc, 2, fails)
    assert any("缺 r:id" in f for f in fails)

    el.set(qn("r:id"), good_rid)
    el.set("action", "jump-to-slide")
    fails = []
    chk.check_links(toc, 2, fails)
    assert any("action" in f and "非法" in f for f in fails)

    el.set("action", "ppaction://hlinksldjump")
    layout_rid = next(r.rId for r in toc.part.rels.values()
                      if r.reltype.endswith("slideLayout"))
    el.set(qn("r:id"), layout_rid)
    fails = []
    chk.check_links(toc, 2, fails)
    assert any("不是 slide part" in f for f in fails)


def test_theme_hlink_colors_in_palette():
    """new_deck 把主题 hlink/folHlink 收进色板（primary/secondary），
    不再是 Office 默认蓝 0000FF/紫 800080（渲染器拿它覆盖链接色）。"""
    import re
    for theme, expect in (("default", ["1B2A4A", "2E7D6B"]),
                          ("dark", ["8FB4DE", "4CC2A8"])):
        prs = dl.new_deck(theme)
        blob = next(p.blob.decode() for p in prs.part.package.iter_parts()
                    if p.content_type.endswith("theme+xml"))
        assert re.findall(
            r"<a:(?:hlink|folHlink)><a:srgbClr val=\"(\w+)\"", blob) == expect


# ---------- check_pptx group 子形状全覆盖（v1.26.0） ----------

def _scale_group(grp, fx, fy):
    """XML 层改 grpSpPr/xfrm 的 ext（chExt 不动），造缩放 group。"""
    xfrm = grp._element.find(qn("p:grpSpPr")).find(qn("a:xfrm"))
    ext = xfrm.find(qn("a:ext"))
    ext.set("cx", str(int(int(ext.get("cx")) * fx)))
    ext.set("cy", str(int(int(ext.get("cy")) * fy)))


def test_group_child_geometry_transform():
    """坐标探针口径：子形状 left/width 是子坐标系值，画布几何须按
    off/ext/chOff/chExt 换算。2×/0.5× 缩放下 pic 子坐标 1,1,2×2in，
    画布包围盒应为 (1,1)-(5,2)in、显示 4×1in；嵌套 group 逐层复合。"""
    from pptx.util import Inches as _In, Pt as _Pt
    chk = _load_checker()
    prs = dl.new_deck()
    s = dl.blank(prs)
    pic = s.shapes.add_picture(_make_img_inmem(), _In(1), _In(1),
                               _In(2), _In(2))
    tb = s.shapes.add_textbox(_In(4), _In(1), _In(3), _In(1))
    run = tb.text_frame.paragraphs[0].add_run()
    run.text = "probe"
    run.font.size = _Pt(18)
    grp = s.shapes.add_group_shape([pic, tb])
    _scale_group(grp, 2, 0.5)
    # python-pptx 读回的子坐标不变（这正是旧盲区的根源）
    assert pic.width == _In(2) and tb.left == _In(4)
    geom = {sh.shape_id: (bbox, dw, dh)
            for sh, bbox, dw, dh in chk._iter_shapes_transformed(s.shapes)}
    bbox, dw, dh = geom[pic.shape_id]
    assert bbox == pytest.approx(
        (_In(1), _In(1), _In(5), _In(2)), abs=2)
    assert (dw, dh) == pytest.approx((_In(4), _In(1)), abs=2)
    bbox, dw, dh = geom[tb.shape_id]
    assert bbox == pytest.approx(
        (_In(7), _In(1), _In(13), _In(1.5)), abs=2)
    # 嵌套：外层再套一层并 0.5× 缩放，pic 显示宽回到 2in
    outer = s.shapes.add_group_shape([grp])
    _scale_group(outer, 0.5, 1)
    geom = {sh.shape_id: (bbox, dw, dh)
            for sh, bbox, dw, dh in chk._iter_shapes_transformed(s.shapes)}
    assert geom[pic.shape_id][1] == pytest.approx(_In(2), abs=2)


def _make_img_inmem():
    import io
    from PIL import Image
    buf = io.BytesIO()
    Image.new("RGB", (100, 100), (200, 30, 30)).save(buf, "PNG")
    buf.seek(0)
    return buf


def test_checker_group_children_end_to_end(tmp_path):
    """合成反例各一：group 内低清图（DPI WARN）、<12pt 字（FAIL）、
    色板外色（WARN）、越界子形状（FAIL）、表格内小字（FAIL），
    均报页码+形状 id；缩放 group 内图片按换算显示尺寸判
    （100×100 显示 4×1in → DPI 25 + 拉伸 300%，子坐标口径会报
    DPI 50 且漏拉伸）。"""
    from pptx.util import Inches as _In, Pt as _Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    prs = dl.new_deck()
    # p1：未缩放 group 四反例
    s1 = dl.blank(prs)
    pic = s1.shapes.add_picture(_make_img(tmp_path, "g-low.png", 200, 150),
                                _In(0.67), _In(0.5), _In(4), _In(3))
    tb = s1.shapes.add_textbox(_In(5), _In(0.5), _In(3), _In(1))
    run = tb.text_frame.paragraphs[0].add_run()
    run.text = "group内小字"
    run.font.size = _Pt(8)
    dl.set_font(run, size=8)
    rect = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE,
                               _In(5), _In(2), _In(2), _In(1))
    rect.fill.solid()
    rect.fill.fore_color.rgb = RGBColor(0xFF, 0x00, 0xFF)
    rect.line.fill.background()
    oob = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE,
                              _In(12.5), _In(4), _In(2), _In(1))
    oob.fill.solid()
    oob.fill.fore_color.rgb = RGBColor(0x1B, 0x2A, 0x4A)
    oob.line.fill.background()
    s1.shapes.add_group_shape([pic, tb, rect, oob])
    dl.add_notes(s1, "group 反例页。\n时长提示：验证页。")
    # p2：缩放 group（探针 deck 同构）+ group 内表格小字
    s2 = dl.blank(prs)
    pic2 = s2.shapes.add_picture(_make_img(tmp_path, "g-probe.png", 100, 100),
                                 _In(1), _In(1), _In(2), _In(2))
    tb2 = s2.shapes.add_textbox(_In(4), _In(1), _In(3), _In(1))
    run2 = tb2.text_frame.paragraphs[0].add_run()
    run2.text = "缩放组"
    dl.set_font(run2, size=18)
    grp2 = s2.shapes.add_group_shape([pic2, tb2])
    _scale_group(grp2, 2, 0.5)
    tbl_shape = s2.shapes.add_table(1, 1, _In(1), _In(4),
                                    _In(3), _In(0.6)).table
    cell_run = tbl_shape.cell(0, 0).text_frame.paragraphs[0].add_run()
    cell_run.text = "表格小字"
    dl.set_font(cell_run, size=8)
    anchor = s2.shapes.add_shape(MSO_SHAPE.RECTANGLE,
                                 _In(5), _In(4), _In(1), _In(0.6))
    anchor.fill.solid()
    anchor.fill.fore_color.rgb = RGBColor(0x1B, 0x2A, 0x4A)
    anchor.line.fill.background()
    # add_table 返回 GraphicFrame，取它本身进 group
    tbl_frame = [sh for sh in s2.shapes if sh.has_table][0]
    s2.shapes.add_group_shape([tbl_frame, anchor])
    dl.add_notes(s2, "缩放 group 与表格页。\n时长提示：验证页。")
    p = str(tmp_path / "group-check.pptx")
    prs.save(p)
    r = _run_checker(p)
    assert r.returncode == 1, r.stdout          # 字号/越界 FAIL 阻断
    assert f"p1: 图片有效 DPI 50" in r.stdout
    assert f"(id {pic.shape_id})" in r.stdout or \
        f"（id {pic.shape_id}）" in r.stdout
    assert f"p1: 字号 8pt 低于下限 12pt（id {tb.shape_id}）" in r.stdout
    assert f"p1: 调色板外颜色 #FF00FF（填充，id {rect.shape_id}）" in r.stdout
    assert f"p1: 形状越界 ({oob.shape_id})" in r.stdout
    assert "p2: 图片有效 DPI 25" in r.stdout
    assert "显示于 4.00×1.00in" in r.stdout
    assert "p2: 图片疑似非等比拉伸" in r.stdout
    assert "偏差 300.0%" in r.stdout
    assert f"p2: 字号 8pt 低于下限 12pt·表格（id {tbl_frame.shape_id}）" \
        in r.stdout


def test_checker_examples_no_group_regression():
    """两示例 deck（无 group）check 输出零 WARN 不变（基线见 v1.25.1）。"""
    ex_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                          "..", "examples")
    for name in ("server-hardware-intro.pptx", "ai-tools-selection.pptx"):
        r = _run_checker(os.path.join(ex_dir, name))
        assert r.returncode == 0, r.stdout
        assert "WARN" not in r.stdout and "FAIL" not in r.stdout, \
            (name, r.stdout)
        assert "结果: PASS" in r.stdout


# ---------- 外部超链接（v1.27.0） ----------

def test_add_link_external_https_and_mailto(tmp_path):
    """来源注场景：正文 run 挂 https、footer note 式小字 run 挂 mailto；
    hlinkClick 无 action、r:id 指向 external rel 且 target 一致、u="none"、
    run 显式色不变、子序在 cs 之后；检查器 PASS 且汇总计数正确。"""
    prs = dl.new_deck()
    dl.cover(prs, "外链验证", "副题", "")
    s = dl.bullets(prs, "2 条来源链接可点开核对数据出处",
                   [("要点", "正文")], 2, 2)
    box = dl.add_text(s, dl.MARGIN, 6.55, 11.0, 0.4,
                      [[("来源：", dict(size=12, color="gray")),
                        ("官方文档", dict(size=12, color="gray")),
                        (" · 联系：", dict(size=12, color="gray")),
                        ("作者邮箱", dict(size=12, color="gray"))]])
    runs = box.text_frame.paragraphs[0].runs
    dl.add_link(runs[1], "https://example.com/docs/report?y=2026&v=1")
    dl.add_link(runs[3], "mailto:robin@example.com")
    links = _hlinks(s)
    assert len(links) == 2
    targets = []
    for el in links:
        assert el.get("action") is None
        rel = s.part.rels[el.get(qn("r:id"))]
        assert rel.is_external
        assert rel.reltype.endswith("/hyperlink")
        targets.append(rel.target_ref)
        r_pr = el.getparent()
        assert r_pr.get("u") == "none"
        tags = [c.tag.split("}")[-1] for c in r_pr]
        assert tags.index("hlinkClick") > tags.index("cs")
        clr = r_pr.find(qn("a:solidFill")).find(qn("a:srgbClr"))
        assert clr.get("val") == "6B7280"  # gray 原色，未被链接蓝覆盖
    assert targets == ["https://example.com/docs/report?y=2026&v=1",
                       "mailto:robin@example.com"]
    for sl in prs.slides:
        dl.add_notes(sl, "验证页。\n时长提示：无。")
    p = str(tmp_path / "ext-links.pptx")
    prs.save(p)
    r = _run_checker(p)
    assert r.returncode == 0, r.stdout
    assert "链接: 2 个 hlinkClick（内部跳转 0 个，外部链接 2 个" in r.stdout
    assert "WARN" not in r.stdout


def test_add_link_guards_raise_without_writing():
    """非法 scheme/空串/无主机名/含空白报错，且 run XML 与 rels 不动。"""
    from lxml import etree
    prs = dl.new_deck()
    s = dl.cover(prs, "标题", "副题", "")
    box = dl.add_text(s, 1, 5, 8, 0.5, [("链接文字", dict(size=14))])
    run = box.text_frame.paragraphs[0].runs[0]
    before = etree.tostring(run._r)
    rels_before = set(s.part.rels)
    for bad in ("", "   ", "javascript:alert(1)", "file:///etc/passwd",
                "data:text/html;base64,SGVsbG8=", "/local/path.pdf",
                "example.com/no-scheme", "https://", "https:///path-only",
                "mailto:", "https://exa mple.com", "ftp://example.com/f",
                None, 42):
        with pytest.raises(ValueError):
            dl.add_link(run, bad)
    assert etree.tostring(run._r) == before
    assert set(s.part.rels) == rels_before
    # 合法形态：大写 scheme、http、带端口与锚点
    dl.add_link(run, "HTTPS://example.com:8443/a#b")
    assert _hlinks(s)[0].get("action") is None


def test_add_link_replaces_existing_link():
    """已有内部跳转的 run 再挂外链：只剩一条 hlinkClick、无 action 残留。"""
    prs = dl.new_deck()
    dl.cover(prs, "标题", "副题", "")
    s_a = dl.bullets(prs, "目标页结论完整，跳转可达", [("要点", "正文")], 3, 3)
    toc = dl.toc(prs, [("第一章", "说明")], 2, 3, targets=[s_a])
    run = next(r for sh in toc.shapes if sh.has_text_frame
               for para in sh.text_frame.paragraphs for r in para.runs
               if r.text == "第一章")
    dl.add_link(run, "https://example.com/chapter-1")
    links = _hlinks(toc)
    assert len(links) == 1
    assert links[0].get("action") is None
    rel = toc.part.rels[links[0].get(qn("r:id"))]
    assert rel.is_external and rel.target_ref == "https://example.com/chapter-1"


def test_checker_external_link_counterexamples():
    """检查器外链反例：external rel target 非 http/https/mailto FAIL；
    无 r:id 无 action 死链接 FAIL；合法外链不报、计数正确。"""
    chk = _load_checker()
    prs = dl.new_deck()
    s = dl.cover(prs, "标题", "副题", "")
    box = dl.add_text(s, 1, 5, 8, 0.5, [("链接文字", dict(size=14))])
    run = box.text_frame.paragraphs[0].runs[0]
    dl.add_link(run, "https://example.com/ok")
    fails = []
    assert chk.check_links(s, 1, fails) == (1, 0, 1) and fails == []

    # 绕过生成面守卫，XML/rel 层塞 javascript: 外链（外来 deck 场景）
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT
    el = _hlinks(s)[0]
    bad_rid = s.part.relate_to("javascript:alert(1)", RT.HYPERLINK,
                               is_external=True)
    el.set(qn("r:id"), bad_rid)
    fails = []
    chk.check_links(s, 1, fails)
    assert any("外部链接" in f and "非法" in f for f in fails)

    file_rid = s.part.relate_to("file:///etc/passwd", RT.HYPERLINK,
                                is_external=True)
    el.set(qn("r:id"), file_rid)
    fails = []
    chk.check_links(s, 1, fails)
    assert any("外部链接" in f and "非法" in f for f in fails)

    del el.attrib[qn("r:id")]
    fails = []
    chk.check_links(s, 1, fails)
    assert any("死链接" in f for f in fails)


# ---------- 文本对比度（v1.29.0） ----------

def test_contrast_ratio_known_values():
    """WCAG 已知值：黑白 21:1、同色 1:1、对称性；阈值分档
    （大字 ≥18pt 或 14pt 粗体走 3:1，其余 4.5:1，未显式宁漏报）。"""
    chk = _load_checker()
    assert chk.contrast_ratio("000000", "FFFFFF") == pytest.approx(21.0)
    assert chk.contrast_ratio("E8833A", "E8833A") == pytest.approx(1.0)
    assert chk.contrast_ratio("6B7280", "FAFAF7") == \
        pytest.approx(chk.contrast_ratio("FAFAF7", "6B7280"))
    # default 主题 gray 小字压 bg 是全色板最贴线的一组：4.62 过 4.5 线
    assert chk.contrast_ratio("6B7280", "FAFAF7") == pytest.approx(4.62, abs=0.01)
    assert chk._contrast_threshold(28, True) == 3.0
    assert chk._contrast_threshold(18, False) == 3.0
    assert chk._contrast_threshold(14, True) == 3.0
    assert chk._contrast_threshold(14, False) == 4.5
    assert chk._contrast_threshold(16, None) == 3.0   # 粗体未显式，宁漏报
    assert chk._contrast_threshold(None, None) == 3.0  # 字号未显式，宁漏报


# 组件实际用到的字色×底色组合（从 deck_lib 调用点枚举，字号取该组合
# 最小档）：(字色键, 底色键, 最小字号, 该档是否粗体)
_CONTRAST_COMBOS = [
    ("ink", "bg", 12, False), ("ink", "card", 16, False),
    ("gray", "bg", 12, False), ("gray", "card", 16, False),
    ("primary", "bg", 20, True), ("primary", "card", 22, True),
    ("secondary", "bg", 14, True),
    ("accent_text", "bg", 18, True), ("accent_text", "card", 40, True),
    ("accent", "deep", 72, True),
    ("on_deep", "deep", 16, True), ("on_deep_dim", "deep", 12, False),
    ("bg", "secondary", 22, True), ("bg", "accent_text", 22, True),
]


@pytest.mark.parametrize("theme", ["default", "inkblue-windows", "dark"])
def test_theme_contrast_combos_pass(theme):
    """三主题全部组件组合过 WCAG 线（design-spec 对比度表同源）。
    浅色主题 accent 本色压浅底只有 2.5–2.8:1——这正是 accent_text
    拆角色的原因，本用例只认 accent_text 组合。"""
    chk = _load_checker()
    pal = dl.THEMES[theme]["palette"]
    assert "accent_text" in pal
    for fg, bg, size, bold in _CONTRAST_COMBOS:
        ratio = chk.contrast_ratio(str(pal[fg]), str(pal[bg]))
        thr = chk._contrast_threshold(size, bold)
        assert ratio >= thr, (theme, fg, bg, ratio, thr)


def test_custom_theme_without_accent_text_falls_back():
    """v1.29.0 前的 11 键自定义 palette 仍可用：accent_text 回退 accent，
    且不改调用方传入的 dict。"""
    base = dl.THEMES["default"]
    palette = {k: v for k, v in base["palette"].items()
               if k != "accent_text"}
    dl.new_deck(theme={"name": "custom-legacy", "palette": palette,
                       "font_zh": base["font_zh"],
                       "font_en": base["font_en"]})
    assert dl.PALETTE["accent_text"] == dl.PALETTE["accent"]
    assert "accent_text" not in palette


def test_checker_contrast_counterexample_and_skips(tmp_path):
    """端到端反例：浅灰小字压页背景、旧 accent 橙大字压浅底、
    白底浅灰字（形状自身填充）三处命中 WARN 且报实测比值；
    白字压深色垫底矩形（完整包含）不误报，压图/压半透明条/
    部分重叠三处跳过不猜。只 WARN 不 FAIL。"""
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    prs = dl.new_deck()
    s = dl.blank(prs)
    dl.bg_fill(s)
    dl.add_text(s, 0.67, 0.6, 6, 0.5,
                [("浅灰小字压浅底",
                  dict(size=14, color=RGBColor(0xC0, 0xC0, 0xC0)))])
    dl.add_text(s, 0.67, 1.3, 6, 0.6,
                [("旧橙大字", dict(size=28, bold=True, color="accent"))])
    dl.add_text(s, 0.67, 2.1, 6, 0.6,
                [("新橙大字", dict(size=28, bold=True, color="accent_text"))])
    dl.rect(s, 0.67, 3.0, 4, 0.8, fill="deep")
    dl.add_text(s, 0.9, 3.15, 3, 0.5,
                [("白字压深栏", dict(size=16, color="on_deep"))])
    img = _make_img(tmp_path, "c.png", 800, 400)
    dl.add_image_cover(s, img, 6, 3.0, 4, 1.2)
    dl.add_text(s, 6.2, 3.2, 3, 0.5,
                [("白字压图", dict(size=14, color=RGBColor(0xFF, 0xFF, 0xFF)))])
    bar = dl.rect(s, 0.67, 4.6, 4, 0.8, fill="deep")
    dl._set_fill_alpha(bar, 50)
    dl.add_text(s, 0.9, 4.75, 3, 0.5,
                [("白字压半透明", dict(size=14, color="on_deep"))])
    sp = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(6), Inches(4.6),
                            Inches(4), Inches(0.8))
    sp.fill.solid()
    sp.fill.fore_color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    sp.line.fill.background()
    run = sp.text_frame.paragraphs[0].add_run()
    run.text = "白底浅灰字"
    dl.set_font(run, size=14, color=RGBColor(0xC0, 0xC0, 0xC0))
    dl.rect(s, 0.67, 5.9, 2, 0.8, fill="deep")
    dl.add_text(s, 0.67, 6.05, 6, 0.5,
                [("跨界部分重叠",
                  dict(size=14, color=RGBColor(0xC0, 0xC0, 0xC0)))])
    dl.add_notes(s, "对比度反例页。\n时长提示：验证页。")
    chk = _load_checker()
    warns = []
    chk.check_contrast(s, 1, warns, set())
    assert len(warns) == 3, warns
    assert any("1.74:1 < 4.5:1" in w and "#C0C0C0 on #FAFAF7" in w
               for w in warns)
    assert any("2.59:1 < 3:1" in w and "#E8833A on #FAFAF7" in w
               for w in warns)
    assert any("1.82:1 < 4.5:1" in w and "#C0C0C0 on #FFFFFF" in w
               for w in warns)
    p = str(tmp_path / "contrast.pptx")
    prs.save(p)
    r = _run_checker(p)
    assert r.returncode == 0, r.stdout       # 只 WARN 不 FAIL
    assert r.stdout.count("文本对比度") == 3


@pytest.mark.parametrize("theme", ["default", "inkblue-windows", "dark"])
def test_components_zero_contrast_warn(theme):
    """三主题组件 deck（目录/三卡/对比/大数字/时间线/引言深浅/
    章节/表格）对比度零 WARN——accent_text 切换后组件面干净。"""
    chk = _load_checker()
    prs = dl.new_deck(theme=theme)
    dl.toc(prs, [("条目一", "说明一"), ("条目二", "说明二")], 1, 9)
    dl.cards3(prs, "三卡页标题是结论",
              [("卡一", "大", "说明"), ("卡二", "字", "说明"),
               ("卡三", "位", "说明")], 2, 9)
    dl.vs_page(prs, "对比页标题是结论", ("左栏", ["要点"]),
               ("右栏", ["要点"]), 3, 9)
    dl.big_number(prs, "大数字页标题", "8.76", "小时", "说明", 4, 9)
    dl.timeline_page(prs, "时间线标题是结论",
                     [("2024", "事件一", "说明"), ("2025", "事件二", "说明")],
                     5, 9)
    dl.quote_page(prs, "一句引言", "—— 出处", 6, 9)
    dl.quote_page(prs, "浅底引言", "—— 出处", 7, 9, dark=False)
    dl.section_divider(prs, 1, "章节标题", "副题", 8, 9, sections=3)
    dl.table_page(prs, "表格页标题是结论", ["列一", "列二"],
                  [["甲", "乙"], ["丙", "丁"]], 9, 9)
    warns, seen = [], set()
    for i, slide in enumerate(prs.slides, 1):
        chk.check_contrast(slide, i, warns, seen)
    assert warns == [], (theme, warns)


# ---------- 文本框重叠 WARN（v1.32.0） ----------

def test_overlap_ratio_known_values():
    """交叠占比口径：同框 1、错开半框 0.5、相切/相邻 0、
    小框整框落进大框 1（按较小框算，不是按大框）。"""
    chk = _load_checker()
    a = (0, 0, 100, 100)
    assert chk.overlap_ratio(a, a) == 1.0
    assert chk.overlap_ratio(a, (0, 50, 100, 150)) == 0.5
    assert chk.overlap_ratio(a, (0, 100, 100, 200)) == 0.0   # 相切不算压
    assert chk.overlap_ratio(a, (200, 0, 300, 100)) == 0.0
    assert chk.overlap_ratio(a, (10, 10, 30, 30)) == 1.0     # 小标签落进大框
    assert chk.overlap_ratio(a, (0, 0, 0, 100)) == 0.0       # 零面积不猜


def test_checker_text_overlap_counterexample_and_skips(tmp_path):
    """端到端反例：两标题框错开半框高（交叠 50%）命中一条 WARN
    报两 id+占比；相邻不交叠、文字压无字卡面、文字压图三处不命中；
    group 子文本框压顶层标题（走仿射变换几何）命中。只 WARN 不 FAIL。"""
    chk = _load_checker()
    prs = dl.new_deck()
    s = dl.blank(prs)
    dl.bg_fill(s)
    dl.add_text(s, 0.67, 0.5, 8, 0.8,
                [("第一个标题框", dict(size=32, bold=True))])
    dl.add_text(s, 0.67, 0.9, 8, 0.8,
                [("第二个标题框压上来", dict(size=32, bold=True))])
    dl.add_text(s, 0.67, 2.2, 8, 0.5,
                [("相邻不交叠甲", dict(size=20))])
    dl.add_text(s, 0.67, 2.7, 8, 0.5,
                [("相邻不交叠乙", dict(size=20))])
    dl.rect(s, 0.67, 3.6, 5, 1.2, fill="card", line="line")
    dl.add_text(s, 0.97, 3.9, 4, 0.5,
                [("文字压无字卡面", dict(size=20))])
    img = _make_img(tmp_path, "o.png", 800, 400)
    dl.add_image_cover(s, img, 6.5, 3.6, 5, 1.2)
    dl.add_text(s, 6.8, 3.9, 4, 0.5,
                [("文字压图", dict(size=20, color="on_deep"))])
    dl.add_notes(s, "重叠反例页。\n时长提示：验证页。")
    warns = []
    chk.check_text_overlap(s, 1, warns)
    assert len(warns) == 1, warns
    assert "文本框重叠" in warns[0] and "50%" in warns[0]
    assert "第一个标题框" in warns[0] and "第二个标题框" in warns[0]
    # group 子形状：子文本框与顶层标题整框重合，换算后须命中
    s2 = dl.blank(prs)
    dl.bg_fill(s2)
    dl.add_text(s2, 0.67, 0.5, 8, 0.8,
                [("顶层标题", dict(size=32, bold=True))])
    inner = dl.add_text(s2, 0.67, 0.5, 8, 0.8,
                        [("group内标题", dict(size=32, bold=True))])
    anchor = dl.rect(s2, 11.5, 6.5, 0.5, 0.5, fill="secondary")
    s2.shapes.add_group_shape([inner, anchor])
    dl.add_notes(s2, "group 重叠页。\n时长提示：验证页。")
    warns2 = []
    chk.check_text_overlap(s2, 2, warns2)
    assert len(warns2) == 1 and "100%" in warns2[0], warns2
    p = str(tmp_path / "overlap.pptx")
    prs.save(p)
    r = _run_checker(p)
    assert r.returncode == 0, r.stdout       # 只 WARN 不 FAIL
    assert r.stdout.count("文本框重叠") == 2


@pytest.mark.parametrize("theme", ["default", "inkblue-windows", "dark"])
def test_all_layouts_zero_text_overlap_warn(theme, tmp_path):
    """三主题全版式 deck（25 页，含 kicker/图标/四图型/大数字两档/
    VS 圆标压卡/image_full 标题压条压图）文本框重叠零 WARN——
    30% 阈值标定面：合法名义框最大交叠 cover 标题/副题 25%。"""
    chk = _load_checker()
    img = _make_img(tmp_path, "all.png", 1600, 1000)
    prs = dl.new_deck(theme=theme)
    dl.cover(prs, "封面标题是结论", "副题说明文字", "meta 信息")
    dl.cover_hero(prs, "大标题结论句", "副题", "meta")
    dl.toc(prs, [(f"章节{i}标题", "说明文字") for i in range(4)], 3, 25)
    dl.bullets(prs, "要点页标题是结论",
               [("小标题一", "正文说明"), ("小标题二", "正文"),
                ("小标题三", "正文")], 4, 25, kicker="KICKER",
               icons=["check", "warning", "gear"])
    dl.bullets(prs, "带侧栏标题是结论", [("小标题", "正文")] * 3, 5, 25,
               side=lambda s, x, y, w, h: dl.rect(s, x, y, w, h,
                                                  fill="card"))
    dl.cards3(prs, "三卡标题是结论",
              [("卡一", "大", "说明"), ("卡二", "字", "说明"),
               ("卡三", "位", "说明")], 6, 25, kicker="K", icons="check")
    for i, kind in enumerate(["column", "bar", "line", "stacked_bar"]):
        dl.chart_page(prs, "图表标题是结论", ["甲", "乙", "丙"],
                      [("系列一", [1, 2, 3], "secondary"),
                       ("系列二", [2, 1, 2], "accent")], ["注解一"],
                      7 + i, 25, kind=kind)
    dl.big_number(prs, "大数字标题", "8.76", "小时", "说明文字", 11, 25,
                  kicker="K")
    dl.big_number(prs, "大数字标题", "8.76", "小时", "说明文字说明",
                  12, 25, size=150)
    dl.section_divider(prs, 2, "章节标题", "副题", 13, 25, sections=4)
    dl.table_page(prs, "表格标题是结论", ["列一", "列二", "列三"],
                  [["甲", "乙", "丙"]] * 4, 14, 25, kicker="K",
                  source="来源注")
    dl.vs_page(prs, "对比标题是结论",
               ("左栏", ["要点一", "要点二", "要点三", "要点四"]),
               ("右栏", ["要点一", "要点二", "要点三", "要点四"]),
               15, 25, kicker="K")
    dl.image_full(prs, img, "全幅标题", "说明 caption", 16, 25)
    dl.image_side(prs, "右图标题是结论",
                  [("点一", "文"), ("点二", "文"), ("点三", "文")],
                  img, 17, 25, kicker="K")
    dl.image_side(prs, "左图标题是结论", [("点一", "文")] * 3, img,
                  18, 25, side="left", kicker="K")
    dl.gallery4(prs, "四宫格标题是结论",
                [(img, f"图{i}说明") for i in range(4)], 19, 25,
                kicker="K")
    dl.timeline_page(prs, "时间线标题是结论",
                     [(f"202{i}", f"事件{i}", "说明") for i in range(6)],
                     20, 25, kicker="K")
    dl.quote_page(prs, "一句引言文字", "—— 出处", 21, 25)
    dl.quote_page(prs, "浅底引言", "—— 出处", 22, 25, dark=False)
    dl.kpi_band(prs, "指标标题是结论",
                [(f"{i}0", f"标签{i}", "变化 +1") for i in range(5)],
                23, 25, kicker="K", source="来源")
    dl.kpi_band(prs, "指标组合标题是结论", [("10", "标签", "变化")] * 3,
                24, 25, points=[("解读一", "正文"), ("解读二", "正文")])
    dl.closing(prs, "结尾一", "结尾二", "meta")
    warns = []
    for i, slide in enumerate(prs.slides, 1):
        chk.check_text_overlap(slide, i, warns)
    assert warns == [], (theme, warns)
