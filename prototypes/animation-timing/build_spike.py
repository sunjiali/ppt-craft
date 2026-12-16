#!/usr/bin/env python3
"""动画 timing XML 可行性 spike（v1.19.0，BACKLOG 调研条目）。

一页、一个文本框、一个 fade 进入动画（点击触发，700ms），其余内容静态。
python-pptx 没有动画 API：p:timing 时间轴整棵手写 lxml 挂到 slide XML。
结构按 ECMA-376 CT_SlideTiming / CT_TLTimeNode* 与 PowerPoint 生成文件的
惯例拼：tmRoot → mainSeq → 点击 par → preset par（presetID=10 fade /
presetClass=entr）→ set（style.visibility=visible）+ animEffect（filter=fade）。

本文件是调研证据，不进 deck_lib 主线：结论与最小实现路径见
references/pitfalls.md §14。跑法（仓库根目录）：
    .venv/bin/python prototypes/animation-timing/build_spike.py
    .venv/bin/python scripts/check_pptx.py prototypes/animation-timing/fade-spike.pptx
"""
import os
import sys

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                "..", "..", "scripts"))

from lxml import etree
from pptx.oxml.ns import qn

import deck_lib as dl

FADE_PRESET_ID = 10       # PowerPoint preset 表：10 = Fade（entrance）
FADE_DURATION_MS = 700


def _el(tag, parent=None, **attrs):
    el = etree.SubElement(parent, qn(tag)) if parent is not None \
        else etree.Element(qn(tag))
    for k, v in attrs.items():
        el.set(k, str(v))
    return el


def _cond(parent, delay, evt=None):
    c = _el("p:cond", parent, delay=delay)
    if evt:
        c.set("evt", evt)
    return c


def add_fade_entrance(slide, shape, duration_ms=FADE_DURATION_MS):
    """给 shape 挂点击触发的 fade 进入动画（spike 版，只支持单形状单效果）。

    cTn id 在本页内从 1 起顺序分配、不得重复（PowerPoint 按 id 认节点，
    重复 id 是判损坏/丢动画的常见原因）。p:timing 必须落在 CT_Slide
    子元素序 cSld → clrMapOvr → transition → timing → extLst 的 timing 位。
    """
    spid = shape.shape_id
    timing = _el("p:timing")
    tn_lst = _el("p:tnLst", timing)

    # tmRoot：整棵时间轴的根
    root_par = _el("p:par", tn_lst)
    root = _el("p:cTn", root_par, id=1, dur="indefinite",
               restart="never", nodeType="tmRoot")
    root_children = _el("p:childTnLst", root)

    # mainSeq：点击推进的主序列
    seq = _el("p:seq", root_children, concurrent=1, nextAc="seek")
    seq_ctn = _el("p:cTn", seq, id=2, dur="indefinite", nodeType="mainSeq")
    seq_children = _el("p:childTnLst", seq_ctn)
    prev = _el("p:prevCondLst", seq)
    _el("p:tgtEl", _cond(prev, "indefinite", evt="onPrev"))
    _el("p:sldTgt", prev.find(qn("p:cond")).find(qn("p:tgtEl")))
    nxt = _el("p:nextCondLst", seq)
    _el("p:tgtEl", _cond(nxt, "indefinite", evt="onNext"))
    _el("p:sldTgt", nxt.find(qn("p:cond")).find(qn("p:tgtEl")))

    # 一次点击 = 一个 par：onClick 条件 + 效果 par
    click_par = _el("p:par", seq_children)
    click_ctn = _el("p:cTn", click_par, id=3, fill="hold")
    _cond(_el("p:stCondLst", click_ctn), "indefinite", evt="onClick")
    click_children = _el("p:childTnLst", click_ctn)

    hold_par = _el("p:par", click_children)
    hold_ctn = _el("p:cTn", hold_par, id=4, fill="hold")
    _cond(_el("p:stCondLst", hold_ctn), 0)
    hold_children = _el("p:childTnLst", hold_ctn)

    # preset 节点：PowerPoint 靠 presetID/presetClass 在动画窗格里认效果
    preset_par = _el("p:par", hold_children)
    preset = _el("p:cTn", preset_par, id=5, presetID=FADE_PRESET_ID,
                 presetClass="entr", presetSubtype=0, fill="hold",
                 grpId=0, nodeType="clickEffect")
    _cond(_el("p:stCondLst", preset), 0)
    preset_children = _el("p:childTnLst", preset)

    # set：动画开始先把形状设为可见（进入动画的惯例前置步）
    set_el = _el("p:set", preset_children)
    set_bhvr = _el("p:cBhvr", set_el)
    set_ctn = _el("p:cTn", set_bhvr, id=6, dur=1, fill="hold")
    _cond(_el("p:stCondLst", set_ctn), 0)
    set_tgt = _el("p:tgtEl", set_bhvr)
    _el("p:spTgt", set_tgt, spid=spid)
    attr_lst = _el("p:attrNameLst", set_bhvr)
    attr = _el("p:attrName", attr_lst)
    attr.text = "style.visibility"
    to = _el("p:to", set_el)
    _el("p:strVal", to, val="visible")

    # animEffect：真正的淡入（transition=in + filter=fade）
    eff = _el("p:animEffect", preset_children, transition="in", filter="fade")
    eff_bhvr = _el("p:cBhvr", eff)
    _el("p:cTn", eff_bhvr, id=7, dur=duration_ms)
    eff_tgt = _el("p:tgtEl", eff_bhvr)
    _el("p:spTgt", eff_tgt, spid=spid)

    # 挂到 slide：timing 在 transition 之后、extLst 之前；无则追加到末尾
    sld = slide._element
    ext = sld.find(qn("p:extLst"))
    if ext is not None:
        ext.addprevious(timing)
    else:
        sld.append(timing)
    return timing


def build(out_path):
    prs = dl.new_deck()
    slide = dl.bullets(
        prs, "淡入动画只动一个文本框，其余内容保持静态",
        [("静态区", "标题与要点不带动画，放映开始即可见"),
         ("动画区", "下方强调框点击后 700ms 淡入（presetID=10）"),
         ("验证面", "结构校验 + LibreOffice 转换，PowerPoint 放映未验")],
        page_no=1, total=1, kicker="ANIMATION TIMING SPIKE")
    box = dl.add_text(
        slide, 0.67, 5.55, 8.6, 0.62,
        [("▶ 点击后淡入的文本框（fade · 700ms）",
          dict(size=20, bold=True, color="accent"))])
    add_fade_entrance(slide, box)
    dl.add_notes(slide, "spike 页：放映时点击一次，下方强调框应淡入。\n"
                        "时长提示：本页只验证动画结构，讲 30 秒即可。\n"
                        "出处：结构按 ECMA-376 CT_SlideTiming 手写，见 pitfalls §14。")
    prs.save(out_path)
    return out_path


if __name__ == "__main__":
    here = os.path.dirname(os.path.abspath(__file__))
    out = build(os.path.join(here, "fade-spike.pptx"))
    print("wrote", out)
