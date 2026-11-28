# -*- coding: utf-8 -*-
"""animations — F22 页面动画（v1.1，XML 注入，学术克制范围）。

只做两类（design_dev_plan §5.1 F22 红线）：
1. fade_transition(slide)      —— 统一淡入切换（p:transition/p:fade）
2. reveal_sequence(slide, ids) —— 正文元素点击分步呈现（p:timing Appear）

不做：emphasis/motion paths/段落级动画（脆弱且超出学术需要）。
注意：COM 渲染导出的 PNG 不含动画效果（已知盲区），分步效果须放映验证。

结构依据 PoC（out/_f22_poc4.pptx 验证 MainSequence effects count ≥1）：
- timing→tnLst→par→cTn(tmRoot)→childTnLst→seq(mainSeq)→childTnLst→点击序列。
- 每个点击：par→cTn(cond delay=indefinite 无 evt)→…→set(cBhvr 内 tgtEl/spTgt，
  cTn 带 stCondLst)→to/strVal visible；seq 尾成对 prevCondLst/nextCondLst。
"""
from lxml import etree

P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"


def _mk(parent, tag, **attrs):
    e = etree.SubElement(parent, "{%s}%s" % (P_NS, tag))
    for k, v in attrs.items():
        e.set(k, str(v))
    return e


def fade_transition(slide):
    """给 slide 加统一淡入切换。schema 顺序要求 transition 在 clrMapOvr 之后。"""
    sld = slide._element
    # 已有 transition 则跳过
    if sld.find("{%s}transition" % P_NS) is not None:
        return
    trans = etree.SubElement(sld, "{%s}transition" % P_NS)
    etree.SubElement(trans, "{%s}fade" % P_NS)
    clr = sld.find("{%s}clrMapOvr" % P_NS)
    if clr is not None:
        clr.addprevious(trans)


def reveal_sequence(slide, shape_ids):
    """正文元素点击分步呈现（Appear）。shape_ids 按点击顺序；空/单元素不注入。

    幻灯片正文 shape 的 id：保存后 python-pptx shape.shape_id（即 spid）。
    """
    ids = [int(i) for i in shape_ids if i]
    if len(ids) < 2:
        return  # 单元素无分步意义
    sld = slide._element
    if sld.find("{%s}timing" % P_NS) is not None:
        return  # 已有动画不叠加

    _id = [10]
    def nid():
        _id[0] += 1
        return _id[0]

    def click_par(child, spid):
        par = _mk(child, "par")
        c1 = _mk(par, "cTn", id=str(nid()), fill="hold")
        st = _mk(c1, "stCondLst")
        _mk(st, "cond", delay="indefinite")          # 无 evt —— 关键
        ch = _mk(c1, "childTnLst")
        p2 = _mk(ch, "par")
        c2 = _mk(p2, "cTn", id=str(nid()), fill="hold")
        st2 = _mk(c2, "stCondLst")
        _mk(st2, "cond", delay="0")
        ch2 = _mk(c2, "childTnLst")
        p3 = _mk(ch2, "par")
        c3 = _mk(p3, "cTn", id=str(nid()), presetID="1", presetClass="entr",
                 presetSubtype="0", fill="hold", grpId="0",
                 nodeType="clickEffect")
        st3 = _mk(c3, "stCondLst")
        _mk(st3, "cond", delay="0")
        ch3 = _mk(c3, "childTnLst")
        s = _mk(ch3, "set")
        b = _mk(s, "cBhvr")
        ct = _mk(b, "cTn", id=str(nid()), dur="1", fill="hold")
        stb = _mk(ct, "stCondLst")
        _mk(stb, "cond", delay="0")
        t = _mk(b, "tgtEl")
        _mk(t, "spTgt", spid=str(spid))
        an = _mk(b, "attrNameLst")
        a = _mk(an, "attrName")
        a.text = "style.visibility"
        to = _mk(s, "to")
        _mk(to, "strVal", val="visible")

    timing = _mk(sld, "timing")
    tn = _mk(timing, "tnLst")
    root_par = _mk(tn, "par")
    root_ctn = _mk(root_par, "cTn", id="1", dur="indefinite",
                   restart="never", nodeType="tmRoot")
    ch_root = _mk(root_ctn, "childTnLst")
    seq = _mk(ch_root, "seq", concurrent="1", nextAc="seek")
    seq_ctn = _mk(seq, "cTn", id="2", dur="indefinite", nodeType="mainSeq")
    seq_child = _mk(seq_ctn, "childTnLst")
    for spid in ids:
        click_par(seq_child, spid)
    prev = _mk(seq, "prevCondLst")
    pc = _mk(prev, "cond", evt="onPrev", delay="0")
    pt = _mk(pc, "tgtEl"); _mk(pt, "sldTgt")
    nxt = _mk(seq, "nextCondLst")
    nc = _mk(nxt, "cond", evt="onNext", delay="0")
    nt = _mk(nc, "tgtEl"); _mk(nt, "sldTgt")


def apply_reveal(prs, spec):
    """按 outline 配置套分步呈现。

    spec: {page_no(1-based): [spid,...]} —— build_deck 渲染后收集。
    """
    n = 0
    for page_no, spids in (spec or {}).items():
        try:
            slide = prs.slides[int(page_no) - 1]
        except (IndexError, ValueError):
            continue
        reveal_sequence(slide, spids)
        n += 1
    return n


def apply_fade_all(prs):
    """全片统一淡入切换。"""
    n = 0
    for slide in prs.slides:
        fade_transition(slide)
        n += 1
    return n
