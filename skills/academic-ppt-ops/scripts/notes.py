# -*- coding: utf-8 -*-
"""notes — 演讲者备注引擎（F5）。

规范：180-260 字/页（中文口径）；全 deck 总字数 / 240 字每分钟 ≤ 声称时长 × 90%。
备注不足时按页型给出骨架提示语（标「待补」语义，由作者充实——QA 内容层会抓
「待补」占位词，因此提示语只进 warnings 不进备注正文）。
"""
import re

MIN_CHARS, MAX_CHARS = 180, 260
CHARS_PER_MIN = 240          # 中文汇报语速
TARGET_RATIO = 0.9

# 各页型备注骨架提示（指引作者写什么；不作为备注正文输出）
SKELETON_HINTS = {
    "cover": "开场问候；一句话点明本次汇报主题与目标时长",
    "overview": "三句话：上周结论回顾→本周做了什么→得到什么结果（各一句）",
    "background": "为什么这个问题重要；现有做法卡在哪；引出本文切入点",
    "literature": "代表性工作一页一句：谁做了什么→局限在哪→我如何区别",
    "framework": "整体逻辑一句话；按步骤顺序讲清每步输入输出",
    "method": "公式/模型的物理含义；关键假设；为什么这样建模",
    "setup": "参数与工况选择依据；与文献/规范的对应关系",
    "result_chart": "先读图（坐标轴与趋势）→再给结论（标题断言句的证据）→最后一句局限",
    "result_image": "画面里看什么（云图/照片关键区域）→定量结论→反常现象解释",
    "result_media": "动画展示什么过程→关键时间节点→与静态图对照的结论",
    "discussion": "结果与预期/文献对比；解释差异；对主线的支撑或修正",
    "conclusion": "逐条对应研究问题复述结论；不引入新信息",
    "limitation": "主动交出弱点；每条局限配一句应对思路",
    "blockers": "卡点现象→已尝试→备选方案→需要导师判断的具体问题",
    "plan": "下周计划逐条+需要准备的资源；与 blockers 呼应",
    "toc": "汇报结构预告，一句带过",
    "section": "章节过渡：上一节结论一句→本节要讲什么",
    "thanks": "致谢一句；答辩场景准备好进入问答",
    "backup": "备用页讲法：评委问到 X 时翻到这里，先答结论再给依据",
    "quote": "引文出处与背景；它对论证的作用",
    "statement": "停顿让评委读句；然后一句话展开",
    "table_page": "表格读法：先说列含义→再指关键行→给结论",
    "image_page": "图来源与含义；标注区域的解释",
    "two_col": "左右两栏的逻辑关系（对照/因果/并列）",
    "bullets": "逐条展开；每条一句证据",
    "cycle": "循环闭环的含义；回到起点的意义",
    "hierarchy": "层次分解逻辑；上下层关系",
    "relationship": "节点间关系（支持/制约/反馈）",
    "matrix": "两维划分依据；各象限含义与典型例子",
    "pyramid": "层次抽象关系；自下而上或自上而下的读法",
}


def _count_cn(text):
    """中文字数口径：CJK 计 1，连续英文/数字串计 1 词≈2 字。"""
    t = str(text or "")
    cjk = len(re.findall(r"[\u4e00-\u9fff\u3000-\u303f\uff00-\uffef]", t))
    words = len(re.findall(r"[A-Za-z0-9]+(?:[.\-/][A-Za-z0-9]+)*", t))
    return cjk + words * 2


def ensure_notes(page, page_type):
    """返回该页备注文本；缺省时返回骨架提示性备注（明确标注待补）。"""
    notes = str(page.get("notes") or "").strip()
    if notes:
        return notes
    hint = SKELETON_HINTS.get(page_type, "本页讲法要点")
    return f"【备注待补·建议要点】{hint}。"


def audit_notes(pages_notes, claimed_minutes=None):
    """备注体检。

    pages_notes: [(page_no, page_type, notes_text)]
    claimed_minutes: outline front matter 里声明的汇报时长（分钟），可空。
    返回 {'per_page': [...], 'total_chars', 'est_minutes', 'issues': [...]}
    """
    per_page, issues = [], []
    total = 0
    for no, ptype, text in pages_notes:
        n = _count_cn(text)
        total += n
        verdict = "ok"
        if n < MIN_CHARS:
            verdict = "short"
        elif n > MAX_CHARS:
            verdict = "long"
        per_page.append({"page": no, "type": ptype, "chars": n, "verdict": verdict})
        if verdict != "ok":
            issues.append(f"第 {no} 页备注 {n} 字（目标 {MIN_CHARS}-{MAX_CHARS}）")
    est_minutes = total / CHARS_PER_MIN
    if claimed_minutes:
        budget = float(claimed_minutes) * TARGET_RATIO
        if est_minutes > budget:
            issues.append(
                f"总备注 {total} 字 ≈ {est_minutes:.1f} 分钟，超过声称时长 "
                f"{claimed_minutes} 分钟 × 90%（={budget:.1f}）——建议精简或加页")
    return {"per_page": per_page, "total_chars": total,
            "est_minutes": round(est_minutes, 1), "issues": issues}
