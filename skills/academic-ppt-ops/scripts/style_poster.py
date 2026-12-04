# -*- coding: utf-8 -*-
"""style_poster — F15 图片式整页生成（样张先行，非答辩场景）。

场景：会议报告的封面/章节隔页/宣传页想要「图片式」视觉时，用 DSH 生图工具
（workbuddy_draw_image）产出整页背景/插画，再贴入 deck。

红线（P14 + 用户答辩照片要求）：
  - **答辩禁用**：答辩/组会正文页一律原生可编辑元素，AI 生图仅限
    封面背景、章节隔页、宣传页等装饰位。
  - **研究结果图绝不用 AI 生成**：结果图/云图/照片必须来自真实数据或原图
    （image_page/result_image 的 image 字段引用真实文件）。
  - 样张先行：先出 1 张给用户确认风格，同意后再批量（codex-ppt 流程）。

本模块只做两件事：
  1) build_image_prompt(outline, theme)：把主题色板/场景翻译成生图 prompt（可贴给
     workbuddy_draw_image 工具调用）；
  2) attach_generated(slide, png, x,y,w,h, role)：贴图并登记 provenance
     （AI 生成标记写入备注，交付时用户可审计）。

生图调用本身由 agent 在对话里调 workbuddy_draw_image 完成（skill 工作流指令），
本模块不做网络/工具调用——保持 scripts 零外部依赖。
"""
import io

# AI 生图允许的位置角色（白名单）
ALLOWED_ROLES = {"cover_bg", "section_bg", "promo_bg", "decor"}
FORBIDDEN_NOTE = ("答辩/正文数据页禁用 AI 生图；结果图必须引用真实文件"
                  "（image_page/result_image）")


def build_image_prompt(theme, scene, aspect="16:9", extra=""):
    """把主题色 + 场景描述翻成生图 prompt。返回 (prompt, size)。"""
    c = theme["colors"]
    primary = c.get("primary", "1F4E79")
    accent = c.get("accent", "0072B2")
    bg = c.get("bg_soft", "F2F6FA")
    prompt = (f"学术演示文稿{scene}背景图，低饱和深蓝紫主色调（约 #{primary}），"
              f"点缀色 #{accent}，浅色底 #{bg}，极简几何风格，大量留白，"
              f"无文字无水印，干净专业，适合投影。{extra}")
    size = {"16:9": "2560x1440", "9:16": "1440x2560", "1:1": "1024x1024"}[aspect]
    return prompt, size


def attach_generated(slide, prs_shape_adder, png_path, x, y, w, h, role,
                     prompt_used, page_no):
    """贴 AI 生成图 + provenance 备注。prs_shape_adder=deckkit.add_image 的包装。"""
    if role not in ALLOWED_ROLES:
        raise ValueError(f"角色 {role} 不在允许清单 {ALLOWED_ROLES}；{FORBIDDEN_NOTE}")
    prs_shape_adder(png_path, x, y, w, h)
    # provenance 写入备注（可审计）
    try:
        notes = slide.notes_slide.notes_text_frame
        tag = f"【AI 生成图 · role={role} · p{page_no}】prompt: {prompt_used[:200]}"
        notes.text = (notes.text + "\n" + tag) if notes.text else tag
    except Exception:
        pass


def audit_generated(prs):
    """扫描整本 deck，列出所有 AI 生成图登记（qa/交付时审计用）。"""
    found = []
    for i, slide in enumerate(prs.slides, 1):
        if not slide.has_notes_slide:
            continue
        txt = slide.notes_slide.notes_text_frame.text or ""
        if "【AI 生成图" in txt:
            found.append({"page": i, "note": txt.strip()[:200]})
    return found
