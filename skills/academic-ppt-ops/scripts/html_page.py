# -*- coding: utf-8 -*-
"""html_page — F14 Edge headless 特殊视觉页管线。

流程：outline 页字段 html（HTML 片段/完整文档）→ 注入主题 CSS 变量
→ Edge --headless=new --screenshot 截图 PNG → python-pptx 贴图。

适用：复杂示意图（网络拓扑、机理概念图、自定义 SVG）、特殊排版
（杂志式双栏图文）——python-pptx 版式引擎做不出的视觉。

注意：
- 截图为静态图，PPT 里不可编辑文字（与「原生可编辑」原则相悖），
  因此只用于装饰性/示意图页，正文数据仍走 result_chart 原生图表。
- 页型名 html_page；outline 字段：html（必填）、source（溯源行）、notes。
- 依赖：Edge（C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe）
  或 Chrome；无浏览器时降级占位框 + warn。
"""
import os
import re
import subprocess
import tempfile

EDGE_CANDIDATES = [
    r"C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe",
    r"C:/Program Files/Microsoft/Edge/Application/msedge.exe",
    r"C:/Program Files/Google/Chrome/Application/chrome.exe",
]

# 16:9 页面比例的截图尺寸（2x 清晰度）
SHOT_W, SHOT_H = 2560, 1440
# 贴图区域：全正文区
IMG_X, IMG_Y, IMG_W, IMG_H = 0.6, 1.45, 12.13, 5.6


def find_browser():
    for p in EDGE_CANDIDATES:
        if os.path.isfile(p):
            return p
    return None


def _theme_css(theme):
    c = theme["colors"]
    return f"""
:root {{
  --primary: #{c.get('primary', '1F4E79')};
  --accent: #{c.get('accent', '0072B2')};
  --text: #{c.get('text', '1A1A1A')};
  --muted: #{c.get('muted', '595959')};
  --bg: #{c.get('bg', 'FFFFFF')};
  --bg-soft: #{c.get('bg_soft', 'F2F6FA')};
  --warn: #{c.get('warn', 'E69F00')};
}}
body {{
  margin: 0; padding: 0; width: 100vw; height: 100vh;
  background: var(--bg); color: var(--text);
  font-family: 'Microsoft YaHei', '微软雅黑', 'SimHei', sans-serif;
  overflow: hidden;
  box-sizing: border-box;
}}
"""


def build_document(html, theme, title=""):
    """把 outline 的 html 片段包成完整可截图文档（注入主题变量）。"""
    if "<html" in html.lower():
        # 完整文档：在 </head> 或开头注入 CSS
        css = f"<style>{_theme_css(theme)}</style>"
        if "</head>" in html.lower():
            return re.sub(r"</head>", css + "</head>", html, count=1,
                          flags=re.IGNORECASE)
        return css + html
    # 片段：包壳
    return f"""<!DOCTYPE html>
<html><head><meta charset="utf-8">
<title>{title}</title>
<style>{_theme_css(theme)}</style>
</head><body>{html}</body></html>"""


def screenshot_html(doc_html, out_png, browser=None, timeout=60):
    """写临时 HTML → 无头截图。返回 out_png 或抛异常。"""
    browser = browser or find_browser()
    if not browser:
        raise RuntimeError("未找到 Edge/Chrome，无法截图 HTML")
    out_png = os.path.abspath(out_png)
    with tempfile.TemporaryDirectory(prefix="dshppt_") as td:
        hp = os.path.join(td, "page.html")
        with open(hp, "w", encoding="utf-8") as f:
            f.write(doc_html)
        url = "file:///" + hp.replace("\\", "/")
        cmd = [browser, "--headless=new", "--disable-gpu",
               f"--screenshot={out_png}",
               f"--window-size={SHOT_W},{SHOT_H}",
               "--hide-scrollbars", "--default-background-color=FFFFFFFF",
               "--virtual-time-budget=8000", url]
        proc = subprocess.run(cmd, capture_output=True, text=True,
                              timeout=timeout)
        if not os.path.isfile(out_png):
            raise RuntimeError(f"截图失败: {proc.stderr[-500:] or proc.stdout[-500:]}")
    return out_png


def html_page(slide, theme, f, ctx):
    """html_page 页型渲染器（注册进 layouts REGISTRY 需 3 参签名一致）。"""
    import deckkit
    warns = []
    html = f.get("html") or ""
    if not html:
        warns.append("html_page 缺 html 字段")
        deckkit.add_text(slide, theme, 0.6, 2.6, 12.13, 1.0,
                         "【HTML 页待补：outline 缺 html 字段】",
                         size=18, color="muted")
        return warns
    out_png = ctx.get("html_png_dir") or os.path.join(
        tempfile.gettempdir(), "dshppt_html")
    os.makedirs(out_png, exist_ok=True)
    png = os.path.join(out_png, f"html_p{ctx.get('page_no', 0):02d}.png")
    try:
        screenshot_html(build_document(html, theme,
                                       title=f.get("title", "")), png)
        deckkit.add_image(slide, png, IMG_X, IMG_Y, IMG_W, IMG_H)
    except Exception as e:
        warns.append(f"html_page 截图失败降级占位: {e}")
        deckkit.add_text(slide, theme, 0.6, 2.6, 12.13, 1.0,
                         "【HTML 页渲染失败（无浏览器或超时）】",
                         size=18, color="warn")
    src = f.get("source")
    if src:
        deckkit.add_text(slide, theme, 0.6, 7.02, 8.0, 0.3, str(src),
                         size=12, color="muted")
    return warns
