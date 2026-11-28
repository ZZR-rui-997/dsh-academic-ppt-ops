# -*- coding: utf-8 -*-
"""media — 模拟动画/视频嵌入（F21，MVP）。

两条路径（design_dev_plan §5 F21）：
1. add_movie：mp4 嵌入 + poster_frame 封面帧（python-pptx 原生，PowerPoint 内
   可直接播放；答辩/组会现场零外部依赖）。
2. 帧序列 → GIF：用户给 PNG 帧序列（ParaView/Tecplot/Fluent 导出），Pillow 合成
   GIF 贴页（不支持视频播放的场合兜底）。

动画文件制作在用户侧完成（CFD 后处理软件导出），本模块只负责「装进 PPT」。
"""
import os

from PIL import Image
from pptx.util import Inches

import deckkit


def add_movie(slide, path, x, y, w=None, h=None, poster=None, name=None):
    """mp4 嵌入。

    poster: 封面帧 PNG 路径（缺省时 python-pptx 会用媒体首帧，兼容性更好时
    建议显式给一张静态图——COM 渲染目检时看到的就是它）。
    """
    if not os.path.isfile(path):
        raise FileNotFoundError(f"视频文件不存在: {path}")
    kwargs = {}
    if poster and os.path.isfile(poster):
        kwargs["poster_frame_image"] = poster
    movie = slide.shapes.add_movie(path, Inches(x), Inches(y),
                                   Inches(w) if w else None,
                                   Inches(h) if h else None,
                                   **kwargs)
    if name:
        movie.name = name
    return movie


def frames_to_gif(frame_paths, out_gif, fps=10, size=(1280, 720), loop=0):
    """PNG 帧序列 → GIF。

    frame_paths 顺序即播放顺序；尺寸不一时统一缩放到 size（不保持比例，帧间
    一致性优先——CFD 云图导出帧通常同尺寸）。fps 默认 10（design_dev_plan 规格）。
    """
    if not frame_paths:
        raise ValueError("帧序列为空")
    missing = [p for p in frame_paths if not os.path.isfile(p)]
    if missing:
        raise FileNotFoundError(f"帧文件缺失 {len(missing)} 张，首张: {missing[0]}")
    frames = []
    for p in frame_paths:
        im = Image.open(p).convert("RGB")
        if im.size != size:
            im = im.resize(size, Image.LANCZOS)
        frames.append(im)
    # GIF 调色板：量化到 256 色（云图渐变色足够；P 模式存盘由 Pillow 处理）
    durations = int(1000 / max(1, fps))
    frames[0].save(out_gif, save_all=True, append_images=frames[1:],
                   duration=durations, loop=loop, optimize=True)
    return out_gif


def add_gif(slide, theme, gif_path, x, y, w=None, h=None, name=None):
    """GIF 贴页（PowerPoint 2010+ 放映时自动播放；编辑视图显示首帧）。"""
    if not os.path.isfile(gif_path):
        raise FileNotFoundError(f"GIF 不存在: {gif_path}")
    return deckkit.add_image(slide, gif_path, x, y, w, h, name=name)


def probe_video(path):
    """返回视频文件基本情况（大小/扩展名）；M1 不做解码探测。"""
    p = os.path.abspath(path)
    if not os.path.isfile(p):
        return None
    return {"path": p, "size_mb": round(os.path.getsize(p) / 1048576, 1),
            "ext": os.path.splitext(p)[1].lower()}
