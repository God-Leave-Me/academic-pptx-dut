# -*- coding: utf-8 -*-
"""高密度学术汇报 PPT 生成器（v3.0 · 大工蓝默认 · 直角高密度）。

用法：
    python premium_deck.py --content content.json --output out/slides.pptx

content.json 顶层：theme / title / meta / slides。
页面类型：cover / toc / chapter / content / end。
顶层 theme 选配色，layout_profile / content.layout 选结构（dense 默认 / mosaic / cards）。
content.blocks 支持：stat_row / num_cards / split / flow / table / figure /
    fig_row / matrix / milestones / stages / refs / bars / line / note / kv_strip。

设计依据：references/excellent-samples.md（含第二批素材特征）。
全部元素为 PowerPoint 原生直角形状、文字框、表格与图表，不用截图、圆角、连接线、阴影、3D。
"""
import argparse
import json
import sys
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.util import Inches, Pt

sys.path.insert(0, str(Path(__file__).resolve().parent))
import premium_theme as T

WARN = []


# ---------------------------------------------------------------- 基础绘制
def _rect(sl, x, y, w, h, fill=None, line=None, radius=False, name=None):
    return T.rect(sl, x, y, w, h, fill, line, radius=radius, name=name)


def _txt(sl, s, x, y, w, h, size, color, bold=False, align='left',
         anchor='middle', spacing=1.12, name=None, italic=False, family='sans'):
    return T.text(sl, s, x, y, w, h, size, color, bold, align, anchor,
                  spacing, name, italic, family)


def _pic(sl, path, x, y, w, h, mode='smart'):
    """贴图适配（v3.5）：
    - 'smart'（默认）：框与图比例接近时用 cover 填满、无留白；差异 >2 倍的超宽横幅 /
      超长截图改用 contain 保完整，避免把长图裁成只剩一条。
    - 'cover'：原生 crop 填满不拉伸；'contain'：等比留白居中（校徽等专用）。
    photo_grid 另按「格子宽 = 行高 × 原图比例」排布，cover 时裁剪量为 0。
    """
    p = Path(path) if path else None
    if not p or not p.is_file():
        WARN.append(f'缺图：{path or "（未指定）"}')
        _rect(sl, x, y, w, h, '#EEF2F6', '#C9D4E0', name='空图位')
        _txt(sl, '图位（待替换）', x, y, w, h, 13, '#667085', False, 'center')
        return None
    with Image.open(p) as im:
        iw, ih = im.size
    ratio = iw / ih
    if mode == 'smart':
        target = w / max(h, 0.01)
        dev = max(ratio / max(target, 0.01), target / max(ratio, 0.01))
        # v3.6：cover 需要裁掉超过 35% 时改 contain 保完整，避免把主体裁没
        cut = (1 - target / ratio) if ratio > target else (1 - ratio / target)
        mode = 'contain' if (dev > 2.0 or cut > 0.35) else 'cover'
    if mode == 'cover':
        target = w / h
        cl = cr = ct = cb = 0.0
        if ratio > target:
            extra = (1 - target / ratio) / 2
            cl = cr = extra
        else:
            extra = (1 - ratio / target) / 2
            ct = cb = extra
        pic = sl.shapes.add_picture(str(p), Inches(x), Inches(y), Inches(w), Inches(h))
        pic.crop_left, pic.crop_right, pic.crop_top, pic.crop_bottom = cl, cr, ct, cb
        return pic
    fw = min(w, h * ratio)
    fh = fw / ratio
    return sl.shapes.add_picture(str(p), Inches(x + (w - fw) / 2),
                                Inches(y + (h - fh) / 2), Inches(fw), Inches(fh))


def _resolve(v, base):
    s = str(v)
    if s.startswith('@/'):
        return str(Path(__file__).resolve().parents[1] / 'assets' / s[2:])
    return s if Path(s).is_absolute() else str(base / s)


# ---------------------------------------------------------------- 固定件
def _top_nav(sl, th, meta, active, style='slim', y=None):
    """v3.4：'none' 完全去除导航；'slim' 单行细线（当前项高亮、无底色块）；
    'tabs' / 'pills' / 'side' 为旧样式，保留兼容但不再作为默认。"""
    items = meta.get('nav') or []
    ny = T.NAV_Y if y is None else y
    if style in ('none', 'off', None, False):
        return 'none'
    if style == 'tabs':
        n = len(items) or 1
        gap = 0.08
        tw = (T.SLIDE_W - 2 * T.MARGIN - gap * (n - 1)) / n
        for i, it in enumerate(items):
            x = T.MARGIN + i * (tw + gap)
            on = i == active
            _rect(sl, x, ny, tw, T.NAV_H,
                  th.main if on else th.pale, None if on else th.line,
                  radius=True, name='导航项')
            _txt(sl, it, x, ny, tw, T.NAV_H, T.FS['nav'],
                 '#FFFFFF' if on else th.grey, on, 'center', family='num')
    elif style == 'pills':
        # 胶囊导航（避开左侧校徽）
        n = len(items) or 1
        pw, gap = 1.62, 0.08
        x0 = T.SLIDE_W - T.MARGIN - n * pw - (n - 1) * gap - 0.62
        for i, it in enumerate(items):
            x = x0 + i * (pw + gap)
            on = i == active
            _rect(sl, x, ny + 0.04, pw, T.NAV_H - 0.08,
                  th.main if on else th.pale, None if on else th.line, radius=True)
            _txt(sl, it, x, ny + 0.04, pw, T.NAV_H - 0.08,
                 12, '#FFFFFF' if on else th.grey, on, 'center')
    elif style == 'side':
        # 左侧竖排导航
        _rect(sl, 0, 0, 2.02, T.SLIDE_H, th.deep, name='左侧导航栏')
        _txt(sl, meta.get('side_word', '论文答辩'), 0.30, 0.55, 1.5, 0.5,
             17, '#FFFFFF', True)
        n = len(items) or 1
        for i, it in enumerate(items):
            y = 1.55 + i * 0.86
            on = i == active
            if on:
                _rect(sl, 0.16, y, 1.72, 0.70, mix_light(th.main, '#FFFFFF', 0.24), radius=True)
            _txt(sl, it, 0.28, y, 1.5, 0.70, 12.5,
                 '#FFFFFF' if not on else th.deep, on, 'left')
    elif style == 'slim':
        # 极简单行：无底色块、无圆角、无重复章节标签，右侧留白给校徽
        n = len(items) or 1
        gap = 0.18
        tw = (T.SLIDE_W - 2 * T.MARGIN - 1.05 - gap * (n - 1)) / n
        for i, it in enumerate(items):
            x = T.MARGIN + i * (tw + gap)
            on = i == active
            _txt(sl, it, x, ny + 0.02, tw, T.NAV_H - 0.05, 11.5,
                 th.main if on else th.grey, on, 'left', family='num')
            if on:
                _rect(sl, x, ny + T.NAV_H - 0.045, min(tw * 0.62, 1.15), 0.035,
                      th.main, name='当前章节下划线')
    return style


def mix_light(a, b, t):
    return T.mix(a, b, t)


def _logo(sl, th, meta, base, x=T.LOGO_X, y=T.LOGO_Y, d=T.LOGO_R, on_dark=False):
    """默认植入官方校徽；深色底自动切反白版。meta.logo='placeholder' 才回退几何占位。"""
    v = meta.get('logo')
    if v == 'placeholder':
        T.logo_placeholder(sl, th, meta.get('logo_label', '占位'), x, y, d)
        return
    if not v:
        v = (meta.get('logo_white') or T.DUT_ASSETS['emblem_white']) if on_dark \
            else T.DUT_ASSETS['emblem']
    elif on_dark and meta.get('logo_white'):
        v = meta['logo_white']
    _pic(sl, _resolve(v, base), x, y, d, d, 'contain')


def _lockup(sl, th, meta, base, x, y, w, on_dark=False):
    """官方横版校名组合（校徽+标准字），用于封面/目录/结束页。"""
    v = meta.get('lockup') or (T.DUT_ASSETS['lockup_white'] if on_dark
                               else T.DUT_ASSETS['lockup'])
    h = w * 296 / 1128
    _pic(sl, _resolve(v, base), x, y, w, h, 'contain')
    return h


def _page_title(sl, th, spec, x=T.MARGIN, w=None, y=None):
    w = w or (T.SLIDE_W - 2 * T.MARGIN)
    ty = T.TITLE_Y if y is None else y
    no = spec.get('no')
    title = spec.get('title', '')
    sub = spec.get('sub', '')
    x0 = x
    if no:
        _txt(sl, no, x0, ty - 0.03, 0.92, T.TITLE_H, 26, th.main, True,
             'left', 'middle', name='页标题编号', family='num')
        _rect(sl, x0 + 0.96, ty + 0.10, 0.045, T.TITLE_H - 0.22, th.main,
              name='标题竖线')
        x0 += 1.12
    else:
        _rect(sl, x0, ty + 0.10, 0.045, T.TITLE_H - 0.22, th.main,
              name='标题竖线')
        x0 += 0.18
    _txt(sl, title, x0, ty - 0.04, w - (x0 - x), 0.52,
         T.FS['title'], th.ink, True, 'left', 'middle', name='页标题', family='display')
    if sub:
        _txt(sl, sub, x0, ty + 0.46, w - (x0 - x), 0.30,
             T.FS['title_sub'], th.grey, False, 'left', 'middle', name='页标题说明')


# ---------------------------------------------------------------- 封面
COVER_BY_THEME = {
    'dut-blue': 'dut_cover', 'bluewhite': 'dut_cover', 'wine': 'split_photo',
    'key-blue': 'band_center', 'purple': 'left_bar', 'navy': 'navy_block',
    'teal-gold': 'shield',
}


def render_cover(sl, spec, th, meta, base):
    v = spec.get('variant') or COVER_BY_THEME.get(th.key, 'dut_cover')
    title = spec.get('title', '')
    sub = spec.get('subtitle', '')
    en = spec.get('en', '')
    kicker = spec.get('kicker', '')
    info = spec.get('info', [])
    _rect(sl, 0, 0, T.SLIDE_W, T.SLIDE_H, '#FFFFFF')

    if v == 'photo_backdrop':
        # v3.5：满版照片封面（对标用户原稿：左主色块 + 右整幅人物/场景图）
        _rect(sl, 0, 0, T.SLIDE_W, T.SLIDE_H, '#FFFFFF')
        _pic(sl, _resolve(spec.get('image', ''), base) if spec.get('image') else '',
             7.10, 0, T.SLIDE_W - 7.10, T.SLIDE_H, 'cover')
        _rect(sl, 0, 0, 7.10, T.SLIDE_H, th.deep, name='封面主色块')
        _rect(sl, 0, 0, 0.16, T.SLIDE_H, th.main, name='封面竖条')
        _logo(sl, th, meta, base, x=0.62, y=0.34, d=0.72, on_dark=True)
        _rect(sl, 0.62, 1.38, 2.55, 0.42, th.accent)
        _txt(sl, kicker or '优秀团员答辩', 0.62, 1.38, 2.55, 0.42, 12,
             '#FFFFFF', True, 'center')
        _rect(sl, 0.62, 2.04, 0.055, 1.60, th.accent, name='标题红竖线')
        _txt(sl, title, 0.86, 1.98, 5.90, 1.68, T.FS['cover'], '#FFFFFF', True,
             'left', 'middle', 1.16, name='封面题目', family='display')
        _txt(sl, sub, 0.88, 3.78, 5.80, 0.42, T.FS['cover_sub'],
             mix_light('#FFFFFF', th.deep, 0.22), False, 'left')
        _txt(sl, en, 0.88, 4.26, 5.80, 0.62, 11.5,
             mix_light('#FFFFFF', th.deep, 0.36), False, 'left', 'top', 1.25,
             family='num')
        _rect(sl, 0.62, 4.98, 5.86, 1.06, mix_light(th.deep, '#000000', 0.22),
              name='封面信息条')
        _txt(sl, '　|　'.join(info[:2]), 0.84, 5.06, 5.46, 0.42, 12.5,
             '#FFFFFF', False, 'left', 'middle', 1.25)
        _txt(sl, '　|　'.join(info[2:4]), 0.84, 5.54, 5.46, 0.42, 12.5,
             '#FFFFFF', False, 'left', 'middle', 1.25)
        _txt(sl, spec.get('strap', ''), 0.62, 6.18, 5.86, 0.48, 11.5,
             mix_light('#FFFFFF', th.deep, 0.32), False, 'left', 'top', 1.25)
        _rect(sl, 7.10, T.SLIDE_H - 0.42, T.SLIDE_W - 7.10, 0.42, th.deep)
        _txt(sl, spec.get('image_caption', '原稿封面配图'), 7.10,
             T.SLIDE_H - 0.42, T.SLIDE_W - 7.10, 0.42, 11.5, '#FFFFFF',
             False, 'center')

    elif v == 'split_photo':
        _rect(sl, 0, 0, 7.55, 6.62, th.main, name='封面主色块')
        _rect(sl, 0.55, 0.92, 2.35, 0.44, th.accent, radius=True)
        _txt(sl, kicker or '学位论文答辩', 0.55, 0.92, 2.35, 0.44, 12,
             '#FFFFFF', True, 'center')
        _txt(sl, title, 0.55, 1.70, 6.5, 1.60, T.FS['cover'], '#FFFFFF', True,
             'left', 'middle', 1.22, name='封面题目')
        _txt(sl, en, 0.58, 3.42, 6.4, 0.70, T.FS['cover_en'],
             mix_light('#FFFFFF', th.main, 0.22), False, 'left', 'top', 1.25)
        _rect(sl, 0.55, 4.62, 6.35, 1.28, mix_light(th.main, '#000000', 0.20), radius=True)
        _txt(sl, '\n'.join(info[:3]), 0.78, 4.70, 5.9, 1.12, 12.5, '#FFFFFF',
             False, 'left', 'middle', 1.5)
        _pic(sl, _resolve(spec.get('image', ''), base) if spec.get('image') else '',
             7.55, 0, T.SLIDE_W - 7.55, 6.62, 'cover')
        _rect(sl, 7.55, 6.24, T.SLIDE_W - 7.55, 0.38, th.deep)
        _txt(sl, spec.get('image_caption', '资料图'), 7.55, 6.24,
             T.SLIDE_W - 7.55, 0.38, 12, '#FFFFFF', False, 'center')

    elif v == 'band_center':
        _rect(sl, 0, 0, T.SLIDE_W, 0.09, th.deep)
        _logo(sl, th, meta, base, x=6.28, y=0.38, d=0.78)
        _txt(sl, meta.get('institution', ''), 0, 1.20, T.SLIDE_W, 0.34,
             12, th.grey, False, 'center')
        _rect(sl, 0.62, 1.72, T.SLIDE_W - 1.24, 2.55, th.main, radius=True)
        _txt(sl, title, 1.0, 1.86, T.SLIDE_W - 2.0, 2.20, T.FS['cover'],
             '#FFFFFF', True, 'center', 'middle', 1.25, name='封面题目')
        _txt(sl, sub, 0.8, 4.45, T.SLIDE_W - 1.6, 0.42, T.FS['cover_sub'],
             th.deep, False, 'center')
        _pills(sl, th, info, y=5.35)

    elif v == 'left_bar':
        _rect(sl, 0, 0, 3.95, T.SLIDE_H, th.deep, name='封面竖栏')
        _logo(sl, th, meta, base, x=1.62, y=1.40, d=0.86)
        _txt(sl, meta.get('institution', ''), 0.30, 2.46, 3.35, 0.60, 20,
             '#FFFFFF', True, 'center')
        _rect(sl, 4.50, 1.18, 2.55, 0.42, th.main, radius=True)
        _txt(sl, kicker or '学位论文答辩', 4.50, 1.18, 2.55, 0.42, 12,
             '#FFFFFF', True, 'center')
        _txt(sl, title, 4.50, 1.92, 8.15, 1.70, T.FS['cover'], th.ink, True,
             'left', 'middle', 1.25, name='封面题目')
        _txt(sl, en, 4.52, 3.70, 8.0, 0.55, T.FS['cover_en'], th.grey)
        _rect(sl, 4.50, 4.70, 8.10, 1.18, th.main, radius=True)
        _txt(sl, '　|　'.join(info[:4]), 4.78, 4.70, 7.6, 1.18, 12.5,
             '#FFFFFF', False, 'left', 'middle', 1.4)

    elif v == 'navy_block':
        _rect(sl, 0, 0, T.SLIDE_W, 5.32, th.deep, name='封面主色块')
        _logo(sl, th, meta, base, x=6.28, y=0.55, d=0.82)
        _txt(sl, title, 0.8, 1.66, T.SLIDE_W - 1.6, 1.85, 36, '#FFFFFF', True,
             'center', 'middle', 1.25, name='封面题目')
        _txt(sl, en, 1.0, 3.72, T.SLIDE_W - 2.0, 0.50, 13,
             mix_light('#FFFFFF', th.deep, 0.28), False, 'center')
        _pills(sl, th, info, y=5.78, dark_text=True)

    elif v == 'dut_cover':
        # 大工蓝默认封面：官方校徽组合 + 衬线大标题 + 技术线稿，无圆角、无朴素大色块
        _rect(sl, 0, 0, T.SLIDE_W, 0.085, th.deep, name='封面顶线')
        _rect(sl, 0, 0.085, 0.16, 6.30, th.main, name='封面竖条')
        T.ghost_num(sl, 'DUT', 7.10, 4.46, 5.70, 1.80, 72,
                    mix_light(th.card, '#FFFFFF', 0.45))
        lh = _lockup(sl, th, meta, base, 0.62, 0.34, 4.55)
        _txt(sl, kicker or '学位论文答辩', 0.62, 0.34 + lh + 0.12, 4.55, 0.32,
             12, th.main, True, 'left', name='封面标签', family='num')
        _rect(sl, 0.62, 2.04, 0.055, 1.52, th.accent, name='标题红竖线')
        _txt(sl, title, 0.86, 1.98, 9.9, 1.64, T.FS['cover'], th.ink, True,
             'left', 'middle', 1.16, name='封面题目', family='display')
        _txt(sl, en, 0.88, 3.68, 10.6, 0.50, 12.5, th.grey, False, 'left',
             name='封面英文', family='num')
        _rect(sl, 0.62, 4.40, 2.72, 0.46, th.main)
        _txt(sl, info[0] if info else '汇报人：＿＿＿', 0.62, 4.40, 2.72, 0.46,
             13, '#FFFFFF', True, 'center')
        _rect(sl, 0.62, 5.22, 11.80, 0.80, th.deep, name='封面信息条')
        _txt(sl, '　|　'.join(info[:4]), 0.86, 5.22, 11.32, 0.80, 13,
             '#FFFFFF', False, 'left', 'middle', 1.30)
        _txt(sl, spec.get('strap', ''), 0.62, 6.16, 11.8, 0.38, 12,
             th.grey, False, 'left')
        _logo(sl, th, meta, base, x=12.14, y=0.22, d=0.62)

    else:  # shield —— 藏青金盾卡封面
        _rect(sl, 0, 0, T.SLIDE_W, 0.075, th.accent)
        _rect(sl, 0.50, 0.42, 2.30, 2.15, '#FFFFFF', th.line, radius=False,
              name='校徽盾卡')
        _logo(sl, th, meta, base, x=1.30, y=0.62, d=0.72)
        _txt(sl, meta.get('institution', ''), 0.55, 1.48, 2.2, 0.55, 12,
             th.ink, True, 'center')
        _rect(sl, 3.05, 0.52, 3.45, 0.40, th.accent, radius=True)
        _txt(sl, kicker or '优秀成果汇报', 3.05, 0.52, 3.45, 0.40, 12,
             '#FFFFFF', True, 'center')
        _rect(sl, 3.05, 1.18, 9.62, 2.72, th.main, radius=True, name='封面标题块')
        _txt(sl, title, 3.42, 1.34, 8.9, 1.85, T.FS['cover'], '#FFFFFF', True,
             'left', 'middle', 1.22, name='封面题目')
        _txt(sl, sub, 3.45, 3.28, 8.9, 0.48, 13,
             mix_light('#FFFFFF', th.main, 0.25), False, 'left')
        _txt(sl, en, 3.05, 4.12, 9.6, 0.52, 12, th.grey, False, 'left')
        _pills(sl, th, info, y=5.05)
        _rect(sl, 3.05, 6.10, 9.62, 0.42, th.pale, radius=True)
        _txt(sl, spec.get('strap', ''), 3.25, 6.10, 9.2, 0.42, 12,
             th.ink, False, 'left')

    T.footer_bar(sl, th)


def _pills(sl, th, info, y, dark_text=False):
    n = max(len(info), 1)
    gap = 0.10
    pw = (T.SLIDE_W - 2 * T.MARGIN - gap * (n - 1)) / n
    for i, s in enumerate(info):
        x = T.MARGIN + i * (pw + gap)
        _rect(sl, x, y, pw, 0.52, th.pale if dark_text else th.pale,
              th.line, radius=True, name='信息胶囊')
        _txt(sl, s, x + 0.08, y, pw - 0.16, 0.52, 12,
             th.ink, False, 'center')


# ---------------------------------------------------------------- 目录 / 章节
def render_toc(sl, spec, th, meta, base):
    """编辑式目录：无深色竖栏、无圆角编号卡。大号幽灵数字 + 衬线章节名 +
    虚线引导 + 页码 + 竖排英文标签，靠字距与细线建立设计感。"""
    _rect(sl, 0, 0, T.SLIDE_W, T.SLIDE_H, '#FFFFFF')
    _rect(sl, 0, 0, T.SLIDE_W, 0.085, th.deep, name='目录顶线')
    T.ghost_num(sl, '01—04', 8.20, 2.02, 3.10, 1.00, 54, th.card)
    lh = _lockup(sl, th, meta, base, T.MARGIN, 0.32, 4.10)
    _txt(sl, 'CONTENTS  /  汇报提纲', T.MARGIN, 0.32 + lh + 0.10, 6.0, 0.32,
         13, th.main, True, 'left', name='目录眉标', family='num')
    _rect(sl, T.MARGIN, 1.96, 0.055, 0.94, th.accent, name='目录红竖线')
    _txt(sl, spec.get('word', '汇报提纲'), T.MARGIN + 0.22, 1.92, 6.8, 0.82,
         38, th.ink, True, 'left', 'middle', name='目录大标题', family='display')
    _txt(sl, spec.get('desc', ''), T.MARGIN + 0.24, 2.78, 7.6, 0.36,
         T.FS['small'], th.grey, False, 'left', 'top', 1.25)
    T.rotated_label(sl, 'DALIAN UNIVERSITY OF TECHNOLOGY',
                    10.60, 2.81, 4.60, 0.38, 11, th.grey)
    items = spec.get('items', [])
    top, rh = 3.24, 0.82
    for i, it in enumerate(items):
        y = top + i * rh
        _rect(sl, T.MARGIN, y, 11.98, 0.012, th.line, name='目录细线')
        T.ghost_num(sl, it.get('n', f'{i+1:02d}'), T.MARGIN, y + 0.02,
                    1.10, 0.78, 44, th.card)
        _txt(sl, it.get('title', ''), T.MARGIN + 1.28, y + 0.04, 6.4, 0.40,
             20, th.ink, True, 'left', name='目录章节名', family='display')
        _txt(sl, it.get('desc', ''), T.MARGIN + 1.30, y + 0.44, 8.2, 0.34,
             T.FS['small'], th.grey, False, 'left')
        T.dashed_h(sl, T.MARGIN + 7.70, y + 0.40, 3.44, th.line, 0.07, 0.04)
        _txt(sl, f'{i+1:02d}', 11.62, y + 0.10, 0.78, 0.44, 18, th.main, True,
             'right', name='目录页码', family='num')
    _rect(sl, T.MARGIN, top + len(items) * rh, 11.98, 0.012, th.line)
    T.conclusion_bar(sl, th, spec.get('conclusion', '四问共享一条证据链，各段输出冻结为结果表'),
                     y=6.82, h=0.40, tone='deep', label='')
    T.footer_text(sl, th, meta.get('footer_org', ''), '',
                  '汇报提纲' if meta.get('footer_section') else '')
    T.footer_bar(sl, th)
    _logo(sl, th, meta, base, x=12.14, y=0.20, d=0.60)


def render_chapter(sl, spec, th, meta, base, page_no=1):
    _rect(sl, 0, 0, T.SLIDE_W, T.SLIDE_H, '#FFFFFF')
    if spec.get('style', 'number') == 'band':
        _rect(sl, 0, 1.70, T.SLIDE_W, 3.10, th.deep, name='章节横幅')
        _txt(sl, spec.get('n', '01'), 0.85, 1.82, 2.5, 2.85, 86,
             '#FFFFFF', True, 'left')
        _rect(sl, 3.32, 2.10, 0.05, 2.30, th.accent)
        _txt(sl, spec.get('title', ''), 3.62, 2.20, 8.6, 0.85, 34,
             '#FFFFFF', True, 'left')
        _txt(sl, spec.get('desc', ''), 3.62, 3.18, 8.6, 1.10, 14,
             mix_light('#FFFFFF', th.deep, 0.28), False, 'left', 'top', 1.4)
    else:
        _txt(sl, spec.get('kicker', 'CHAPTER'), 0.85, 1.30, 4.0, 0.40, 14,
             th.grey, True, 'left')
        _txt(sl, spec.get('n', '01'), 0.78, 1.78, 4.2, 2.05, T.FS['chapter_n'],
             th.main, True, 'left', family='num')
        _rect(sl, 5.10, 1.86, 0.05, 2.60, th.accent if th.key == 'nature-teal' else th.main)
        _txt(sl, spec.get('title', ''), 5.42, 1.94, 7.1, 0.90,
             T.FS['chapter_title'], th.ink, True, 'left', family='display')
        _txt(sl, spec.get('desc', ''), 5.42, 2.92, 7.1, 1.30,
             T.FS['chapter_desc'], th.grey, False, 'left', 'top', 1.45)
        pts = spec.get('points', [])
        for i, p in enumerate(pts[:4]):
            y = 4.62 + i * 0.52
            _rect(sl, 5.42, y, 7.05, 0.44, th.pale, th.line, radius=True)
            _txt(sl, f'{i+1:02d}', 5.52, y, 0.55, 0.44, 13, th.main, True, 'center')
            _txt(sl, p, 6.15, y, 6.2, 0.44, 13, th.ink, False, 'left')
    _logo(sl, th, meta, base)
    T.footer_text(sl, th, meta.get('footer_org', ''), page_no,
                  spec.get('section', '') if meta.get('footer_section') else '')
    T.footer_bar(sl, th)


# ---------------------------------------------------------------- 内容页
def render_content(sl, spec, th, meta, base, page_no=1):
    _rect(sl, 0, 0, T.SLIDE_W, T.SLIDE_H, th.pale)
    nav_style = meta.get('nav_style', 'slim')
    active = spec.get('nav', 0)
    nav_items = meta.get('nav') or []
    section = spec.get('section') or (nav_items[active] if active < len(nav_items) else '')
    judgement = spec.get('judgement')
    if judgement:
        # 章节标签只放页脚右侧；顶部横条右上角留给校徽，避免两件叠字
        T.judgement_band(sl, th, judgement, '')
        y_nav, y_title, y_body = 0.70, 1.08, 1.90
    else:
        y_nav, y_title, y_body = T.NAV_Y, T.TITLE_Y, T.BODY_Y
    _top_nav(sl, th, meta, active, nav_style, y=y_nav)
    left = 2.28 if nav_style == 'side' else T.MARGIN
    width = T.SLIDE_W - left - T.MARGIN
    _logo(sl, th, meta, base)
    _page_title(sl, th, spec, x=left, w=width, y=y_title)

    profile = spec.get('layout') or meta.get('layout_profile') or T.DEFAULT_LAYOUT
    blocks = spec.get('blocks', [])
    y0 = y_body
    y1 = (T.BODY_BOTTOM - 0.10) if spec.get('conclusion') else 6.98
    total = y1 - y0
    fixed = sum(float(b.get('h', 0)) for b in blocks)
    gap = 0.08 if profile == 'dense' else 0.12
    gaps = gap * max(len(blocks) - 1, 0)
    flex = max(total - fixed - gaps, 0.6)
    wsum = sum(float(b.get('weight', 1)) for b in blocks if not b.get('h')) or 1
    y = y0
    for b in blocks:
        h = float(b['h']) if b.get('h') else flex * float(b.get('weight', 1)) / wsum
        render_block(sl, b, left, y, width, h, th, base)
        y += h + gap
    if spec.get('conclusion'):
        T.conclusion_bar(sl, th, spec['conclusion'],
                         tone=spec.get('conclusion_tone', 'red'),
                         label=spec.get('conclusion_label', ''))
    T.footer_text(sl, th, meta.get('footer_org', ''), page_no,
                  section if meta.get('footer_section') else '')
    T.footer_bar(sl, th)


def render_end(sl, spec, th, meta, base):
    _rect(sl, 0, 0, T.SLIDE_W, T.SLIDE_H, th.deep, name='结束页底')
    _logo(sl, th, meta, base, x=6.28, y=1.05, d=0.80, on_dark=True)
    _txt(sl, spec.get('title', '感谢聆听，敬请批评指正'), 0.8, 2.35,
         T.SLIDE_W - 1.6, 1.05, 38, '#FFFFFF', True, 'center', name='结束页标题', family='display')
    _rect(sl, 5.92, 3.62, 1.50, 0.045, th.accent if th.key == 'nature-teal' else '#FFFFFF')
    _txt(sl, spec.get('subtitle', ''), 1.2, 3.86, T.SLIDE_W - 2.4, 0.60, 16,
         mix_light('#FFFFFF', th.deep, 0.26), False, 'center')
    pts = spec.get('points', [])
    if pts:
        y = 4.86
        n = len(pts)
        pw = (T.SLIDE_W - 2 * T.MARGIN - 0.09 * (n - 1)) / n
        for i, p in enumerate(pts):
            x = T.MARGIN + i * (pw + 0.14)
            _rect(sl, x, y, pw, 0.86, mix_light(th.deep, '#FFFFFF', 0.10),
                  mix_light(th.deep, '#FFFFFF', 0.22), radius=True)
            _txt(sl, p, x + 0.10, y, pw - 0.20, 0.86, 12.5, '#FFFFFF',
                 False, 'center')
    T.footer_bar(sl, th)


# ---------------------------------------------------------------- 组件
def render_block(sl, b, x, y, w, h, th, base):
    kind = b.get('type')
    fn = {
        'stat_row': b_stat_row, 'num_cards': b_num_cards, 'split': b_split,
        'flow': b_flow, 'table': b_table, 'figure': b_figure,
        'fig_row': b_fig_row, 'matrix': b_matrix, 'milestones': b_milestones,
        'stages': b_stages, 'refs': b_refs, 'bars': b_bars, 'line': b_line,
        'note': b_note, 'kv_strip': b_kv_strip,
        'num_list': b_num_list, 'tag_rows': b_tag_rows, 'paper_card': b_paper_card,
        'split_dense': b_split_dense, 'three_step': b_three_step,
        'stat_inline': b_stat_inline, 'quote': b_quote,
        'photo_grid': b_photo_grid,
    }.get(kind)
    if fn is None:
        WARN.append(f'未知组件 {kind}')
        return
    fn(sl, b, x, y, w, h, th, base)


def b_stat_row(sl, b, x, y, w, h, th, base):
    items = b.get('items', [])
    n = max(len(items), 1)
    gap = 0.10
    cw = (w - gap * (n - 1)) / n
    for i, it in enumerate(items):
        cx = x + i * (cw + gap)
        tone = it.get('tone', 'main' if i % 2 == 0 else 'pale')
        fill = {'main': th.main, 'deep': th.deep, 'pale': '#FFFFFF',
                'card': th.card}[tone]
        fg = '#FFFFFF' if tone in ('main', 'deep') else th.ink
        sub = th.grey if tone not in ('main', 'deep') else mix_light('#FFFFFF', fill, 0.28)
        _rect(sl, cx, y, cw, h, fill, th.line if tone in ('pale', 'card') else None,
              radius=True, name='大数字卡')
        _txt(sl, it.get('value', ''), cx + 0.16, y + 0.04, cw - 0.32,
             h * 0.54, T.FS['stat'], fg, True, 'center', name='大数字', family='num')
        _txt(sl, it.get('label', ''), cx + 0.14, y + h * 0.60, cw - 0.28,
             h * 0.18, T.FS['stat_label'], fg, True, 'center')
        _txt(sl, it.get('note', ''), cx + 0.14, y + h * 0.78, cw - 0.28,
             h * 0.20, T.FS['stat_note'], sub, False, 'center')


def b_num_cards(sl, b, x, y, w, h, th, base):
    items = b.get('items', [])
    n = max(len(items), 1)
    gap = 0.10
    cw = (w - gap * (n - 1)) / n
    for i, it in enumerate(items):
        cx = x + i * (cw + gap)
        _rect(sl, cx, y, cw, h, '#FFFFFF', th.line, radius=True, name='编号卡')
        _rect(sl, cx + 0.14, y + 0.14, 0.46, 0.42, th.main, radius=True)
        _txt(sl, it.get('n', f'{i+1:02d}'), cx + 0.14, y + 0.14, 0.46, 0.42,
             14, '#FFFFFF', True, 'center')
        _txt(sl, it.get('title', ''), cx + 0.70, y + 0.12, cw - 0.84, 0.46,
             15, th.ink, True, 'left')
        _rect(sl, cx + 0.14, y + 0.64, cw - 0.28, 0.02, th.line)
        T.bullet_lines(sl, it.get('points', []), cx + 0.18, y + 0.76,
                       cw - 0.36, h - 0.88, 12.5, th.ink, '■', 1.28)


def b_split(sl, b, x, y, w, h, th, base):
    items = b.get('items', [])
    n = max(len(items), 1)
    gap = 0.12
    cw = (w - gap * (n - 1)) / n
    for i, it in enumerate(items):
        cx = x + i * (cw + gap)
        _rect(sl, cx, y, cw, 0.48, th.main, radius=True)
        _txt(sl, it.get('head', ''), cx + 0.16, y, cw - 0.32, 0.48,
             T.FS['head'], '#FFFFFF', True, 'left')
        _rect(sl, cx, y + 0.54, cw, h - 0.54, '#FFFFFF', th.line, radius=True)
        T.bullet_lines(sl, it.get('points', []), cx + 0.22, y + 0.70,
                       cw - 0.44, h - 0.86, 13, th.ink, '➤', 1.34)
        if it.get('tag'):
            _rect(sl, cx + cw - 1.55, y + 0.08, 1.40, 0.32, th.accent, radius=True)
            _txt(sl, it['tag'], cx + cw - 1.55, y + 0.08, 1.40, 0.32,
                 12, '#FFFFFF', True, 'center')


def b_flow(sl, b, x, y, w, h, th, base):
    items = b.get('items', [])
    n = max(len(items), 1)
    bar_h = min(0.92, h * 0.34)
    seg_w = (w - 0.10 * (n - 1)) / n
    for i, it in enumerate(items):
        cx = x + i * (seg_w + 0.10)
        col = T.mix(th.main, th.deep, i / max(n - 1, 1))
        T.chevron(sl, cx, y, seg_w, bar_h, col, first=(i == 0))
        # chevron 左端是 V 形缺口：文字起点要退到缺口之后，否则编号被前一段尖角盖住
        _txt(sl, it.get('title', ''), cx + 0.48, y, seg_w - 0.72, bar_h,
             14.5, '#FFFFFF', True, 'left')
    notes = b.get('notes', [])
    ny = y + bar_h + 0.14
    if notes:
        nw = (w - 0.14 * (len(notes) - 1)) / len(notes)
        for i, nt in enumerate(notes):
            nx = x + i * (nw + 0.14)
            _rect(sl, nx, ny, nw, 0.88, '#FFFFFF', th.line, radius=True)
            _txt(sl, nt.get('label', ''), nx + 0.14, ny + 0.04, nw - 0.28, 0.26,
                 12, th.main, True, 'left')
            _txt(sl, nt.get('text', ''), nx + 0.14, ny + 0.32, nw - 0.28, 0.52,
                 12, th.ink, False, 'left', 'top', 1.20)
        ny += 1.00
    if b.get('strip'):
        _rect(sl, x, ny, w, min(0.54, max(y + h - ny, 0.30)), th.deep, radius=True)
        _txt(sl, b['strip'], x + 0.20, ny, w - 0.40,
             min(0.54, max(y + h - ny, 0.30)), 13, '#FFFFFF', True, 'left')


def b_table(sl, b, x, y, w, h, th, base):
    cols = b.get('columns', [])
    rows = b.get('rows', [])
    note_h = 0.36 if b.get('note') else 0
    th_h = min(h - note_h, 0.46 * (len(rows) + 1) + 0.10)
    gt = sl.shapes.add_table(len(rows) + 1, len(cols), Inches(x), Inches(y),
                             Inches(w), Inches(th_h)).table
    widths = b.get('widths') or [1 / len(cols)] * len(cols)
    s = sum(widths)
    for j, cw in enumerate(widths):
        gt.columns[j].width = Inches(w * cw / s)
    for j, c in enumerate(cols):
        cell = gt.cell(0, j)
        cell.text = str(c)
        cell.fill.solid()
        cell.fill.fore_color.rgb = T.rgb(th.main)
        for p in cell.text_frame.paragraphs:
            p.alignment = PP_ALIGN_CENTER
            for r in p.runs:
                T.font(r, 12.5, '#FFFFFF', True)
    for i, row in enumerate(rows, 1):
        for j, v in enumerate(row):
            cell = gt.cell(i, j)
            cell.text = str(v)
            cell.fill.solid()
            cell.fill.fore_color.rgb = T.rgb('#FFFFFF' if i % 2 else th.pale)
            for p in cell.text_frame.paragraphs:
                p.alignment = PP_ALIGN_CENTER
                for r in p.runs:
                    hit = str(v) in (b.get('highlights') or [])
                    T.font(r, 12.5, th.main if hit else th.ink, hit)
    if b.get('note'):
        _rect(sl, x, y + th_h + 0.08, w, note_h - 0.08, th.card, radius=True)
        _txt(sl, b['note'], x + 0.16, y + th_h + 0.08, w - 0.32, note_h - 0.08,
             12, th.ink, False, 'left')


def b_figure(sl, b, x, y, w, h, th, base):
    cap_h = 0.30 if (b.get('caption') or b.get('tag')) else 0
    _rect(sl, x, y, w, h - cap_h, '#FFFFFF', th.line, radius=True)
    _pic(sl, _resolve(b.get('file', ''), base), x + 0.06, y + 0.06,
         w - 0.12, h - cap_h - 0.12, b.get('fit', 'smart'))
    if cap_h:
        _rect(sl, x, y + h - cap_h, w, cap_h, th.deep, radius=True)
        tag = b.get('tag', '')
        cap = b.get('caption', '')
        s = (f'{tag}  |  {cap}' if tag and cap else tag or cap)
        _txt(sl, s, x + 0.14, y + h - cap_h, w - 0.28, cap_h,
             T.FS['caption'], '#FFFFFF', False, 'center', family='num')



def b_photo_grid(sl, b, x, y, w, h, th, base):
    """v3.5 自适应图片墙：按每张图的真实宽高比做 justified rows。

    核心是「格子宽 = 行高 × 原图比例」，于是 cover 的裁剪量为 0：
    横图占宽格、竖图占窄格、超宽横幅独自成行，全部铺满且不变形、不留白。
    二分行高让总高度贴合块高；末行余宽补一张说明卡，不裸露空白。
    """
    items = b.get('items') or []
    if not items:
        return
    label = b.get('label', '')
    lab_h = 0.28 if label else 0
    area_y, area_h = y + lab_h, max(h - lab_h, 0.4)
    cap_h = float(b.get('caption_h', 0.24))
    gap = float(b.get('gap', 0.055))
    ratios, paths = [], []
    for it in items:
        fp = _resolve(it.get('file', ''), base)
        paths.append(fp)
        try:
            with Image.open(fp) as im:
                iw, ih = im.size
                ratios.append(max(iw / max(ih, 1), 0.12))
        except Exception:
            ratios.append(1.5)

    def build(target):
        rows, cur, acc = [], [], 0.0
        for i, r in enumerate(ratios):
            cur.append(i)
            acc += r
            if acc * target >= w - gap * (len(cur) - 1):
                rows.append((cur, acc))
                cur, acc = [], 0.0
        if cur:
            rows.append((cur, acc))
        out = []
        for k, (idx, acc) in enumerate(rows):
            avail = w - gap * (len(idx) - 1)
            full = avail / max(acc, 0.01)
            rh = full if k < len(rows) - 1 else min(full, target * 1.25)
            out.append((idx, rh, rh * acc))
        return out

    lo, hi = 0.18, 8.0
    for _ in range(48):
        mid = (lo + hi) / 2
        lay = build(mid)
        total = sum(rh + cap_h for _, rh, _ in lay) + gap * (len(lay) - 1)
        if total > area_h:
            hi = mid
        else:
            lo = mid
    lay = build(max(lo, 0.18))
    n_rows = len(lay)
    fixed = n_rows * cap_h + gap * max(n_rows - 1, 0)
    img_area = max(area_h - fixed, 0.35)
    cur = sum(rh for _, rh, _ in lay) or 1
    k = min(1.0, img_area / cur)          # 只缩图区，图注条高度恒定，文字不溢出
    lay = [(idx, rh * k, used * k) for idx, rh, used in lay]
    gap *= k

    # v3.6：诊断过窄格子（超长竖图按比例显示会变成细条，须给足块高）
    min_cw = float(b.get('min_cell_w', 0.30))
    for idx, rh, _used in lay:
        if any(rh * ratios[i] < min_cw for i in idx):
            WARN.append(f'photo_grid 格子 <{min_cw} in：请提高该块 h 或把超长竖图单独成组')
            break

    if label:
        _rect(sl, x, y, w, lab_h - 0.04, th.main, name='图片墙标签条')
        _txt(sl, label, x + 0.12, y, w - 0.24, lab_h - 0.04,
             11.5, '#FFFFFF', True, 'left', family='num')

    cy = area_y
    for k, (idx, rh, used) in enumerate(lay):
        cx = x
        for i in idx:
            cw = rh * ratios[i]
            _rect(sl, cx, cy, cw, rh, '#FFFFFF', th.line, name='图片墙格')
            _pic(sl, paths[i], cx + 0.02, cy + 0.02, cw - 0.04, rh - 0.04,
                 'cover')
            cap = items[i].get('caption', '') or items[i].get('tag', '')
            if cap_h > 0.05 and cap:
                # 窄格（竖图）只留序号，避免长图注换行溢出
                short = cap if cw >= 0.72 else str(i + 1).zfill(2)
                fs = min(9.5, max(7.0, cap_h * 40))
                _rect(sl, cx, cy + rh, cw, cap_h, th.deep, name='图片墙图注底')
                _txt(sl, short, cx + 0.03, cy + rh, max(cw - 0.06, 0.18), cap_h,
                     fs, '#FFFFFF', False, 'center')
            cx += cw + gap
        spare = w - (used + gap * max(len(idx) - 1, 0))
        if spare > 0.55:
            wide = spare > 2.6      # 竖图组余宽很大：改主色信息块，不裸露空淡卡
            fill = th.main if wide else th.card
            fg = '#FFFFFF' if wide else th.main
            txt = (b.get('spare_label', '原稿配图 · 全部保留')
                   + ('\n' + (b.get('spare_note') or '原稿配图 · 全部保留')
                      if wide else ''))
            _rect(sl, cx, cy, spare - 0.02, rh + cap_h, fill,
                  None if wide else th.line, name='图片墙余宽卡')
            _txt(sl, txt, cx + 0.10, cy, spare - 0.22, rh + cap_h,
                 11, fg, True, 'center')
        cy += rh + cap_h + gap

    # 图少 / 单行时下方会空一大截：补一张说明卡，把块高用满、不裸露白底
    rest = (y + h) - cy
    if rest > 0.45:
        hh = rest - 0.06
        note = b.get('note') or (
            '原稿配图按真实宽高比自适应排布：横图占宽格、竖图占窄格、'
            '超宽横幅独自成行；全部保留，不拉伸、不留白。')
        if hh < 0.75:      # 矮卡用短文案 + 小字号，避免两行孤行
            note = b.get('note_short') or '原稿配图全部保留 · 按真实比例自适应，不拉伸、不留白。'
            fs = 10.0
        else:
            fs = 11.5
        _rect(sl, x, cy, w, hh, th.card, th.line, name='图片墙说明卡')
        _rect(sl, x, cy, 0.055, hh, th.main, name='图片墙说明竖条')
        _txt(sl, note, x + 0.20, cy, w - 0.40, hh, fs,
             th.ink, False, 'left', 'middle', 1.30)


def b_fig_row(sl, b, x, y, w, h, th, base):
    items = b.get('items', [])
    n = max(len(items), 1)
    gap = 0.10
    cw = (w - gap * (n - 1)) / n
    for i, it in enumerate(items):
        b_figure(sl, it, x + i * (cw + gap), y, cw, h, th, base)


def b_matrix(sl, b, x, y, w, h, th, base):
    groups = b.get('groups', [])
    n = max(len(groups), 1)
    gap = 0.09
    gh = (h - gap * (n - 1)) / n
    for gi, g in enumerate(groups):
        gy = y + gi * (gh + gap)
        items = g.get('items', [])
        m = max(len(items), 1)
        cw = (w - gap * (m - 1)) / m
        tone = g.get('tone', 'main')
        fill = th.main if tone == 'main' else (th.card if tone == 'pale' else '#FFFFFF')
        fg = '#FFFFFF' if tone == 'main' else th.ink
        for i, it in enumerate(items):
            cx = x + i * (cw + gap)
            _rect(sl, cx, gy, cw, gh, fill,
                  th.line if tone != 'main' else None, radius=True, name='矩阵卡')
            _txt(sl, it.get('title', ''), cx + 0.14, gy + 0.06, cw - 0.28,
                 0.34, 13, fg, True, 'left')
            _txt(sl, it.get('text', ''), cx + 0.14, gy + 0.40, cw - 0.28,
                 gh - 0.46, 12, fg if tone == 'main' else th.grey,
                 False, 'left', 'top', 1.28)


def b_milestones(sl, b, x, y, w, h, th, base):
    left = 1.86
    span = w - left - 0.10
    tasks = b.get('tasks', [])
    ms = b.get('milestones', [])
    lane_h = min(0.46, (h - 1.00) / max(len(tasks), 1))
    for i, tk in enumerate(tasks):
        ty = y + i * (lane_h + 0.06)
        _txt(sl, tk.get('name', ''), x, ty, left - 0.14, lane_h, 12,
             th.ink, True, 'left')
        _rect(sl, x + left, ty + 0.08, span, lane_h - 0.16, '#FFFFFF', th.line,
              radius=True)
        s, e = tk.get('start', 0), tk.get('end', 1)
        _rect(sl, x + left + span * s, ty + 0.08, max(span * (e - s), 0.12),
              lane_h - 0.16, T.mix(th.main, th.deep, i / max(len(tasks), 1)),
              radius=True, name='阶段条')
    my = y + h - 0.86
    n = max(len(ms), 1)
    mw = (w - 0.09 * (n - 1)) / n
    for i, m in enumerate(ms):
        mx = x + i * (mw + 0.14)
        _rect(sl, mx, my, mw, 0.80, th.deep, radius=True)
        _txt(sl, m.get('n', ''), mx + 0.12, my + 0.04, mw - 0.24, 0.30,
             15, '#FFFFFF', True, 'left')
        _txt(sl, m.get('text', ''), mx + 0.12, my + 0.34, mw - 0.24, 0.42,
             12, mix_light('#FFFFFF', th.deep, 0.26), False, 'left', 'top')


def b_stages(sl, b, x, y, w, h, th, base):
    items = b.get('items', [])
    n = max(len(items), 1)
    gap = 0.42
    cw = (w - gap * (n - 1)) / n
    for i, it in enumerate(items):
        cx = x + i * (cw + gap)
        _rect(sl, cx, y, cw, h, '#FFFFFF', th.line, radius=True)
        _rect(sl, cx, y, cw, 0.46, th.main, radius=True)
        _txt(sl, it.get('title', ''), cx + 0.12, y, cw - 0.24, 0.46,
             13.5, '#FFFFFF', True, 'center')
        _txt(sl, it.get('text', ''), cx + 0.18, y + 0.60, cw - 0.36,
             h - 0.72, 12, th.ink, False, 'left', 'top', 1.34)
        if i < n - 1:
            _txt(sl, '➜', cx + cw, y + h / 2 - 0.22, gap, 0.44, 20,
                 th.accent, True, 'center')


def b_refs(sl, b, x, y, w, h, th, base):
    items = b.get('items', [])
    n = 2
    gap = 0.12
    cw = (w - gap) / n
    per = (len(items) + 1) // n
    for i, it in enumerate(items):
        col, row = i // per, i % per
        cx = x + col * (cw + gap)
        ch = (h - 0.12 * (per - 1)) / per
        cy = y + row * (ch + 0.12)
        _rect(sl, cx, cy, cw, ch, '#FFFFFF', th.line, radius=True)
        _rect(sl, cx, cy, cw, 0.40, th.main, radius=True)
        _txt(sl, it.get('title', ''), cx + 0.14, cy, cw - 0.28, 0.40,
             12.5, '#FFFFFF', True, 'left')
        _txt(sl, it.get('body', ''), cx + 0.16, cy + 0.48, cw - 0.32,
             ch - 0.94, 12, th.ink, False, 'left', 'top', 1.30)
        if it.get('tag'):
            _rect(sl, cx + 0.16, cy + ch - 0.40, cw - 0.32, 0.30, th.card,
                  radius=True)
            _txt(sl, it['tag'], cx + 0.16, cy + ch - 0.40, cw - 0.32, 0.30,
                 12, th.ink, False, 'center')


def _native_chart(sl, b, x, y, w, h, th, kind):
    cd = CategoryChartData()
    cd.categories = b.get('categories', [])
    for s in b.get('series', []):
        cd.add_series(s.get('name', ''), s.get('values', []))
    gf = sl.shapes.add_chart(kind, Inches(x), Inches(y), Inches(w), Inches(h), cd)
    ch = gf.chart
    # 图表文字也用内置字体，避免 LibreOffice/PowerPoint 回落到 Carlito / DejaVu
    try:
        ch.font.name = T.FONTS['body'][0]
        ch.font.size = Pt(12)
    except Exception:
        pass
    ch.has_legend = len(b.get('series', [])) > 1
    if ch.has_legend:
        ch.legend.position = XL_LEGEND_POSITION.BOTTOM
        ch.legend.include_in_layout = False
        ch.legend.font.size = Pt(12)
        ch.legend.font.name = T.FONTS['body'][0]
    try:
        ch.value_axis.has_major_gridlines = True
        ch.value_axis.major_gridlines.format.line.color.rgb = T.rgb('#E3E9F0')
        ch.value_axis.tick_labels.font.size = Pt(12)
        ch.value_axis.tick_labels.font.name = T.FONTS['body'][0]
        ch.category_axis.tick_labels.font.size = Pt(12)
        ch.category_axis.tick_labels.font.name = T.FONTS['body'][0]
    except Exception:
        pass
    palette = [th.main, th.accent, T.mix(th.main, '#FFFFFF', 0.45), th.deep]
    for i, ser in enumerate(ch.series):
        try:
            ser.format.fill.solid()
            ser.format.fill.fore_color.rgb = T.rgb(palette[i % len(palette)])
            ser.format.line.fill.background()
        except Exception:
            pass
    return gf


def b_bars(sl, b, x, y, w, h, th, base):
    _rect(sl, x, y, w, h, '#FFFFFF', th.line, radius=True)
    note = b.get('note')
    _native_chart(sl, b, x + 0.10, y + 0.08, w - 0.20,
                  h - (0.42 if note else 0.16), th, XL_CHART_TYPE.COLUMN_CLUSTERED)
    if note:
        _txt(sl, note, x + 0.16, y + h - 0.34, w - 0.32, 0.28, 12,
             th.grey, False, 'left')


def b_line(sl, b, x, y, w, h, th, base):
    _rect(sl, x, y, w, h, '#FFFFFF', th.line, radius=True)
    note = b.get('note')
    _native_chart(sl, b, x + 0.10, y + 0.08, w - 0.20,
                  h - (0.42 if note else 0.16), th, XL_CHART_TYPE.LINE_MARKERS)
    if note:
        _txt(sl, note, x + 0.16, y + h - 0.34, w - 0.32, 0.28, 12,
             th.grey, False, 'left')


def b_note(sl, b, x, y, w, h, th, base):
    _rect(sl, x, y, w, h, th.card, radius=True)
    _rect(sl, x, y, 0.045, h, th.accent if th.key == 'nature-teal' else th.main)
    _txt(sl, b.get('text', ''), x + 0.18, y, w - 0.34, h,
         T.FS['small'], th.ink, False, 'left')


def b_kv_strip(sl, b, x, y, w, h, th, base):
    items = b.get('items', [])
    n = max(len(items), 1)
    gap = 0.09
    cw = (w - gap * (n - 1)) / n
    for i, it in enumerate(items):
        cx = x + i * (cw + gap)
        _rect(sl, cx, y, cw, h, th.deep if i == 0 else '#FFFFFF',
              None if i == 0 else th.line, radius=True)
        fg = '#FFFFFF' if i == 0 else th.main
        _txt(sl, it.get('value', ''), cx + 0.10, y + 0.04, cw - 0.20,
             h * 0.46, 26, fg, True, 'center')
        _txt(sl, it.get('label', ''), cx + 0.10, y + h * 0.50, cw - 0.20,
             h * 0.24, 12.5, fg, True, 'center')
        _txt(sl, it.get('note', ''), cx + 0.10, y + h * 0.74, cw - 0.20,
             h * 0.22, 12, fg if i == 0 else th.grey, False, 'center')


# ---------------------------------------------------------------- 第二批素材组件（直角 / 高密度）
def b_num_list(sl, b, x, y, w, h, th, base):
    """深蓝标题条 + 编号圆点列表 + 虚线分隔（素材 12「核心问题」/ 13「全文主线」）。"""
    head = b.get('head', '')
    hh = 0.40 if head else 0
    if head:
        _rect(sl, x, y, w, hh, th.main, name='列表标题条')
        _txt(sl, head, x + 0.14, y, w - 0.28, hh, T.FS['head'], '#FFFFFF', True, 'left')
    items = b.get('items', [])
    n = max(len(items), 1)
    rh = (h - hh) / n
    for i, it in enumerate(items):
        iy = y + hh + i * rh
        T.circle(sl, x + 0.06, iy + rh / 2 - 0.14, 0.28, th.main)
        _txt(sl, str(i + 1), x + 0.06, iy + rh / 2 - 0.14, 0.28, 0.28,
             12, '#FFFFFF', True, 'center')
        parts = T.highlight_parts(it.get('text', ''), it.get('highlights', []),
                                  th.ink, th.accent)
        T.rich_line(sl, parts, x + 0.46, iy + 0.02, w - 0.52, rh - 0.02,
                    T.FS['small'] + 0.5, th.ink, False, 'left')
        if i < n - 1:
            T.dashed_h(sl, x + 0.46, iy + rh - 0.01, w - 0.52, th.line)


def b_tag_rows(sl, b, x, y, w, h, th, base):
    """左竖条词组 + 说明（素材 13「分散 / 异质 / 随机 / 受限」）。"""
    items = b.get('items', [])
    n = max(len(items), 1)
    rh = h / n
    for i, it in enumerate(items):
        iy = y + i * rh
        _rect(sl, x, iy + 0.05, 0.055, rh - 0.10, th.main, name='词竖条')
        _txt(sl, it.get('tag', ''), x + 0.16, iy, 1.30, rh, 15, th.main, True, 'left')
        _txt(sl, it.get('text', ''), x + 1.56, iy, w - 1.62, rh,
             T.FS['small'], th.ink, False, 'left')
        if i < n - 1:
            T.dashed_h(sl, x, iy + rh - 0.01, w, th.line)


def b_paper_card(sl, b, x, y, w, h, th, base):
    """论文首页裁片 + 期刊/类型/作者/单位/DOI 标签条（素材 13「论文概览」）。"""
    lw = w * b.get('fig_w', 0.46)
    _rect(sl, x, y, lw, h, '#FFFFFF', th.line, name='论文图框')
    _pic(sl, _resolve(b.get('file', ''), base), x + 0.04, y + 0.04,
         lw - 0.08, h - 0.08, b.get('fit', 'smart'))
    rx, rw = x + lw + 0.12, w - lw - 0.12
    head = b.get('head', '')
    hh = 0.40 if head else 0
    if head:
        _rect(sl, rx, y, rw, hh, th.main, name='信息卡标题条')
        _txt(sl, head, rx, y, rw, hh, T.FS['head'], '#FFFFFF', True, 'center')
    fields = b.get('fields', [])
    n = max(len(fields), 1)
    fh = (h - hh) / n
    for i, f in enumerate(fields):
        fy = y + hh + i * fh
        _rect(sl, rx, fy + 0.05, 0.86, fh - 0.10, th.main, name='字段标签')
        _txt(sl, f.get('label', ''), rx, fy + 0.05, 0.86, fh - 0.10,
             12, '#FFFFFF', True, 'center')
        _txt(sl, f.get('value', ''), rx + 0.98, fy, rw - 1.02, fh,
             T.FS['small'], th.ink, False, 'left')
        if i < n - 1:
            T.dashed_h(sl, rx, fy + fh - 0.01, rw, th.line)


def b_split_dense(sl, b, x, y, w, h, th, base):
    """左文右图：左侧深蓝标题条 + 要点，右侧大图 + 图注条（素材 12/13 主版式）。"""
    lw = w * b.get('text_w', 0.40)
    _rect(sl, x, y, lw, 0.40, th.main, name='左栏标题条')
    _txt(sl, b.get('head', ''), x + 0.14, y, lw - 0.28, 0.40,
         T.FS['head'], '#FFFFFF', True, 'left')
    _rect(sl, x, y + 0.44, lw, h - 0.44, '#FFFFFF', th.line, name='左栏内容')
    T.bullet_lines(sl, b.get('points', []), x + 0.16, y + 0.54,
                   lw - 0.32, h - 0.64, T.FS['body'], th.ink, '■', 1.26)
    fx, fw = x + lw + 0.10, w - lw - 0.10
    _rect(sl, fx, y, fw, h - 0.30, '#FFFFFF', th.line, name='右栏图框')
    _pic(sl, _resolve(b.get('file', ''), base), fx + 0.04, y + 0.04,
         fw - 0.08, h - 0.38, b.get('fit', 'smart'))
    _rect(sl, fx, y + h - 0.30, fw, 0.30, th.deep, name='图注条')
    _txt(sl, b.get('caption', ''), fx + 0.12, y + h - 0.30, fw - 0.24, 0.30,
         T.FS['caption'], '#FFFFFF', False, 'center')


def b_three_step(sl, b, x, y, w, h, th, base):
    """三步编号块 + 图/说明（素材 12「从单体到城市…本质上三步」）。"""
    items = b.get('items', [])
    n = max(len(items), 1)
    gap = 0.10
    cw = (w - gap * (n - 1)) / n
    for i, it in enumerate(items):
        cx = x + i * (cw + gap)
        _rect(sl, cx, y, cw, 0.44, th.main, name='步骤编号块')
        _txt(sl, f'{i+1:02d}  {it.get("title", "")}', cx + 0.10, y, cw - 0.20,
             0.44, 14, '#FFFFFF', True, 'left')
        _rect(sl, cx, y + 0.48, cw, h - 0.48, '#FFFFFF', th.line)
        if it.get('file'):
            _pic(sl, _resolve(it['file'], base), cx + 0.04, y + 0.52,
                 cw - 0.08, h - 0.94, b.get('fit', 'smart'))
        _txt(sl, it.get('text', ''), cx + 0.10, y + h - 0.40, cw - 0.20, 0.36,
             T.FS['small'], th.ink, False, 'left')


def b_stat_inline(sl, b, x, y, w, h, th, base):
    """行内大数字：无卡片底，仅细分隔线；红色数字 + 单位 + 口径（素材 12/13）。"""
    items = b.get('items', [])
    n = max(len(items), 1)
    cw = w / n
    for i, it in enumerate(items):
        cx = x + i * cw
        parts = [(it.get('value', ''), th.accent, True),
                 ('  ' + it.get('unit', ''), th.main, True)]
        T.rich_line(sl, parts, cx + 0.08, y, cw - 0.16, h * 0.52,
                    T.FS['stat'] - 6, th.main, True, 'left', family='num')
        _txt(sl, it.get('label', ''), cx + 0.08, y + h * 0.50, cw - 0.16,
             h * 0.24, 13, th.ink, True, 'left')
        _txt(sl, it.get('note', ''), cx + 0.08, y + h * 0.74, cw - 0.16,
             h * 0.24, 10.5, th.grey, False, 'left')
        if i < n - 1:
            _rect(sl, cx + cw - 0.006, y + 0.06, 0.012, h - 0.12, th.line)


def b_quote(sl, b, x, y, w, h, th, base):
    """一句加粗说明（素材 13 标题下的解释行），红色关键词染强调色。"""
    parts = T.highlight_parts(b.get('text', ''), b.get('highlights', []),
                              th.ink, th.accent)
    _rect(sl, x, y, 0.055, h, th.main)
    T.rich_line(sl, parts, x + 0.18, y, w - 0.22, h, 16, th.ink, True, 'left')


# ---------------------------------------------------------------- 主流程
PP_ALIGN_CENTER = __import__('pptx.enum.text', fromlist=['PP_ALIGN']).PP_ALIGN.CENTER


def build(content, output, base):
    T.configure_fonts(content.get('fonts'))
    th = T.get(content.get('theme'))
    meta = dict(content.get('meta', {}))
    # v3.5：meta.image_fit 作为全局默认贴图模式注入每个未显式指定 fit 的块，
    # 单个块自带 fit 时以块为准；默认 smart（比例自适应，不拉伸、不留白）。
    fit_default = meta.get('image_fit', 'smart')
    for spec in content.get('slides', []) or []:
        for b in spec.get('blocks', []) or []:
            if isinstance(b, dict) and 'fit' not in b:
                b['fit'] = fit_default
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(T.SLIDE_W), Inches(T.SLIDE_H)
    prs.core_properties.title = content.get('title', '')
    for i, spec in enumerate(content.get('slides', [])):
        sl = prs.slides.add_slide(prs.slide_layouts[6])
        kind = spec.get('type', 'content')
        if kind == 'cover':
            render_cover(sl, spec, th, meta, base)
        elif kind == 'toc':
            render_toc(sl, spec, th, meta, base)
        elif kind == 'chapter':
            render_chapter(sl, spec, th, meta, base, i + 1)
        elif kind == 'end':
            render_end(sl, spec, th, meta, base)
        else:
            render_content(sl, spec, th, meta, base, i + 1)
    out = Path(output)
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))
    # v3.3：字体强制嵌入是生成流程的一部分，不再是可选的「另存一份」。
    # 主 PPTX 自带 EOT 字体部件 + embedTrueTypeFonts="1"，没装字体的电脑直接能看。
    import embed_fonts
    embed_fonts.embed_inplace(out)
    print(f'Built {len(prs.slides)} pages -> {out}  theme={th.key} ({th.name})'
          '  [fonts EMBEDDED]')
    for w in WARN:
        print('  !', w)
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--content', required=True)
    ap.add_argument('--output', required=True)
    a = ap.parse_args()
    cpath = Path(a.content).resolve()
    content = json.loads(cpath.read_text(encoding='utf-8-sig'))
    build(content, a.output, cpath.parent)


if __name__ == '__main__':
    main()
