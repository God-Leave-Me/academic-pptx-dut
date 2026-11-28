# -*- coding: utf-8 -*-
"""高密度学术汇报档位：配色方案 / 字号阶梯 / 直角绘制原语（v3.0）。

v3.0 变更（用户第二批素材 + 反馈）：
- 默认配色改为大连理工大学「大工蓝」；所有配色改为中性色名，不再绑定任何学校。
- 去掉圆角（rect 强制 RECTANGLE）、收紧栅格与留白，向「原 skill 蓝白信息图 + 新素材高密度排布」靠拢。
- 新增顶部判断句横条、页脚机构名/页码/章节标签、虚线分隔、红色结论条。

校色依据：大连理工大学校徽标准色 C90 M45 Y0 K0（「大工蓝」）[见 CHANGELOG]；
屏幕显示取近似 #0B4FA2，与原 skill 蓝白主色及第二批样本一致，印刷请以官方 CMYK 为准。
"""
from dataclasses import dataclass

from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt

SLIDE_W, SLIDE_H = 13.333333, 7.5

# ---------- 高密度栅格（单位 in）：比 v2.1 压缩 30% 留白 ----------
MARGIN = 0.42
JUDGE_Y, JUDGE_H = 0.06, 0.56          # 顶部判断句横条（可选，素材 12/13 的核心件）
NAV_Y, NAV_H = 0.16, 0.36
TITLE_Y, TITLE_H = 0.60, 0.74
BODY_Y, BODY_BOTTOM = 1.40, 6.80
CONC_Y, CONC_H = 6.84, 0.40
FOOTER_Y, FOOTER_H = 7.21, 0.17       # 左下机构名 / 页码 / 右下章节标签
FOOT_Y, FOOT_H = 7.40, 0.10           # 底部主色细条
LOGO_R, LOGO_X, LOGO_Y = 0.40, 12.90, 0.14

# ---------- 字号阶梯（pt）：正文比默认蓝白小一档，靠密度与深色条分层 ----------
FS = {
    'cover': 34, 'cover_sub': 15, 'cover_en': 12.5, 'kicker': 12,
    'judge': 18, 'toc_word': 30, 'toc_n': 20, 'toc_title': 18, 'toc_desc': 12,
    'chapter_n': 76, 'chapter_title': 29, 'chapter_desc': 14,
    'nav': 12, 'title': 24, 'title_sub': 12,
    'head': 15, 'body': 13.5, 'small': 12, 'caption': 11,
    'stat': 38, 'stat_unit': 15, 'stat_label': 13, 'stat_note': 11.5,
    'conclusion': 15, 'tag': 11, 'footer': 10.5,
}

# ---------- 内置字体（v3.2）----------
# 用户指定：正文 = 思源宋体 CN Heavy（Source Han Serif CN Heavy，OFL）；
#           标题 = 腾讯体 W7（TencentSans W7，腾讯品牌字体，非商业展示用）。
# 两款都用**官方原版文件原样嵌入**，不子集化、不改名：既保留官方字名（符合
# Source Han OFL 保留字名规则），也保证 PowerPoint / WPS 按名字匹配到嵌入字体。
BODY_FONT = ('Source Han Serif CN Heavy', 'Source Han Serif CN Heavy')
DISPLAY_FONT = ('TencentSans W7', 'TencentSans W7')
FONTS = {
    'display': DISPLAY_FONT,   # 封面题、判断句、目录大标题、页标题、章节名、结论条
    'serif':   DISPLAY_FONT,   # 兼容旧调用
    'num':     DISPLAY_FONT,   # 大数字 / 编号 / 英文 kicker（带 1.5pt 字距）
    'body':    BODY_FONT,      # 正文、表格、图注、页脚、导航、说明
    'sans':    BODY_FONT,      # 兼容旧调用
}
DEFAULT_FAMILY = 'body'


def configure_fonts(spec):
    """由 content.json 顶层 fonts 覆盖两族，例如：
    {"fonts": {"display": "TencentSans W7", "body": "Source Han Serif CN Heavy"}}
    未指定时用上面的内置默认值。"""
    if not isinstance(spec, dict):
        return
    d = str(spec.get('display') or '').strip()
    b = str(spec.get('body') or '').strip()
    if d:
        for k in ('display', 'serif', 'num'):
            FONTS[k] = (d, d)
    if b:
        for k in ('body', 'sans'):
            FONTS[k] = (b, b)

# 官方校徽与横版标识（来源：dlut.edu.cn 学校 VI 页面，著作权归学校所有）
DUT_ASSETS = {
    'emblem':  '@/dut/dut-emblem-vector.png',
    'emblem_white': '@/dut/dut-emblem-vector-white.png',
    'lockup':  '@/dut/dut-lockup-blue.png',
    'lockup_white': '@/dut/dut-lockup-white.png',
}


@dataclass(frozen=True)
class Theme:
    key: str
    name: str
    main: str
    deep: str
    pale: str
    card: str
    accent: str          # 强调色：关键词 / 核心观点条 / 大数字
    ink: str
    line: str = '#D8DFE8'
    grey: str = '#667085'


# 8 套配色方案：中性色名，不绑定学校。默认 dut-blue；party-red 供党团/团员答辩。
THEMES = {
    'dut-blue': Theme('dut-blue', '大工蓝（默认）', '#0B4FA2', '#07346F',
                      '#F5F8FD', '#E4EDF9', '#C8102E', '#16233A'),
    'bluewhite': Theme('bluewhite', '蓝白（原技能）', '#073DA5', '#052C7A',
                       '#FFFFFF', '#EAF0FC', '#DE1515', '#111722'),
    'navy': Theme('navy', '深蓝', '#1D3E7A', '#162F5E',
                  '#F2F5FA', '#E3EAF5', '#B4472E', '#1B2432'),
    'wine': Theme('wine', '酒红', '#7A1D23', '#5C1218',
                  '#FBF7F1', '#F3E9DC', '#C8A45C', '#2B2320'),
    'purple': Theme('purple', '紫', '#5B1173', '#3D0B52',
                    '#FAF6FC', '#E8D8F0', '#8E44AD', '#241A2E'),
    'teal-gold': Theme('teal-gold', '藏青金', '#17475F', '#103546',
                       '#F2F6F8', '#DDE9EE', '#C79A2E', '#16232B'),
    'key-blue': Theme('key-blue', '亮蓝', '#0B4EA2', '#002B5C',
                      '#F2F6FC', '#DCE8F8', '#0B4EA2', '#1A2436'),
    # v3.4 新增：党团主题（优秀团员答辩 / 党团日活动 / 推优评议）。
    # 正红不刺眼、暖白底压住火气，accent 用更深的红保证结论条白字可读。
    'party-red': Theme('party-red', '党团红', '#C8102E', '#8A0B1E',
                       '#FDF8F5', '#F7E9E5', '#A50F26', '#2B1A1C',
                       line='#E9D5CE', grey='#6E5A5C'),
}

# 旧版学校名 key 的兼容别名（不再出现在文档与 UI 里，仅防止旧稿报错）
ALIASES = {
    'hlg-wine': 'wine', 'thu-purple': 'purple', 'tj-navy': 'navy',
    'nature-teal': 'teal-gold',
}

DEFAULT_THEME = 'dut-blue'

# 布局结构档位（供用户决策，见 references/excellent-samples.md 一·C）
LAYOUT_PROFILES = {
    'dense': '高密度经典：顶部判断句 + 深蓝标题条 + 编号列表 + 大图 + 底部结论条 + 页脚（默认）',
    'mosaic': '信息图拼版：原 skill 的 info_mosaic / info_split / info_big 页型（走 dense_deck.py）',
    'cards': '章节直卡：直角编号卡 + 表格 + 图表，块数少但每块内信息更满',
}
DEFAULT_LAYOUT = 'dense'


def get(key):
    key = ALIASES.get(key, key)
    return THEMES.get(key or DEFAULT_THEME, THEMES[DEFAULT_THEME])


def rgb(hex_str):
    h = hex_str.lstrip('#')
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def mix(a, b, t=0.5):
    """两色线性插值。"""
    ha, hb = a.lstrip('#'), b.lstrip('#')
    ca = [int(ha[i:i + 2], 16) for i in (0, 2, 4)]
    cb = [int(hb[i:i + 2], 16) for i in (0, 2, 4)]
    return '#%02X%02X%02X' % tuple(round(x + (y - x) * t) for x, y in zip(ca, cb))


def font(run, size, color, bold=False, italic=False, family='sans'):
    """写入内置专属字体。family 见 FONTS；num 家族额外加 1.5pt 字距。"""
    latin, ea_name = FONTS.get(family, FONTS[DEFAULT_FAMILY])
    f = run.font
    f.name = latin
    f.size = Pt(size)
    f.bold = bold
    f.italic = italic
    f.color.rgb = rgb(color) if isinstance(color, str) else color
    rPr = run._r.get_or_add_rPr()
    # PowerPoint 按 lang 决定中文断行规则；不写 zh-CN 时标点会被挤到行首。
    rPr.set('lang', 'zh-CN')
    if family == 'num':
        rPr.set('spc', '150')          # 1.5 pt 字距，英文/数字更有设计感
    from pptx.oxml.ns import qn
    from lxml import etree
    ea = rPr.find(qn('a:ea'))
    if ea is None:
        ea = etree.SubElement(rPr, qn('a:ea'))
    ea.set('typeface', ea_name)
    # 同步 latin / cs，避免 PowerPoint 用主题字体覆盖
    for tag in ('a:latin', 'a:cs'):
        el = rPr.find(qn(tag))
        if el is None:
            el = etree.SubElement(rPr, qn(tag))
        el.set('typeface', latin)


def rect(slide, x, y, w, h, fill=None, line=None, line_w=0.8, radius=False, name=None):
    """v3.0：强制直角。radius 参数保留仅为兼容旧调用，一律忽略。"""
    shp = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill:
        shp.fill.solid()
        shp.fill.fore_color.rgb = rgb(fill)
    else:
        shp.fill.background()
    if line:
        shp.line.color.rgb = rgb(line)
        shp.line.width = Pt(line_w)
    else:
        shp.line.fill.background()
    if name:
        shp.name = name
    return shp


def text(slide, s, x, y, w, h, size, color, bold=False,
         align='left', anchor='middle', spacing=1.12, name=None, italic=False,
         family='sans'):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Inches(0.02)
    tf.margin_top = tf.margin_bottom = Inches(0.01)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE if anchor == 'middle' else MSO_ANCHOR.TOP
    for i, ln in enumerate(str(s).split('\n')):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = {'left': PP_ALIGN.LEFT, 'center': PP_ALIGN.CENTER,
                       'right': PP_ALIGN.RIGHT}[align]
        p.line_spacing = spacing
        p.space_after = Pt(0)
        r = p.add_run()
        r.text = ln
        font(r, size, color, bold, italic, family)
    if name:
        tb.name = name
    return tb


def rich_line(slide, parts, x, y, w, h, size, color, bold=False,
              align='left', anchor='middle', name=None, family='sans'):
    """一行多色：parts = [(文字, 颜色或 None, 加粗或 None), ...]。用于红色关键词。"""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Inches(0.02)
    tf.margin_top = tf.margin_bottom = Inches(0.01)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE if anchor == 'middle' else MSO_ANCHOR.TOP
    p = tf.paragraphs[0]
    p.alignment = {'left': PP_ALIGN.LEFT, 'center': PP_ALIGN.CENTER,
                   'right': PP_ALIGN.RIGHT}[align]
    p.line_spacing = 1.10
    for t, c, b in parts:
        r = p.add_run()
        r.text = t
        font(r, size, c or color, bold if b is None else b, family=family)
    if name:
        tb.name = name
    return tb


def highlight_parts(s, highlights, base_color, accent):
    """把正文按 highlights 切成多段，命中词染强调色。"""
    if not highlights:
        return [(s, base_color, None)]
    out, rest = [], str(s)
    for kw in highlights:
        i = rest.find(kw)
        if i < 0:
            continue
        if i:
            out.append((rest[:i], base_color, None))
        out.append((kw, accent, True))
        rest = rest[i + len(kw):]
    if rest:
        out.append((rest, base_color, None))
    return out or [(s, base_color, None)]


def dashed_h(slide, x, y, w, color, seg=0.09, gap=0.05):
    """虚线分隔（素材 12/13 的编号列表行间线），用短实线段拼，不用连接线。"""
    cur = x
    while cur < x + w - 0.01:
        rect(slide, cur, y, min(seg, x + w - cur), 0.012, color)
        cur += seg + gap


def chevron(slide, x, y, w, h, fill, first=False, last=False):
    shp = slide.shapes.add_shape(
        MSO_SHAPE.CHEVRON if not first else MSO_SHAPE.PENTAGON,
        Inches(x), Inches(y), Inches(w), Inches(h))
    shp.fill.solid()
    shp.fill.fore_color.rgb = rgb(fill)
    shp.line.fill.background()
    shp.name = '流程段'
    return shp


def circle(slide, x, y, d, fill=None, line=None, line_w=1.0):
    shp = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(d), Inches(d))
    if fill:
        shp.fill.solid()
        shp.fill.fore_color.rgb = rgb(fill)
    else:
        shp.fill.background()
    if line:
        shp.line.color.rgb = rgb(line)
        shp.line.width = Pt(line_w)
    else:
        shp.line.fill.background()
    return shp


def bullet_lines(slide, items, x, y, w, h, size, color, marker='●', gap=1.24, family='sans'):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Inches(0.02)
    tf.margin_top = tf.margin_bottom = 0
    for i, it in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.line_spacing = gap
        p.space_after = Pt(1)
        r0 = p.add_run()
        r0.text = marker + '  '
        font(r0, size - 1, color, True, family=family)
        r = p.add_run()
        r.text = str(it)
        font(r, size, color, family=family)
    return tb


def logo_placeholder(slide, th, label='占位', x=LOGO_X, y=LOGO_Y, d=LOGO_R):
    """几何占位：双环 + 「占位」。不冒充任何单位标识（用户未提供校徽时）。"""
    circle(slide, x, y, d, fill='#FFFFFF', line=th.main, line_w=1.6)
    circle(slide, x + 0.06, y + 0.06, d - 0.12, fill=None, line=th.main, line_w=0.8)
    text(slide, label[:2], x - 0.04, y + 0.01, d + 0.08, d - 0.02,
         12, th.main, True, 'center', 'middle', name='校徽占位')
    return None



def rotated_label(slide, s, x, y, w, h, size, color, family='num'):
    """竖排英文标签（目录右缘 / 封面侧边），270° 旋转。"""
    tb = text(slide, s, x, y, w, h, size, color, True, 'center', 'middle',
              name='竖排标签', family=family)
    tb.rotation = 270
    return tb


def ghost_num(slide, s, x, y, w, h, size, color, family='num'):
    """超大浅色幽灵数字，做版面层次而非留白。"""
    return text(slide, s, x, y, w, h, size, color, True, 'right', 'middle',
                name='幽灵数字', family=family)

def footer_bar(slide, th):
    rect(slide, 0, FOOT_Y, SLIDE_W, FOOT_H, th.main, name='底部主色细条')


def footer_text(slide, th, org, page_no, section):
    """页脚：左下机构名 / 页码，右下章节标签（素材 12/13 的固定件）。"""
    text(slide, org or '', MARGIN, FOOTER_Y, 5.4, FOOTER_H,
         FS['footer'], th.grey, False, 'left', name='页脚机构')
    text(slide, str(page_no), 6.0, FOOTER_Y, 0.9, FOOTER_H,
         FS['footer'] + 1, th.grey, True, 'center', name='页脚页码', family='num')
    if section:
        w = 3.2
        rect(slide, SLIDE_W - MARGIN - w, FOOTER_Y - 0.01, w, FOOTER_H + 0.02,
             th.card, name='章节标签底')
        text(slide, section, SLIDE_W - MARGIN - w, FOOTER_Y - 0.01, w,
             FOOTER_H + 0.02, FS['footer'], th.main, True, 'right', name='章节标签')


def judgement_band(slide, th, spec, section=''):
    """顶部判断句横条：深色细线 + 白底大标题（红色关键词）+ 右上章节标签。"""
    rect(slide, 0, JUDGE_Y, SLIDE_W, 0.055, th.deep, name='判断句顶线')
    rect(slide, 0, JUDGE_Y + 0.055, SLIDE_W, JUDGE_H - 0.055, '#FFFFFF',
         name='判断句底')
    s = spec.get('text', '') if isinstance(spec, dict) else str(spec)
    hl = spec.get('highlights', []) if isinstance(spec, dict) else []
    parts = highlight_parts(s, hl, th.ink, th.accent)
    w = SLIDE_W - 2 * MARGIN - (3.0 if section else 0)
    rich_line(slide, parts, MARGIN, JUDGE_Y + 0.055, w, JUDGE_H - 0.055,
              FS['judge'], th.ink, True, 'left', name='判断句', family='display')
    if section:
        rect(slide, SLIDE_W - MARGIN - 2.9, JUDGE_Y + 0.14, 2.9, 0.30, th.card,
             name='判断句章节底')
        text(slide, section, SLIDE_W - MARGIN - 2.9, JUDGE_Y + 0.14, 2.9, 0.30,
             FS['small'], th.main, True, 'right', name='判断句章节')


def conclusion_bar(slide, th, s, y=CONC_Y, h=CONC_H, tone='red', label=''):
    """底部结论条：红色 = 核心观点 / 研究定位；深蓝 = 一般结论。"""
    if not s:
        return
    fill = th.accent if tone == 'red' else th.deep
    rect(slide, MARGIN, y, SLIDE_W - 2 * MARGIN, h, fill, name='结论通栏')
    lw = 1.55 if label else 0.0
    if label:
        rect(slide, MARGIN + 0.04, y + 0.04, lw, h - 0.08, '#FFFFFF',
             name='结论标签')
        text(slide, label, MARGIN + 0.04, y + 0.04, lw, h - 0.08,
             FS['small'], fill, True, 'center', name='结论标签字')
    text(slide, s, MARGIN + lw + 0.20, y, SLIDE_W - 2 * MARGIN - lw - 0.40, h,
         FS['conclusion'], '#FFFFFF', True, 'left', 'middle', name='结论条', family='serif')
