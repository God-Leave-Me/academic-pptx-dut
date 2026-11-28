# -*- coding: utf-8 -*-
"""把 CFF/OpenType (.otf) 字体转成 TrueType 轮廓 (.ttf)，**字形与字名都不改**。

为什么需要：微软官方 KB 908475 —— Office 的「嵌入字体」只嵌 .ttf（TrueType/glyf
轮廓），Adobe OpenType/CFF（.otf）会被跳过。思源宋体 CN Heavy 官方版是 CFF，
直接嵌进去 PowerPoint 可能静默忽略。转换轮廓格式后：
  · glyph 形状不变（三次贝塞尔 → 二次贝塞尔近似，max_err=1 unit）
  · name 表原样保留：`Source Han Serif CN Heavy` / `思源宋体 CN Heavy`
  · cmap / GPOS / GSUB / hmtx / OS/2 等表原样保留
  · OS/2.fsType 保持 0（允许嵌入）

用法（日常不需要跑，assets/fonts/embed/ 已带生成好的文件）：
    python otf2ttf.py ../assets/fonts/SourceHanSerifCN-Heavy.otf \
                      ../assets/fonts/embed/SourceHanSerifCN-Heavy.ttf
"""
import sys
from fontTools.ttLib import TTFont, newTable
from fontTools.pens.ttGlyphPen import TTGlyphPen
from fontTools.pens.cu2quPen import Cu2QuPen


def convert(src, dst, max_err=1.0):
    f = TTFont(src)
    if 'glyf' in f:
        raise SystemExit('输入已是 TrueType 轮廓，无需转换')
    glyph_set = f.getGlyphSet()
    order = f.getGlyphOrder()

    glyf = newTable('glyf')
    glyf.glyphOrder = list(order)
    glyf.glyphs = {}
    for i, name in enumerate(order):
        pen = TTGlyphPen(glyph_set)
        glyph_set[name].draw(Cu2QuPen(pen, max_err=max_err, reverse_direction=True))
        glyf.glyphs[name] = pen.glyph()
        if (i + 1) % 5000 == 0:
            print(f'  {i+1}/{len(order)} glyphs', file=sys.stderr)
    f['glyf'] = glyf
    # 关键：fontTools 的 glyf.compile 只在 ttFont 已有 loca 表时才写入位置表；
    # 少了这一步会静默产出一个「没有 loca 的 TTF」，fontconfig / PIL / Office 都打不开。
    f['loca'] = newTable('loca')

    maxp = newTable('maxp')
    maxp.tableVersion = 0x00010000
    maxp.numGlyphs = len(order)
    # 余下字段由 fontTools 在 compile 时按 glyf 重算；先给安全占位
    for k, v in dict(maxPoints=0, maxContours=0, maxCompositePoints=0,
                     maxCompositeContours=0, maxZones=2, maxTwilightPoints=0,
                     maxStorage=0, maxFunctionDefs=0, maxInstructionDefs=0,
                     maxStackElements=0, maxSizeOfInstructions=0,
                     maxComponentElements=0, maxComponentDepth=0).items():
        setattr(maxp, k, v)
    f['maxp'] = maxp

    for tag in ('CFF ', 'CFF2', 'VORG', 'DSIG'):
        if tag in f:
            del f[tag]
    f.sfntVersion = '\x00\x01\x00\x00'
    # 让 glyf 决定 loca 用 short 还是 long
    f['head'].indexToLocFormat = 0
    f.save(dst)
    print(f'converted -> {dst}  ({len(order)} glyphs)')


if __name__ == '__main__':
    if len(sys.argv) != 3:
        print(__doc__)
        raise SystemExit(2)
    convert(sys.argv[1], sys.argv[2])
