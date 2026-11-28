# -*- coding: utf-8 -*-
"""把 assets/fonts/ 的字体**强制嵌入** PPTX，让没装字体的电脑也能正确显示。

用法：
    python embed_fonts.py --input out/slides.pptx --check        # 只检查
    python embed_fonts.py --input in.pptx --output out.pptx      # 显式输出
    # 生成器 build() 会默认调用 embed_inplace()，主 PPTX 自带字体，无需单独跑

为什么之前「嵌了等于没嵌」——三个必须同时满足的条件：
  1. `ppt/fonts/*.fntdata` 里必须是 **EOT 容器**（EMBEDDEDFONT 头 + 原始字体数据），
     不是原始 TTF/OTF 字节。原始 TTF 会被 PowerPoint / LibreOffice 静默忽略。
  2. `ppt/presentation.xml` 根元素必须带 **`embedTrueTypeFonts="1"`**；
     缺它，读取方根本不去读 `p:embeddedFontLst`。
  3. `p:font typeface`、字体 name 表 family、EOT 头 FamilyName 三者必须一致。

另外微软官方 KB 908475：Office 的「嵌入字体」只嵌 **.ttf（TrueType/glyf 轮廓）**，
Adobe OpenType/CFF（.otf）会被跳过。思源宋体 CN Heavy 官方版是 OTF/CFF，因此
包里另带一份 **轮廓转为 glyf 的 TTF 版（同名）** 专供嵌入；官方 OTF 原版仍保留供本机安装。

包内改动：
  · ppt/fonts/fontN.fntdata            EOT 数据
  · ppt/presentation.xml               embedTrueTypeFonts="1" + p:embeddedFontLst
  · ppt/_rels/presentation.xml.rels    font 关系
  · [Content_Types].xml                fntdata -> application/x-fontdata
  · ppt/theme/themeN.xml               major/minor 字体方案同步为内置字体
"""
import argparse
import os
import re
import sys
import zipfile
from pathlib import Path

from io import BytesIO

from lxml import etree
from fontTools.ttLib import TTFont

import eot as eotlib

S = Path(__file__).resolve().parents[1]
FONTS = S / 'assets' / 'fonts'
EMBED_DIR = FONTS / 'embed'

P_NS = 'http://schemas.openxmlformats.org/presentationml/2006/main'
R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PR_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'
CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types'
A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main'
FONT_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/font'
FNTDATA_CT = 'application/x-fontdata'

# 文件名 -> (family, variant)。family 必须与 premium_theme 写入 XML 的 typeface 完全一致。
# embed/ 下是 TTF（glyf）版本，专供 PowerPoint/WPS 嵌入；根目录是官方原版供本机安装。
FONT_MAP = {
    'SourceHanSerifCN-Heavy.ttf': ('Source Han Serif CN Heavy', 'regular'),  # 正文：思源宋体 CN Heavy
    'TencentSansW7.ttf':          ('TencentSans W7',            'regular'),  # 标题：腾讯体 W7
}
BUNDLED = {v[0] for v in FONT_MAP.values()}
DISPLAY_FONT = 'TencentSans W7'
BODY_FONT = 'Source Han Serif CN Heavy'


def q(ns, tag):
    return '{%s}%s' % (ns, tag)


def _font_path(name):
    p = EMBED_DIR / name
    if not p.exists():
        p = FONTS / name
    if not p.exists():
        raise FileNotFoundError(f'缺字体文件：{EMBED_DIR / name}')
    return p


def eot_info(path):
    """自检：确认 fntdata 是合法 EOT 且 FamilyName 与 typeface 一致。"""
    with zipfile.ZipFile(path) as z:
        names = [n for n in z.namelist()
                 if n.startswith('ppt/fonts/') and n.endswith('.fntdata')]
        infos = []
        for n in names:
            info = eotlib.eot_info(z.read(n))
            info['part'] = n
            infos.append(info)
    return infos


def check(path):
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        parts = [n for n in names if n.startswith('ppt/fonts/') and n.endswith('.fntdata')]
        pres_xml = z.read('ppt/presentation.xml').decode('utf-8')
        embed_flag = 'embedTrueTypeFonts="1"' in pres_xml
        fams = re.findall(r'typeface="([^"]+)"', pres_xml)
        embedded = [f for f in fams if f in BUNDLED]

        runs = []
        for n in names:
            if n.startswith('ppt/slides/slide') and n.endswith('.xml'):
                runs += re.findall(r'typeface="([^"]+)"', z.read(n).decode('utf-8'))
        plain = sorted({r for r in runs if r in ('微软雅黑', 'Arial', 'Calibri', '宋体', '等线')})

        print(f'字体部件 {len(parts)} 个：', parts)
        eot_ok, names_ok, outlines = True, True, []
        for p in parts:
            blob = z.read(p)
            info = eotlib.eot_info(blob)
            eot_ok = eot_ok and info['valid']
            try:
                raw = eotlib.extract_font(blob)
                ft = TTFont(BytesIO(raw), lazy=True)
                fam = None
                for r in ft['name'].names:
                    if (r.nameID == 1 and r.platformID == 3 and r.langID == 0x409):
                        fam = r.toUnicode()
                        break
                is_ttf = ('glyf' in ft and 'loca' in ft and 'CFF ' not in ft)
                outlines.append(is_ttf)
                hit = fam in BUNDLED
                names_ok = names_ok and hit
                print(f'  {p}: EOT {info["Version"]} Flags={info["Flags"]} '
                      f'解出字体 {len(raw)/1024/1024:.1f}MB '
                      f'轮廓={"TTF/glyf" if is_ttf else "CFF/OTF"} '
                      f'family={fam!r} 与typeface匹配={hit}')
            except Exception as ex:
                eot_ok = False
                print(f'  {p}: 解包失败 {ex}')
        print('embedTrueTypeFonts="1"：', 'YES' if embed_flag else 'NO  ← 嵌入会被忽略')
        print('注册的内置字体族：', sorted(set(embedded)))
        print('朴素字体残留：', plain or '无')
        print('全部为 TTF 轮廓（PowerPoint 只嵌 .ttf）：', all(outlines) if outlines else 'NO')
        ok = (len(parts) >= 2 and len(set(embedded)) >= 2 and embed_flag
              and eot_ok and names_ok and all(outlines) and not plain)
        print('结论：', 'PASS' if ok else 'FAIL')
        return ok


def _patch(buf, font_map):
    """把字体部件、关系、声明、主题方案写进内存里的 pptx 部件字典（幂等）。"""
    # 0) 幂等：清掉上一次嵌入留下的部件与关系，避免重复运行后包里堆多份字体
    for n in list(buf):
        if n.startswith('ppt/fonts/') and n.endswith('.fntdata'):
            del buf[n]
    # 1) Content_Types
    ct = etree.fromstring(buf['[Content_Types].xml'])
    if not any(d.get('Extension') == 'fntdata' for d in ct.findall(q(CT_NS, 'Default'))):
        etree.SubElement(ct, q(CT_NS, 'Default'),
                         Extension='fntdata', ContentType=FNTDATA_CT)
    buf['[Content_Types].xml'] = etree.tostring(ct, xml_declaration=True,
                                                encoding='UTF-8', standalone=True)

    # 2) presentation.xml.rels：追加 font 关系
    rel_path = 'ppt/_rels/presentation.xml.rels'
    rels = etree.fromstring(buf[rel_path])
    for r in list(rels):
        if r.get('Type') == FONT_REL:
            rels.remove(r)
    used = {r.get('Id') for r in rels}
    idx = 1

    def new_id():
        nonlocal idx
        while f'rIdFont{idx}' in used:
            idx += 1
        rid = f'rIdFont{idx}'
        used.add(rid)
        idx += 1
        return rid

    by_family = {}
    for i, (name, (fam, variant)) in enumerate(font_map.items(), 1):
        raw = _font_path(name).read_bytes()
        blob, _, _ = eotlib.make_eot(raw, family_override=fam)
        part = f'ppt/fonts/font{i}.fntdata'
        buf[part] = blob
        rid = new_id()
        etree.SubElement(rels, q(PR_NS, 'Relationship'), Id=rid,
                         Type=FONT_REL, Target=f'fonts/font{i}.fntdata')
        by_family.setdefault(fam, {})[variant] = rid
    buf[rel_path] = etree.tostring(rels, xml_declaration=True,
                                   encoding='UTF-8', standalone=True)

    # 3) presentation.xml：embedTrueTypeFonts="1" + p:embeddedFontLst
    pres = etree.fromstring(buf['ppt/presentation.xml'])
    pres.set('embedTrueTypeFonts', '1')
    # 0 = 嵌入完整字库（收件人可继续编辑任意字），不按用字子集化
    pres.set('saveSubsetFonts', '0')
    for old in pres.findall(q(P_NS, 'embeddedFontLst')):
        pres.remove(old)
    lst = etree.Element(q(P_NS, 'embeddedFontLst'))
    for fam, variants in by_family.items():
        ef = etree.SubElement(lst, q(P_NS, 'embeddedFont'))
        etree.SubElement(ef, q(P_NS, 'font'),
                         typeface=fam, pitchFamily='34', charset='0')
        for variant in ('regular', 'bold', 'italic', 'boldItalic'):
            if variant in variants:
                etree.SubElement(ef, q(P_NS, variant),
                                 **{q(R_NS, 'id'): variants[variant]})
    later = {'custShowLst', 'photoAlbum', 'custDataLst', 'kinsoku',
             'defaultTextStyle', 'modifyVerifier', 'extLst'}
    pos = len(pres)
    for i, ch in enumerate(pres):
        if etree.QName(ch).localname in later:
            pos = i
            break
    pres.insert(pos, lst)
    buf['ppt/presentation.xml'] = etree.tostring(pres, xml_declaration=True,
                                                 encoding='UTF-8', standalone=True)

    # 4) 主题字体方案：避免占位符 / 新增文本框回退到 Arial / Calibri
    for n in list(buf):
        if not (n.startswith('ppt/theme/') and n.endswith('.xml')):
            continue
        root = etree.fromstring(buf[n])
        for fs in root.iter(q(A_NS, 'fontScheme')):
            for tag, fam in (('majorFont', DISPLAY_FONT), ('minorFont', BODY_FONT)):
                el = fs.find(q(A_NS, tag))
                if el is None:
                    continue
                for sub in ('latin', 'ea', 'cs'):
                    e = el.find(q(A_NS, sub))
                    if e is not None:
                        e.set('typeface', fam)
        buf[n] = etree.tostring(root, xml_declaration=True,
                                encoding='UTF-8', standalone=True)
    return buf


def _rewrite(src, dst):
    with zipfile.ZipFile(src) as zin:
        buf = {n: zin.read(n) for n in zin.namelist()}
    buf = _patch(buf, FONT_MAP)
    out = Path(dst)
    out.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as zout:
        for n, data in buf.items():
            zout.writestr(n, data)
    return out


def embed_inplace(path):
    """生成流程用：原地强制嵌入（写临时文件再原子替换）。"""
    p = Path(path)
    tmp = p.with_suffix('.pptx.embedding.tmp')
    _rewrite(p, tmp)
    os.replace(tmp, p)
    return p


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--input', required=True)
    ap.add_argument('--output')
    ap.add_argument('--check', action='store_true')
    ap.add_argument('--force', action='store_true', help='等价于 --output == --input 的原地嵌入')
    a = ap.parse_args()
    if a.check:
        sys.exit(0 if check(a.input) else 1)
    if a.force:
        embed_inplace(a.input)
        print(f'已强制嵌入 -> {a.input}')
        sys.exit(0 if check(a.input) else 1)
    if not a.output:
        print('需要 --output 或 --force', file=sys.stderr)
        sys.exit(1)
    _rewrite(a.input, a.output)
    print(f'已嵌入 {len(FONT_MAP)} 个 EOT 字体部件 -> {a.output}')
    sys.exit(0 if check(a.output) else 1)


if __name__ == '__main__':
    main()
