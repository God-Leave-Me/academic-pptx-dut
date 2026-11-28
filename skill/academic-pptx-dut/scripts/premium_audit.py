# -*- coding: utf-8 -*-
"""高密度学术汇报档位结构体检（v3.6）。

用法：python premium_audit.py content.json out/slides.pptx "稿名"
检查：配色合法 / 布局档位合法 / 无圆角 / 每页深色块与大数字或列表 /
底部细条与页脚 / 判断句横条可选 / 大数字带口径 / 无空图位 / 密度下限 /
原稿图片全量落位（meta.source_images 逐张核对）。
v3.6 四条红线：全量落位 / 零新生成图 / 尺寸正确 / 图文内容对应。
"""
import hashlib
import io
import json
import sys
from pathlib import Path
from PIL import Image

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Emu

sys.path.insert(0, str(Path(__file__).resolve().parent))
import premium_theme as T
from pptx.enum.shapes import MSO_SHAPE_TYPE

BAD_WORDS = ('AI 生成', '此处插入', '待补', 'Lorem',
             '示例数据（未标注）', '已逐字核对')

IMAGE_KEYS = ('file', 'image', 'backdrop', 'logo', 'logo_white', 'lockup')
GEN_KEYS = ('image_prompt', 'prompt', 'generate_image', 'ai_image',
            'generated_image', 'gen_prompt', 'image_gen')


def collect_refs(node, acc):
    """递归收集 content.json 里所有图片引用（含 photo_grid / fig_row / cover）。"""
    if isinstance(node, dict):
        for k, v in node.items():
            if k in IMAGE_KEYS and isinstance(v, str) and v:
                acc.add(v.replace('\\', '/'))
            else:
                collect_refs(v, acc)
    elif isinstance(node, list):
        for v in node:
            collect_refs(v, acc)
    return acc



def check(content_path, pptx_path, name):
    d = json.loads(Path(content_path).read_text(encoding='utf-8-sig'))
    slides = d.get('slides', [])
    prs = Presentation(pptx_path)
    th = T.get(d.get('theme'))
    layout = d.get('layout_profile') or d.get('meta', {}).get('layout_profile') or T.DEFAULT_LAYOUT
    bad = []
    print(f'\n=== {name} · {len(slides)} 页 · 配色={th.key}({th.name}) · 布局={layout} ===')
    print('内置配色：', list(T.THEMES.keys()))
    print('内置布局：', list(T.LAYOUT_PROFILES.keys()))

    raw_theme = d.get('theme')
    if raw_theme and raw_theme not in T.THEMES and raw_theme not in T.ALIASES:
        bad.append(f'未知配色 {raw_theme}，请从内置配色中选')
    if raw_theme in T.ALIASES:
        print(f'  · 配色 {raw_theme} 为旧版别名，已映射到 {T.ALIASES[raw_theme]}（建议改名）')
    if layout not in T.LAYOUT_PROFILES:
        bad.append(f'未知布局档位 {layout}，请从 {list(T.LAYOUT_PROFILES)} 选')
    if len(prs.slides) != len(slides):
        bad.append(f'页数不一致：content {len(slides)} / pptx {len(prs.slides)}')

    nav = d.get('meta', {}).get('nav', [])
    print('导航样式：', d.get('meta', {}).get('nav_style', 'slim'),
          '· 页脚章节标签：', d.get('meta', {}).get('footer_section', False))
    chapters = [s for s in slides if s.get('type') == 'chapter']
    if nav and chapters:
        print('导航项：', nav, ' 章节编号：', [s.get('n') for s in chapters])

    # 内置字体 / 官方校徽检查
    font_names = set()
    for pg in prs.slides:
        for sh in pg.shapes:
            if sh.has_text_frame:
                for para in sh.text_frame.paragraphs:
                    for r in para.runs:
                        if r.font.name:
                            font_names.add(r.font.name)
            if sh.has_table:
                for row in sh.table.rows:
                    for cell in row.cells:
                        for para in cell.text_frame.paragraphs:
                            for r in para.runs:
                                if r.font.name:
                                    font_names.add(r.font.name)
    bundled = {v[0] for v in T.FONTS.values()} | {v[1] for v in T.FONTS.values()}
    plain = sorted(font_names & {'微软雅黑', 'Arial', 'Calibri', '宋体', '等线'})
    print('PPT 内字体族：', sorted(font_names))
    if plain:
        bad.append(f'仍使用朴素字体：{plain}（应全部用内置 DUT 专属字体）')
    if not (font_names & bundled):
        bad.append('未检测到内置专属字体族')
    logo_mode = d.get('meta', {}).get('logo', '官方校徽')
    print('校徽模式：', logo_mode)
    if logo_mode == 'placeholder':
        bad.append('用户要求植入官方校徽，不允许 placeholder 模式')
    pics = sum(1 for pg in prs.slides for sh in pg.shapes
               if sh.shape_type == MSO_SHAPE_TYPE.PICTURE)
    print(f'图片对象 {pics} 个（含每页校徽与配图）')
    if pics < len(slides):
        bad.append(f'图片对象仅 {pics} 个，少于页数 {len(slides)}，怀疑校徽未植入')

    total_shapes = 0
    for i, (s, pg) in enumerate(zip(slides, prs.slides), 1):
        kind = s.get('type', 'content')
        shapes = list(pg.shapes)
        total_shapes += len(shapes)
        # 圆角：v3.0 零容忍
        rounded = [sh for sh in shapes if sh.shape_type == 1
                   and sh.auto_shape_type == MSO_SHAPE.ROUNDED_RECTANGLE]
        if rounded:
            bad.append(f'第{i}页 仍有 {len(rounded)} 个圆角矩形（v3.0 要求全直角）')
        # 底部主色细条
        foot = any(sh.name == '底部主色细条' and Emu(sh.width).inches > 12.5
                   for sh in shapes)
        if not foot:
            bad.append(f'第{i}页 缺底部主色细条')
        # 内容页深色块 / 大数字 / 编号列表
        dark = any(sh.name in ('封面主色块', '目录竖栏', '章节横幅', '封面竖栏',
                               '结束页底', '左侧导航栏', '结论通栏', '封面标题块',
                               '列表标题条', '信息卡标题条', '左栏标题条',
                               '步骤编号块', '判断句顶线')
                   or sh.name in ('大数字卡', '编号卡') for sh in shapes)
        big = any(sh.name in ('大数字', '判断句') for sh in shapes)
        if kind == 'content' and not (dark or big):
            bad.append(f'第{i}页 内容页既无深色块也无大数字/判断句（会退回白底堆框）')
        # 页脚（内容页与章节页必须有）
        if kind in ('content', 'chapter') and not any(sh.name == '页脚机构' for sh in shapes):
            bad.append(f'第{i}页 缺页脚机构名/页码')
        # 密度下限：内容页至少 14 个形状，避免"留白太多、不充实"
        if kind == 'content' and len(shapes) < 14:
            bad.append(f'第{i}页 只有 {len(shapes)} 个形状（<14），信息密度不足')
        # 空图位 / 红线词
        blob = json.dumps(s, ensure_ascii=False)
        for kw in BAD_WORDS:
            if kw in blob:
                bad.append(f'第{i}页 出现红线词：{kw}')
        if any(sh.name == '空图位' for sh in shapes):
            bad.append(f'第{i}页 仍有空图位（未替换素材）')
        # 大数字必须带口径
        for b in s.get('blocks', []):
            if b.get('type') in ('stat_row', 'stat_inline'):
                for it in b.get('items', []):
                    if not it.get('note'):
                        bad.append(f'第{i}页 大数字「{it.get("value")}」缺口径说明')
        # 判断句长度
        j = s.get('judgement')
        if isinstance(j, dict) and len(j.get('text', '')) > 46:
            bad.append(f'第{i}页 判断句 {len(j["text"])} 字 >46')
        if kind == 'content' and len(s.get('title', '')) > 32:
            bad.append(f'第{i}页 页标题 {len(s["title"])} 字 >32')
        if s.get('conclusion') and s.get('conclusion') == s.get('title'):
            bad.append(f'第{i}页 结论条与页标题重复')

    print(f'平均形状数：{total_shapes / max(len(slides), 1):.1f} / 页')

    # ---- v3.5：原稿图片全量落位 ----
    src = d.get('meta', {}).get('source_images') or []
    refs = collect_refs(d, set())
    if src:
        norm = lambda v: str(v).replace('\\', '/').lstrip('./')
        missing = [str(f) for f in src if norm(f) not in {norm(r) for r in refs}]
        used = len(src) - len(missing)
        print(f'原稿图片：清单 {len(src)} 张 / 已引用 {used} 张 / 遗漏 {len(missing)} 张')
        if missing:
            print('  未落位：', missing[:12], '…' if len(missing) > 12 else '')
            bad.append(f'原稿图片未全部落位：漏 {len(missing)} 张（见上方清单）')
    else:
        print('原稿图片：未声明 meta.source_images（本稿无原稿图片清单）')
    img_objs = sum(1 for pg in prs.slides for sh in pg.shapes
                   if sh.shape_type == MSO_SHAPE_TYPE.PICTURE)
    print(f'PPT 图片对象 {img_objs} 个（含每页校徽）')


    # ---- v3.6：四条红线（原稿保真） ----
    meta_all = d.get('meta', {})
    cdir = Path(content_path).resolve().parent
    root = Path(__file__).resolve().parents[1]

    def _asset(v):
        v = str(v).replace('\\', '/')
        if v.startswith('@/'):
            return root / 'assets' / v[2:]
        q = Path(v)
        return q if q.is_absolute() else cdir / q

    def _sha(blob):
        return hashlib.sha1(blob).hexdigest()

    def _norm(v):
        return str(v).replace('\\', '/').lstrip('./')

    src_rows = []
    mf = meta_all.get('source_manifest')
    if mf:
        mp = _asset(mf)
        if mp.is_file():
            src_rows = json.loads(mp.read_text(encoding='utf-8-sig'))
    if not src_rows:
        for f in meta_all.get('source_images', []):
            q = _asset(f)
            if not q.is_file():
                continue
            blob = q.read_bytes()
            with Image.open(io.BytesIO(blob)) as I:
                iw, ih = I.size
            src_rows.append({'file': str(f), 'page': None,
                             'sha1': _sha(blob), 'w': iw, 'h': ih})
    by_sha, by_file = {}, {}
    for r in src_rows:
        r['_norm'] = _norm(r.get('file', ''))
        if not r.get('sha1'):
            q = _asset(r.get('file', ''))
            if q.is_file():
                r['sha1'] = _sha(q.read_bytes())
        if r.get('sha1'):
            by_sha[r['sha1']] = r
        by_file[r['_norm']] = r

    declared = [_norm(v) for v in meta_all.get('declared_assets', [])]
    declared_sha = set()
    for v in declared:
        q = _asset(v)
        if q.is_file():
            declared_sha.add(_sha(q.read_bytes()))

    # 红线 2 + 3：直接读成品 PPTX 里的图片字节
    unknown, distorted, overcrop, tiny = set(), [], [], []
    seen_sha = set()
    for pg in prs.slides:
        for sh in pg.shapes:
            if sh.shape_type != MSO_SHAPE_TYPE.PICTURE:
                continue
            blob = sh.image.blob
            sg = _sha(blob)
            seen_sha.add(sg)
            is_decl = sg in declared_sha
            if sg not in by_sha and not is_decl:
                unknown.add(sg[:12])
            with Image.open(io.BytesIO(blob)) as I:
                iw, ih = I.size
            w, h = Emu(sh.width).inches, Emu(sh.height).inches
            cl = float(sh.crop_left or 0); cr = float(sh.crop_right or 0)
            ct = float(sh.crop_top or 0); cb = float(sh.crop_bottom or 0)
            vis = (iw / max(ih, 1)) * (1 - cl - cr) / max(1 - ct - cb, 0.01)
            frame = w / max(h, 0.01)
            dev = abs(vis / max(frame, 0.01) - 1)
            if dev > 0.02:
                distorted.append((sg[:10], round(dev, 3)))
            if cl + cr + ct + cb > 0.35:
                overcrop.append((sg[:10], round(cl + cr + ct + cb, 2)))
            if not is_decl and (w < 0.30 or h < 0.30):
                tiny.append((sg[:10], round(w, 2), round(h, 2)))
    print(f'零新生成图：来源图 {len(seen_sha & set(by_sha))} / '
          f'白名单资产 {len(seen_sha & declared_sha)} / 未知来源 {len(unknown)}')
    if unknown:
        bad.append(f'出现 {len(unknown)} 个来源不明的图片（疑似新生成/外部图）：'
                   f'{sorted(unknown)[:5]}')
    print(f'尺寸正确：比例失真 {len(distorted)} / 过度裁切 {len(overcrop)}'
          f' / 过小内容图 {len(tiny)}')
    if distorted:
        bad.append(f'{len(distorted)} 张图片被拉伸变形：{distorted[:4]}')
    if overcrop:
        bad.append(f'{len(overcrop)} 张图片裁切量 >35%，主体可能被裁没：{overcrop[:4]}')
    if tiny:
        bad.append(f'{len(tiny)} 张内容图显示边长 <0.30 in：{tiny[:4]}')

    # 红线 4：每个图项必须写 src_id / source_page / caption，且页码与清单一致
    img_items = []
    def _walk_items(node):
        if isinstance(node, dict):
            hit = next((node[k] for k in ('file', 'image', 'backdrop')
                        if isinstance(node.get(k), str) and node[k]), None)
            if hit:
                img_items.append((hit, node))
            for k, v in node.items():
                if k not in ('file', 'image', 'backdrop'):
                    _walk_items(v)
        elif isinstance(node, list):
            for v in node:
                _walk_items(v)
    _walk_items(d.get('slides', []))

    miss_id = miss_page = miss_cap = page_bad = 0
    for f, it in img_items:
        if _norm(f) in declared:
            continue
        if not str(it.get('src_id', '')).strip():
            miss_id += 1
        if not isinstance(it.get('source_page'), int):
            miss_page += 1
        if not str(it.get('caption', '')).strip():
            miss_cap += 1
        r = by_file.get(_norm(f))
        if (r and isinstance(r.get('page'), int)
                and isinstance(it.get('source_page'), int)
                and it['source_page'] != r['page']):
            page_bad += 1

    grid_bad = 0
    def _walk_grids(node):
        nonlocal grid_bad
        if isinstance(node, dict):
            if node.get('type') == 'photo_grid':
                sp = set(node.get('source_pages') or [])
                ip = {it.get('source_page') for it in node.get('items', [])
                      if isinstance(it, dict) and isinstance(it.get('source_page'), int)}
                if sp != ip:
                    grid_bad += 1
            for v in node.values():
                if isinstance(v, (dict, list)):
                    _walk_grids(v)
        elif isinstance(node, list):
            for v in node:
                _walk_grids(v)
    _walk_grids(d.get('slides', []))
    print(f'图文对应：带图项 {len(img_items)} / 缺 src_id {miss_id} / '
          f'缺 source_page {miss_page} / 缺 caption {miss_cap} / '
          f'页码不符 {page_bad} / 图片墙页码不符 {grid_bad}')
    if miss_id:
        bad.append(f'{miss_id} 个图片项缺 src_id（无法追溯原稿）')
    if miss_page:
        bad.append(f'{miss_page} 个图片项缺 source_page（无法核对图文归属）')
    if miss_cap:
        bad.append(f'{miss_cap} 个图片项缺 caption（图文对应关系未写明）')
    if page_bad:
        bad.append(f'{page_bad} 个图片项 source_page 与原稿清单不符（图文错配）')
    if grid_bad:
        bad.append(f'{grid_bad} 个 photo_grid 的 source_pages 与内含图页码不一致')

    # 禁用生图通道：原稿保真档位不允许出现任何生图提示词字段
    gen_hits = []
    def _walk_keys(node):
        if isinstance(node, dict):
            for k, v in node.items():
                if k in GEN_KEYS:
                    gen_hits.append(k)
                _walk_keys(v)
        elif isinstance(node, list):
            for v in node:
                _walk_keys(v)
    _walk_keys(d.get('slides', []))
    _walk_keys(meta_all)
    print(f'生图通道：禁用字段 {len(gen_hits)} 处'
          f'（no_generated_images={meta_all.get("no_generated_images", True)}）')
    if gen_hits and meta_all.get('no_generated_images', True):
        bad.append(f'原稿保真档位出现生图提示词字段：{sorted(set(gen_hits))}')
    no_pic_pages = [i for i, (s, pg) in enumerate(zip(slides, prs.slides), 1)
                    if s.get('type') == 'content'
                    and not any(sh.shape_type == MSO_SHAPE_TYPE.PICTURE
                                and sh.name != '校徽' for sh in pg.shapes)]
    if no_pic_pages:
        print(f'  · 提示：第 {no_pic_pages} 页内容页没有配图（图文并茂要求）')

    uniq = {}
    for s in slides:
        for b in s.get('blocks', []):
            uniq[b.get('type')] = uniq.get(b.get('type'), 0) + 1
    print('组件使用：', uniq)

    if bad:
        print(f'\n不合规 {len(bad)} 条：')
        for x in bad:
            print(' -', x)
    else:
        print('\n全部通过')
    return bad


if __name__ == '__main__':
    check(sys.argv[1], sys.argv[2], sys.argv[3] if len(sys.argv) > 3 else '稿')
