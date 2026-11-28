# -*- coding: utf-8 -*-
"""从用户上传的「原 PPTX / 原 PDF」提取全部图片 + 位置关系（v3.6）。

v3.5 只解决「一张不少」；v3.6 要解决「图文内容完全对应」。
位置关系是辅助证据，不是归属依据：本工具输出每张图在**原文件里的 bbox**、
**同页邻近文字**、**页标题**，让 agent 先读内容再决定这张图该配哪段文字。

输出 layout_manifest.json，每条：
  id / file / source_type / page / bbox / w / h / ratio / sha1 / bytes
  / near_text[]（按 bbox 距离排序，含 distance）/ heading / content_hint

同时输出一张带文字标注的 contact-sheet，供逐张核对。

用法：
  python extract_source_layout.py --pdf  原稿.pdf  --out figs_all \
      --manifest layout_manifest.json --sheet layout_contact.png
  python extract_source_layout.py --pptx 原稿.pptx --out figs_all \
      --manifest layout_manifest.json --sheet layout_contact.png

约束：
  - 按感知哈希去重，与 extract_source_images.py 同一套口径（53 张口径不变）；
  - 只导出原文件里真实存在的图片字节，**不生成、不重绘、不补图**；
  - sha1 写进清单，premium_audit.py 用它在成品 PPTX 里反查「有没有混入新图」。
"""
import argparse
import hashlib
import io
import json
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

from extract_source_images import ahash, color_count, MIN_SIZE, MIN_BYTES


def _sha(blob):
    return hashlib.sha1(blob).hexdigest()


def _rect_dist(a, b):
    """两个 bbox 的最短边距；相交记 0。"""
    ax0, ay0, ax1, ay1 = a
    bx0, by0, bx1, by1 = b
    dx = max(0, max(ax0 - bx1, bx0 - ax1))
    dy = max(0, max(ay0 - by1, by0 - ay1))
    return (dx * dx + dy * dy) ** 0.5


def _clean(t, limit=90):
    return ' '.join(str(t).split())[:limit]


# ------------------------------------------------------------------ PDF
def from_pdf(pdf, out, min_size=MIN_SIZE, min_bytes=MIN_BYTES):
    import pymupdf
    out = Path(out)
    out.mkdir(parents=True, exist_ok=True)
    doc = pymupdf.open(str(pdf))
    seen, hashes, rows = set(), set(), []

    for pi, page in enumerate(doc, 1):
        # 页内文字块（bbox + 文本）与页标题（最大字号 span）
        blocks = []
        for b in page.get_text('blocks'):
            if len(b) >= 5 and _clean(b[4]):
                blocks.append({'bbox': [float(b[0]), float(b[1]), float(b[2]), float(b[3])],
                               'text': _clean(b[4])})
        heading = ''
        try:
            lines = []
            for blk in page.get_text('dict').get('blocks', []):
                for ln in blk.get('lines', []):
                    txt = _clean(''.join(sp.get('text', '') for sp in ln.get('spans', [])))
                    if len(txt) >= 2:
                        sz = max([float(sp.get('size', 0)) for sp in ln.get('spans', [])] or [0])
                        lines.append((sz, txt))
            if lines:
                heading = max(lines, key=lambda x: (x[0], len(x[1])))[1]
        except Exception:
            pass

        for im in page.get_images(full=True):
            xref, w, h = im[0], im[2], im[3]
            if xref in seen or w < min_size or h < min_size:
                continue
            info = doc.extract_image(xref)
            if not info or len(info['image']) < min_bytes:
                continue
            blob = info['image']
            key = ahash(blob)
            if key in hashes:
                continue
            hashes.add(key)
            seen.add(xref)
            ext = info['ext']
            fn = f'p{pi:02d}_x{xref:04d}.{"jpg" if ext in ("jpeg", "jpg") else ext}'
            (out / fn).write_bytes(blob)
            id_ = f'p{pi:02d}_x{xref:04d}'
            rects = page.get_image_rects(xref)
            if rects:
                bbox = [min(r.x0 for r in rects), min(r.y0 for r in rects),
                        max(r.x1 for r in rects), max(r.y1 for r in rects)]
            else:
                bbox = [0, 0, float(page.rect.width), float(page.rect.height)]
            near = []
            for b in blocks:
                near.append({'text': b['text'], 'bbox': b['bbox'],
                             'distance': round(_rect_dist(bbox, b['bbox']), 1)})
            near.sort(key=lambda x: x['distance'])
            near = near[:4]
            hint = ' ｜ '.join([heading] + [n['text'] for n in near[:2]])
            rows.append({
                'id': id_, 'file': f'{out.name}/{fn}',
                'source_type': 'pdf', 'page': pi,
                'bbox': [round(v, 1) for v in bbox],
                'w': w, 'h': h, 'ratio': round(w / h, 3),
                'sha1': _sha(blob), 'bytes': len(blob),
                'colors': color_count(blob),
                'near_text': near, 'heading': heading,
                'content_hint': _clean(hint, 220),
            })
    return rows


# ------------------------------------------------------------------ PPTX
def from_pptx(pptx, out, min_size=MIN_SIZE, min_bytes=MIN_BYTES):
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    from pptx.util import Emu

    out = Path(out)
    out.mkdir(parents=True, exist_ok=True)
    prs = Presentation(str(pptx))
    hashes, rows = set(), []
    EMU = 914400.0

    def walk(shapes, slide_no, texts):
        for sh in shapes:
            if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
                walk(sh.shapes, slide_no, texts)
                continue
            bbox = [Emu(sh.left).inches, Emu(sh.top).inches,
                    Emu(sh.left + sh.width).inches, Emu(sh.top + sh.height).inches]
            if sh.has_text_frame and _clean(sh.text):
                size = 0
                try:
                    for p in sh.text_frame.paragraphs:
                        for r in p.runs:
                            if r.font.size:
                                size = max(size, r.font.size.pt)
                except Exception:
                    pass
                texts.append({'bbox': [round(v, 2) for v in bbox],
                              'text': _clean(sh.text), 'size': size})
            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                blob = sh.image.blob
                with Image.open(io.BytesIO(blob)) as I:
                    w, h = I.size
                if w < min_size or h < min_size or len(blob) < min_bytes:
                    continue
                key = ahash(blob)
                if key in hashes:
                    continue
                hashes.add(key)
                ext = (sh.image.ext or 'png').lower()
                ext = 'jpg' if ext in ('jpeg', 'jpg') else ext
                fn = f's{slide_no:02d}_{len(rows) + 1:03d}.{ext}'
                (out / fn).write_bytes(blob)
                rows.append({
                    'id': f's{slide_no:02d}_{len(rows) + 1:03d}',
                    'file': f'{out.name}/{fn}',
                    'source_type': 'pptx', 'page': slide_no,
                    'bbox': [round(v, 2) for v in bbox],
                    'w': w, 'h': h, 'ratio': round(w / h, 3),
                    'sha1': _sha(blob), 'bytes': len(blob),
                    'colors': color_count(blob),
                    'near_text': [], 'heading': '',
                    'content_hint': '',
                })

    all_texts = {}
    for i, sl in enumerate(prs.slides, 1):
        texts = []
        walk(sl.shapes, i, texts)
        all_texts[i] = texts
        heading = max(texts, key=lambda t: t['size'])['text'] if texts else ''
        for r in rows:
            if r['page'] != i:
                continue
            near = []
            for t in texts:
                near.append({'text': t['text'], 'bbox': t['bbox'],
                             'distance': round(_rect_dist(r['bbox'], t['bbox']), 2)})
            near.sort(key=lambda x: x['distance'])
            r['near_text'] = near[:4]
            r['heading'] = heading
            r['content_hint'] = _clean(
                ' ｜ '.join([heading] + [n['text'] for n in near[:2]]), 220)
    return rows


# ------------------------------------------------------------------ sheet
def sheet(rows, path, base=None):
    try:
        font = ImageFont.truetype('/usr/share/fonts/truetype/wqy/wqy-microhei.ttc', 12)
    except Exception:
        font = ImageFont.load_default()
    tw, th, cols = 260, 160, 4
    rr = max((len(rows) + cols - 1) // cols, 1)
    c = Image.new('RGB', (cols * tw, rr * (th + 62)), '#ECEFF3')
    d = ImageDraw.Draw(c)
    for i, r in enumerate(rows):
        p = (Path(base) / r['file']) if base else Path(r['file'])
        if not p.exists():
            continue
        with Image.open(p) as src:
            im = src.convert('RGB')
            im.thumbnail((tw - 8, th - 8))
        x = (i % cols) * tw + (tw - im.width) // 2
        y = (i // cols) * (th + 62) + (th - im.height) // 2
        c.paste(im, (x, y))
        ox, oy = (i % cols) * tw + 4, (i // cols) * (th + 62) + th + 2
        d.text((ox, oy), f"{r['id']}  p{r['page']:02d}  {r['w']}x{r['h']}  r={r['ratio']}",
               fill='#16233A', font=font)
        d.text((ox, oy + 15), f"近邻：{_clean(r['content_hint'], 34)}", fill='#C8102E', font=font)
        d.text((ox, oy + 30), f"bbox={r['bbox']}", fill='#5A6678', font=font)
    c.save(str(path))
    return c.size


def main():
    ap = argparse.ArgumentParser()
    g = ap.add_mutually_exclusive_group(required=True)
    g.add_argument('--pdf')
    g.add_argument('--pptx')
    ap.add_argument('--out', default='figs_all')
    ap.add_argument('--manifest', default='layout_manifest.json')
    ap.add_argument('--sheet', default=None)
    ap.add_argument('--min-size', type=int, default=MIN_SIZE)
    a = ap.parse_args()

    rows = (from_pdf(a.pdf, a.out, a.min_size) if a.pdf
            else from_pptx(a.pptx, a.out, a.min_size))
    Path(a.manifest).write_text(
        json.dumps(rows, ensure_ascii=False, indent=1) + '\n', encoding='utf-8')
    if a.sheet:
        base = str(Path(a.manifest).resolve().parent)
        sheet(rows, a.sheet, base)
    print(f'提取 {len(rows)} 张唯一有效图片，来源：{"PDF" if a.pdf else "PPTX"}')
    print(f'manifest -> {a.manifest}')
    print('每张含 原稿页码 / bbox / 邻近文字 / 页标题 / sha1；'
          '归属以内容为准，位置关系仅作辅助。')
    print('把 file 列表写进 content.json 的 meta.source_images，'
          '并把本清单路径写进 meta.source_manifest。')


if __name__ == '__main__':
    main()
