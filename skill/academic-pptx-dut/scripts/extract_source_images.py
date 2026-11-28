# -*- coding: utf-8 -*-
"""从用户原稿 PDF 全量提取有效图片（v3.5）。

用户反馈过「重排后少了很多图片、图文不并茂」：根因是挑了几张「精选图」，
其余几十张截图 / 证书 / 照片 / 横幅全被丢掉。本工具把这件事变成流程：

  1. 遍历 PDF 每页 get_images，按 xref 去重；
  2. 过滤 <100px 的 2x2 透明占位像素、极小装饰碎片；
  3. 感知哈希去掉「同图多 xref」的重复副本；
  4. 输出全部图片 + manifest.json（原稿页码、宽高、比例、颜色数）
     + contact-sheet.png（逐张核对，避免盲排）。

manifest 交给 content.json 的 `meta.source_images`，premium_audit.py 会强制
核对「清单里每一张都必须落位」，漏一张直接判不合规。

用法：
  python extract_source_images.py --pdf 原稿.pdf --out figs_all
  python extract_source_images.py --pdf 原稿.pdf --out figs_all \
      --manifest image_manifest.json --sheet contact-sheet.png
"""
import argparse
import io
import json
from collections import Counter
from pathlib import Path

import pymupdf
from PIL import Image, ImageDraw, ImageFont

MIN_SIZE = 100      # 小于这个边长的一律视为排版占位像素
MIN_BYTES = 3000    # 极小装饰碎片


def ahash(im):
    with Image.open(io.BytesIO(im)) as I:
        a = I.convert('L').resize((16, 16))
        px = list(a.getdata())
        avg = sum(px) / len(px)
        return ''.join('1' if v > avg else '0' for v in px)


def color_count(blob):
    try:
        with Image.open(io.BytesIO(blob)) as I:
            return len(set(I.convert('RGB').resize((32, 32)).getdata()))
    except Exception:
        return 999


def extract(pdf, out, min_size=MIN_SIZE, min_bytes=MIN_BYTES):
    out = Path(out)
    out.mkdir(parents=True, exist_ok=True)
    doc = pymupdf.open(str(pdf))
    seen, rows, hashes = set(), [], set()
    for pi, page in enumerate(doc, 1):
        for im in page.get_images(full=True):
            xref, w, h = im[0], im[2], im[3]
            if xref in seen or w < min_size or h < min_size:
                continue
            info = doc.extract_image(xref)
            if not info or len(info['image']) < min_bytes:
                continue
            blob = info['image']
            ext = info['ext']
            fn = f'p{pi:02d}_x{xref:04d}.{"jpg" if ext in ("jpeg", "jpg") else ext}'
            key = ahash(blob)
            if key in hashes:
                continue
            hashes.add(key)
            seen.add(xref)
            (out / fn).write_bytes(blob)
            rows.append({
                'id': f'p{pi:02d}_x{xref:04d}',
                'file': f'{out.name}/{fn}',
                'page': pi, 'w': w, 'h': h,
                'ratio': round(w / h, 3),
                'colors': color_count(blob),
                'bytes': len(blob),
            })
    return rows


def sheet(rows, path, base=None):
    try:
        font = ImageFont.truetype('/usr/share/fonts/truetype/wqy/wqy-microhei.ttc', 14)
    except Exception:
        font = ImageFont.load_default()
    tw, th, cols = 190, 150, 7
    rr = (len(rows) + cols - 1) // cols
    c = Image.new('RGB', (cols * tw, rr * (th + 30)), '#ECEFF3')
    d = ImageDraw.Draw(c)
    for i, r in enumerate(rows):
        p = (Path(base) / r['file']) if base else Path(r['file'])
        if not p.exists():
            continue
        with Image.open(p) as src:
            im = src.convert('RGB')
            im.thumbnail((tw - 6, th - 6))
        x = (i % cols) * tw + (tw - im.width) // 2
        y = (i // cols) * (th + 30) + (th - im.height) // 2
        c.paste(im, (x, y))
        ox, oy = (i % cols) * tw + 4, (i // cols) * (th + 30) + th + 2
        d.text((ox, oy), f"{r['id']}  {r['w']}x{r['h']}", fill='#16233A', font=font)
        d.text((ox, oy + 15), f"p{r['page']:02d} r={r['ratio']}", fill='#C8102E', font=font)
    c.save(str(path))
    return c.size


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--pdf', required=True)
    ap.add_argument('--out', default='figs_all')
    ap.add_argument('--manifest', default='image_manifest.json')
    ap.add_argument('--sheet', default=None)
    ap.add_argument('--min-size', type=int, default=MIN_SIZE)
    a = ap.parse_args()
    rows = extract(a.pdf, a.out, a.min_size)
    Path(a.manifest).write_text(
        json.dumps(rows, ensure_ascii=False, indent=1) + '\n', encoding='utf-8')
    if a.sheet:
        sheet(rows, a.sheet, base=str(Path(a.out).parent))
    dist = dict(sorted(Counter(r['page'] for r in rows).items()))
    print(f'提取 {len(rows)} 张唯一有效图片，按原稿页分布：{dist}')
    print(f'manifest -> {a.manifest}')
    print('把 manifest 里的 file 列表写进 content.json 的 meta.source_images，'
          'premium_audit.py 会逐张核对是否全部落位。')


if __name__ == '__main__':
    main()
