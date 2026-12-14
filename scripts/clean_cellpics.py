# -*- coding: utf-8 -*-
"""把 grab_cellpics.js 截出来的单元格图裁成干净产品图（不降质）

ToImageDataURL 截的是整个单元格，会有：
  1. 右/下 1px 黑线（边框）
  2. 大片白/浅灰留白（单元格比产品图大）
本脚本：去皮 → 找非背景 bbox → 留 3% 边距 → 原像素输出（默认不重采样）

**默认不降采样**（--max 0）：价册在线渲染本身只有 ~300px 单元格、源图常见 100–140px，
再缩一次就是二次损图，交付表只会更糊。需要限制体积时才显式给 --max 420。

同时剔除坏图：纯灰底/纯白占位图（非背景像素占比 < 1%）判为 lazy-load 占位符，
单独列出来并**不写入 dst**，避免「图看着有、其实是灰块」混进交付表。

用法：
    python clean_cellpics.py [--src build/pics] [--dst build/pics_clean]
                             [--max 0] [--keep-blank] [--min-px 60]
输出：
    build/pics_clean/ID_xxx.png + `_clean_report.json`（每张的前后像素、是否判为坏图）
"""
import argparse
import json
import sys
from pathlib import Path

from PIL import Image

try:
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
except Exception:
    pass


def is_bg(p):
    r, g, b = p[0], p[1], p[2]
    mx, mn = max(r, g, b), min(r, g, b)
    return (mx - mn) <= 16 and mn >= 222


def clean(src: Path, dst: Path, maxedge=0, min_px=60, keep_blank=False):
    im = Image.open(src)
    had_alpha = im.mode in ('RGBA', 'LA', 'P')
    im = im.convert('RGB')
    w, h = im.size

    # 1) 去皮：右/下 1px 黑线（有的图四边都有）
    edge = tuple(im.getpixel((w - 1, h - 1)))
    if sum(edge) < 60:
        im = im.crop((1, 1, w - 1, h - 1)) if sum(im.getpixel((0, 0))) > 600 else im.crop((0, 0, w - 1, h - 1))

    # 2) 找非背景 bbox
    px = im.load()
    W, H = im.size
    xs, ys, fg = [], [], 0
    for y in range(0, H):
        for x in range(0, W):
            if not is_bg(px[x, y]):
                xs.append(x)
                ys.append(y)
                fg += 1
    if not xs:
        box = (0, 0, W, H)
    else:
        pad = max(3, int(0.03 * max(W, H)))
        box = (max(0, min(xs) - pad), max(0, min(ys) - pad),
               min(W, max(xs) + pad + 1), min(H, max(ys) + pad + 1))

    # 3) 坏图判定：几乎全是背景色 = 懒加载占位图/空图，别当成品
    ratio = fg / float(max(1, W * H))
    if ratio < 0.01 and not keep_blank:
        return {'blank': True, 'fg_ratio': round(ratio, 4), 'src_px': [w, h]}

    out = im.crop(box)
    if had_alpha:
        out = out.convert('RGBA')

    ow, oh = out.size
    if maxedge and max(ow, oh) > maxedge:
        k = maxedge / max(ow, oh)
        out = out.resize((max(1, int(ow * k)), max(1, int(oh * k))), Image.LANCZOS)
    dst.parent.mkdir(parents=True, exist_ok=True)
    out.save(dst)
    return {'blank': False, 'src_px': [w, h], 'crop_px': [ow, oh],
            'out_px': list(out.size), 'fg_ratio': round(ratio, 4),
            'soft': max(out.size) < min_px}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--src', default='build/pics')
    ap.add_argument('--dst', default='build/pics_clean')
    ap.add_argument('--max', type=int, default=0,
                    help='最长边上限，0=不重采样（默认，保原始像素）')
    ap.add_argument('--min-px', type=int, default=60,
                    help='最长边低于这个值标记 soft（清晰度不足）')
    ap.add_argument('--keep-blank', action='store_true',
                    help='保留近乎空白的图（默认剔除，视为占位符）')
    a = ap.parse_args()

    src, dst = Path(a.src), Path(a.dst)
    files = sorted([p for p in src.glob('ID_*') if p.suffix.lower() in ('.png', '.jpg', '.jpeg', '.webp')])
    if not files:
        print(f'{src} 里没有 ID_* 图片，先跑 grab_cellpics.js')
        return

    ok, blank, fail, report = 0, [], [], {}
    soft = 0
    for f in files:
        try:
            r = clean(f, dst / (f.stem + '.png'), a.max, a.min_px, a.keep_blank)
            report[f.stem] = r
            if r.get('blank'):
                blank.append(f.stem)
                continue
            ok += 1
            soft += 1 if r.get('soft') else 0
        except Exception as e:  # noqa: BLE001
            fail.append((f.name, str(e)))

    (dst / '_clean_report.json').parent.mkdir(parents=True, exist_ok=True)
    (dst / '_clean_report.json').write_text(json.dumps(report, ensure_ascii=False, indent=1), encoding='utf-8')

    print(f'clean 完成：{ok} / {len(files)} → {dst}')
    if a.max:
        print(f'  [注意] 已按最长边 {a.max}px 重采样（会二次损图，交付表可能显糊）')
    else:
        print('  [保真] 未重采样，保留导图原始像素')
    if soft:
        print(f'  [soft] {soft} 张最长边 < {a.min_px}px —— 多半是线上缩略图放大，属源图上限，见 SKILL.md「为什么线上抓图只有 ~100px」')
    if blank:
        print(f'  [坏图] {len(blank)} 张几乎全空白（懒加载占位/空图），已丢弃、未写入 {dst}：')
        for s in blank[:8]:
            print('    ', s)
        print('    处理：重跑 grab_cellpics.js 只补这些 ID（已成功的会跳过）')
    for n, e in fail[:10]:
        print('  [fail]', n, e)
    return 0


if __name__ == '__main__':
    sys.exit(main())
