# -*- coding: utf-8 -*-
"""按「甜卿单品-9.2」模板，把单品清单 xlsx 的每款产品腾成一页 PPT。

模板结构（4 页）：P1 封面 / P2 核心品牌展示 / P3 单品页样板 / P4 末页。
本脚本保留 P1、P2、P4，把 P3 复制 N 份插在 P4 之前，逐页替换文字与产品图。
"""
import argparse
import copy
import io
import json
import re
import sys
import zipfile
from datetime import datetime
from pathlib import Path

from pptx import Presentation
from pptx.util import Emu

SK = Path(__file__).resolve().parent.parent
TPL = SK / 'assets/ppt_template/甜卿单品模板-9.2.pptx'


def num(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def fmt(v):
    """239.2 -> '239.2'，228.0 -> '228'"""
    if v is None:
        return '/'
    return ('%.2f' % v).rstrip('0').rstrip('.')


def strip_brand(name, brand):
    """品名剥掉开头重复的品牌名，模板里「品牌：X」已经单独写了一行。"""
    n = str(name or '').strip()
    b = str(brand or '').strip()
    if not b:
        return n
    for cand in (b, b.replace('×', 'x'), re.sub(r'\s+', '', b)):
        if n.lower().startswith(cand.lower()):
            rest = n[len(cand):].lstrip(' -—_')
            if rest:
                return rest
    return n


def dup_slide(prs, src_idx, insert_at):
    """复制一页（含全部形状 XML），插到指定位置。"""
    src = prs.slides[src_idx]
    dest = prs.slides.add_slide(src.slide_layout)
    for sh in list(dest.shapes):
        sh._element.getparent().remove(sh._element)
    for sh in src.shapes:
        dest.shapes._spTree.append(copy.deepcopy(sh._element))
    lst = prs.slides._sldIdLst
    sld_id = lst[-1]
    lst.remove(sld_id)
    lst.insert(insert_at, sld_id)
    return prs.slides[insert_at]


def set_para(para, text, keep_color=True):
    """保留首段首个 run 的字体格式，把整段文字换成 text。"""
    runs = list(para.runs)
    if not runs:
        # 空段落：从段落里挑一个已有 endParaRPr 字体或留空
        para.text = text
        return
    base = runs[0]
    for r in runs[1:]:
        r._r.getparent().remove(r._r)
    base.text = text


def fill_page(slide, rec, img_bytes, page_w):
    # 产品图：left 在页面左半边的 PICTURE（另一张是右上角装饰图）
    pics = [sh for sh in slide.shapes if sh.shape_type == 13]
    box = None
    for sh in pics:
        if sh.left < page_w / 2:
            box = sh
            break
    if box is not None and img_bytes:
        from PIL import Image
        iw, ih = Image.open(io.BytesIO(img_bytes)).size
        _, rId = slide.part.get_or_add_image_part(io.BytesIO(img_bytes))
        box._element.blipFill.blip.rEmbed = rId
        bw, bh = box.width, box.height
        bl, bt = box.left, box.top
        ar = iw / ih
        if ar >= 1:
            w, h = bw, int(bw / ar)
        else:
            w, h = int(bh * ar), bh
        box.left, box.top = bl + (bw - w) // 2, bt + (bh - h) // 2
        box.width, box.height = w, h

    tb = next(sh for sh in slide.shapes if sh.has_text_frame)
    paras = tb.text_frame.paragraphs
    brand = str(rec.get('品牌') or '')
    name = strip_brand(rec.get('品名'), brand)
    spec = str(rec.get('规格') or '').strip() or '/'
    ip = '，'.join(x.strip() for x in str(rec.get('内配') or '').split('\n') if x.strip())
    ip = re.sub(r'\s*\*\s*', '*', ip)
    j, m = num(rec.get('集采价')), num(rec.get('市场价'))
    link = str(rec.get('链接') or '').strip()

    vals = ['品牌：' + brand, '', '品名：' + name, '规格：' + spec, '',
            '内配：' + (ip or '/'), '', '集采价：' + fmt(j) + '¥', '',
            '售价：' + fmt(m) + '¥', '电商链接', link or '/']
    for i, v in enumerate(vals):
        if i < len(paras):
            set_para(paras[i], v)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--work', default='build/single200')
    ap.add_argument('--out', required=True)
    ap.add_argument('--tpl', default='')
    ap.add_argument('--title', default='')
    args = ap.parse_args()

    work = Path(args.work)
    recs = json.load(open(work / 'picked_records.json', encoding='utf-8'))
    picks = json.load(open(work / 'picks.json', encoding='utf-8'))['picks']
    sources = json.load(open(work / 'sources.json', encoding='utf-8'))
    idx = json.load(open(work / 'images_index.json', encoding='utf-8'))
    zsrc = {t: zipfile.ZipFile(p) for t, p in sources.items()}

    tpl = Path(args.tpl) if args.tpl else TPL
    prs = Presentation(str(tpl))
    n0 = len(prs.slides)
    # 单品样板页 = 倒数第二页（P3），末页是 P4
    tpl_idx = n0 - 2

    # 先把样板页复制够份数（必须在填充前复制，否则副本会带上已填的内容）
    pages = [prs.slides[tpl_idx]]
    for k in range(1, len(picks)):
        pages.append(dup_slide(prs, tpl_idx, tpl_idx + k))

    for k, pid in enumerate(picks):
        rec = recs[pid]
        slide = pages[k]
        sh_src = sources[str(rec.get('_src'))[:1]]
        media = idx.get(f"{str(rec.get('_src'))[:1]}|{rec.get('产品图片')}")
        data = zsrc[str(rec.get('_src'))[:1]].read(media) if media else None
        fill_page(slide, rec, data, prs.slide_width)

    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))
    print(json.dumps({'out': str(out), 'pages': len(prs.slides),
                      'items': len(picks), 'tpl': str(tpl)}, ensure_ascii=False, indent=1))


if __name__ == '__main__':
    main()
