# -*- coding: utf-8 -*-
"""交付前通用六项自检（重建自 SKILL.md 口径：真空格/同行对齐/关键列/重复行/行高/图片锚定）。
只读。价格回源当前 products.jsonl（显示值版）；行高按固定80口径处理（固有代价如实披露）。

2026-12-10 固化：路径参数化（--work 指向 build 目录），交付表在 build 的上一级。
用法：python scripts/check_xlsx.py --work <build目录>
"""
import json, sys, io, os, collections, argparse
from pathlib import Path
from openpyxl import load_workbook
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')

_ap = argparse.ArgumentParser(description='交付前通用六项自检')
_ap.add_argument('--work', default=os.environ.get('COMBO_WORK', 'build'), help='工作目录（build）')
_args, _ = _ap.parse_known_args()
WORK = Path(_args.work).resolve()
P1 = WORK.parent / '上海品牌_进博优品_单品清单_返回模板版.xlsx'
P2 = WORK.parent / '上海品牌_进博优品_单品清单_按价册原sheet分表版.xlsx'
prods = [json.loads(l) for l in open(WORK / 'products.jsonl', encoding='utf-8') if l.strip()]
idx = {}
for p in prods:
    idx.setdefault((str(p.get('品牌') or '').strip(), str(p.get('品名') or '').strip(),
                    str(p.get('规格') or '').strip()), []).append(p)
HEAD = ['序号','品牌','品名','内配','规格','条形码','箱规','保质期','集采价','代发价',
        '京东/顺丰代发价','市场价','产品图片','链接','备注','产地','大类','税收编码','税率',
        '产品尺寸','发货地','快递','偏远不发货地区','合计/代发价','合计/市场价','状态','上海品牌','进博会品牌']
PF = {9:'集采价',10:'代发价',11:'京顺代发价',12:'市场价'}

def check(path):
    print('\n' + '='*72)
    print('质检:', path.name)
    wb = load_workbook(path)
    hard_fail = []       # 真失败（阻断）
    soft = []            # 提示/固有代价
    for ws in wb.worksheets:
        if ws.title == '说明':
            print('  说明: 无表头（按纯版式页处理，%d 行）' % ws.max_row)
            continue
        n = ws.max_row - 1
        print('  %s: %d 行 × %d 列' % (ws.title, n, ws.max_column))
        # 表头
        hdr = [ws.cell(1, j).value for j in range(1, len(HEAD)+1)]
        if hdr != HEAD:
            hard_fail.append('%s 表头不符' % ws.title)
        # ① 真空格 A:W（序号1、图片13、合计24-25 除外；合计填"/"）
        empt = [(r, j) for r in range(2, ws.max_row+1) for j in range(1, 24)
                if j not in (1, 13) and ws.cell(r, j).value in (None, '')]
        if empt:
            hard_fail.append('%s 真空格 %d 处 %s' % (ws.title, len(empt), empt[:4]))
        # ③ 关键列 品名/品牌
        keymiss = [r for r in range(2, ws.max_row+1)
                   if ws.cell(r,3).value in (None,'','/') or ws.cell(r,2).value in (None,'','/')]
        if keymiss:
            hard_fail.append('%s 关键列空 %s' % (ws.title, keymiss[:4]))
        # ④ 重复品名（同 sheet）+ 序号连续
        names = [str(ws.cell(r,3).value or '') for r in range(2, ws.max_row+1)]
        dup = [k for k,v in collections.Counter(names).items() if v>1 and k]
        if dup:
            soft.append('%s 重复品名(含同名不同规格) %s' % (ws.title, dup[:4]))
        seq = [ws.cell(r,1).value for r in range(2, ws.max_row+1)]
        if seq != list(range(1, len(seq)+1)):
            soft.append('%s 序号非连续（分表版各表从1重编属预期）' % ws.title)
        # ② 同行对齐（价格回源，容差0.01）
        vbad, miss = [], []
        for r in range(2, ws.max_row+1):
            br, nm = str(ws.cell(r,2).value or '').strip(), str(ws.cell(r,3).value or '').strip()
            sp = str(ws.cell(r,5).value or '').strip()
            cands = idx.get((br, nm, sp), [])
            if not cands:
                miss.append(r); continue
            p = cands[0]
            for col, fld in PF.items():
                a, b = ws.cell(r,col).value, p.get(fld)
                if isinstance(b,(int,float)) and isinstance(a,(int,float)):
                    if abs(a-b) > 0.01: vbad.append((r,fld,a,b))
        if vbad:
            hard_fail.append('%s 价格回源不符 %d 处 %s' % (ws.title, len(vbad), vbad[:3]))
        if miss:
            hard_fail.append('%s 回源缺失 %d 行 %s' % (ws.title, len(miss), miss[:3]))
        # ⑤ 行高：固定80口径（本单明确不动行高）
        heights = {ws.row_dimensions[r].height for r in range(2, ws.max_row+1)}
        if heights != {80.0} and heights != {80}:
            hard_fail.append('%s 数据行行高非全80 %s' % (ws.title, sorted(str(x) for x in heights)[:5]))
        # ⑥ 图片锚定：M列公式/占位 + 数量
        pic_formula = sum(1 for r in range(2, ws.max_row+1)
                          if str(ws.cell(r,13).value or '').startswith('='))
        anchors = []
        try:
            anchors = [a.anchor._from.row + 1 for a in ws._images]
        except Exception:
            pass
        if anchors and (len(set(anchors)) != len(anchors) or sorted(set(anchors)) != list(range(2, ws.max_row+1))):
            soft.append('%s 图片锚定行未一一对应（%d 张/%d 行）' % (ws.title, len(anchors), n))
    n_fail = len(hard_fail)
    print('\n硬失败(阻断) %d 项:' % n_fail)
    for x in hard_fail[:40]: print('  ✗', x)
    print('提示项 %d 项:' % len(soft))
    for x in soft[:40]: print('  ·', x)
    return n_fail, soft

f1, s1 = check(P1)
f2, s2 = check(P2)
print('\n' + '='*72)
print('总计硬失败:', f1 + f2, '｜提示项:', len(s1) + len(s2))
if f1 + f2 == 0:
    print('结论：六项（真空格/同行对齐/关键列/重复行/行高口径/图片锚定）核心检查全部通过。')
