# -*- coding: utf-8 -*-
"""从价册 xlsx 里解析「DISPIMG 单元格图」的位置清单 → plan.json（供 grab_cellpics.js 用）

为什么需要它：
    金山文档导出的 xlsx 会保留 `=_xlfn.DISPIMG("ID_xxx",1)` 公式（图片 ID 还在），
    但 **xl/media 与 xl/cellimages.xml 是空的**——图片字节根本没被导出。
    所以只能拿着 ID + 行号回在线文档逐格导图。

用法：
    python plan_cellpics.py --xlsx "A-2027春节特刊.xlsx" --out build/pics_plan.json
    # 只取指定 ID（可选，减少抓取量）
    python plan_cellpics.py --xlsx ... --only build/need_ids.txt

输出：
    {"独家定制": [{"row": 58, "col": "M", "id": "ID_..."}], ...}
    row 为 0-based（= xlsx 行号 - 1），与 grab 脚本一致。
"""
import argparse
import json
import re
import sys
import zipfile
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
except Exception:
    pass

DISP = re.compile(r'DISPIMG\(\s*"([^"]+)"')
CELL = re.compile(r'<c\b([^>]*)(?:/>|>(.*?)</c>)', re.S)
ATTR_R = re.compile(r'\br="([A-Z]+)(\d+)"')


def sheet_map(z):
    """sheet 名 → xl/worksheets/sheetN.xml（属性顺序不固定，逐条宽松解析）"""
    rels = {}
    rl = z.read('xl/_rels/workbook.xml.rels').decode('utf-8', errors='ignore')
    for tag in re.findall(r'<Relationship\b[^>]*>', rl):
        rid = re.search(r'\bId="([^"]+)"', tag)
        tgt = re.search(r'\bTarget="([^"]+)"', tag)
        if not (rid and tgt):
            continue
        t = tgt.group(1).replace('../', '').lstrip('/')
        if not t.startswith('xl/'):
            t = 'xl/' + t
        rels[rid.group(1)] = t
    out = {}
    wb = z.read('xl/workbook.xml').decode('utf-8', errors='ignore')
    for tag in re.findall(r'<sheet\b[^>]*>', wb):
        nm = re.search(r'\bname="([^"]+)"', tag)
        rid = re.search(r'\br:id="([^"]+)"', tag)
        if nm and rid and rid.group(1) in rels:
            name = nm.group(1).replace('&amp;', '&').replace('&lt;', '<').replace('&gt;', '>')
            out[name] = rels[rid.group(1)]
    return out


def scan_sheet(xml):
    """返回 [(row0, colLetters, id)]"""
    hits = []
    for attrs, body in CELL.findall(xml):
        m = ATTR_R.search(attrs)
        if not m:
            continue
        col, row = m.group(1), int(m.group(2))
        if not body or 'DISPIMG' not in body:
            continue
        d = DISP.search(body)
        if d:
            hits.append((row - 1, col, d.group(1)))
    return hits


def norm_col(letters):
    """A→A, 但把常见的图片列统一成 M（价册标准页），其余原样保留"""
    return letters.upper()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--xlsx', required=True, help='价册 xlsx（kdocs 导出件或本地带图原表都行）')
    ap.add_argument('--out', default='build/pics_plan.json')
    ap.add_argument('--only', default='', help='可选：只抓这些 ID，每行一个')
    ap.add_argument('--sheet', default='', help='可选：只处理指定表名（逗号分隔）')
    a = ap.parse_args()

    only = set()
    if a.only and Path(a.only).exists():
        only = {x.strip() for x in Path(a.only).read_text(encoding='utf-8').splitlines() if x.strip()}
    want_sheets = {s.strip() for s in a.sheet.split(',') if s.strip()}

    with zipfile.ZipFile(a.xlsx) as z:
        smap = sheet_map(z)
        plan, tot, ded = {}, 0, 0
        for sheet, path in smap.items():
            if want_sheets and sheet not in want_sheets:
                continue
            if path not in z.namelist():
                continue
            xml = z.read(path).decode('utf-8', errors='ignore')
            hits = scan_sheet(xml)
            if not hits:
                continue
            seen, items = set(), []
            for row0, col, iid in hits:
                if only and iid not in only:
                    continue
                k = (iid, col)
                if k in seen:
                    ded += 1
                    continue
                seen.add(k)
                items.append({'row': row0, 'col': norm_col(col), 'id': iid})
            if items:
                plan[sheet] = items
                tot += len(items)
                print(f'  {sheet}: {len(items)} 格')
        print(f'表 {len(plan)} 张 / 待抓 {tot} 格（同表同 ID 去重 {ded}）')

        # 顺手体检：源册里到底有没有图片实体
        media = [n for n in z.namelist() if '/media/' in n]
        has_ci = 'xl/cellimages.xml' in z.namelist()
        if not media and not has_ci:
            print('  [提示] 本源册 xl/media 与 cellimages 均为空 —— 这是 kdocs 导出的典型形态，'
                  '必须走 grab_cellpics.js 在线逐格导图，不能指望从 xlsx 里读图。')
        else:
            print(f'  [提示] 源册自带图片实体：media {len(media)} 张，cellimages={"有" if has_ci else "无"}，'
                  '可直接按 images_index 读字节，无需在线抓图。')

    Path(a.out).parent.mkdir(parents=True, exist_ok=True)
    Path(a.out).write_text(json.dumps(plan, ensure_ascii=False, indent=1), encoding='utf-8')
    print('->', a.out)


if __name__ == '__main__':
    main()
