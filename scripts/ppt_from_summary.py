# -*- coding: utf-8 -*-
"""【甜卿方案模板 8.26】把汇总表 xlsx 的每组方案腾成 PPT（模板第 3 页结构）。

用法：
  python scripts/ppt_from_summary.py \
      --xlsx <汇总表.xlsx> --out <交付.pptx> --work <工作目录> [--sets N]

口径（2026-11-27 用户明确）：
  - 保留模板 P01 封面、P02 核心品牌展示、末页品牌图（原样）
  - 其余页按模板 P03 结构：左侧 2×2 四张产品图，右侧文本槽
    （标题 / 四款清单 / 零售价=Σ市场价 / 配送范围 / 四条链接 / 粉色供应商价=Σ集采价）
  - 模板位置：assets/ppt_template/甜卿方案模板-8.26.pptx
  - 依赖：python-pptx、slidep（模板复用工具链）
"""
import argparse, json, re, os, shutil, zipfile, hashlib, subprocess
from pathlib import Path

SKILL = Path(__file__).resolve().parent.parent
TPL_PPTX = SKILL / "assets/ppt_template/甜卿方案模板-8.26.pptx"

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--xlsx", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--work", required=True)
    ap.add_argument("--sets", type=int, default=0, help="只取前 N 套（0=全部）")
    a = ap.parse_args()
    W = Path(a.work); W.mkdir(parents=True, exist_ok=True)
    RUN = W / "ppt_run"; RUN.mkdir(exist_ok=True)
    (RUN / "slides").mkdir(exist_ok=True)

    import openpyxl
    from pptx import Presentation

    # 1) 读 Excel：按序号列分组
    ws = openpyxl.load_workbook(a.xlsx)["Sheet1"]
    starts = [r for r in range(2, ws.max_row+1) if ws.cell(r,1).value not in (None,"")]
    sets = []
    for i, s in enumerate(starts):
        e = starts[i+1]-1 if i+1 < len(starts) else ws.max_row
        items = []
        for r in range(s, e+1):
            items.append(dict(row=r, brand=str(ws.cell(r,2).value or ""),
                name=str(ws.cell(r,3).value or ""), spec=str(ws.cell(r,5).value or ""),
                k=ws.cell(r,9).value or 0, m=ws.cell(r,12).value or 0,
                link=str(ws.cell(r,14).value or ""), pic=str(ws.cell(r,13).value or "")))
        sets.append(dict(no=i+1, items=items, k=sum(x["k"] for x in items), m=sum(x["m"] for x in items)))
    if a.sets: sets = sets[:a.sets]
    (RUN / "sets.json").write_text(json.dumps(sets, ensure_ascii=False, indent=1), encoding="utf-8")

    # 2) 从 xlsx 的 cellimages 抽每行图片
    z = zipfile.ZipFile(a.xlsx)
    ci = z.read("xl/cellimages.xml").decode("utf-8")
    rels = z.read("xl/_rels/cellimages.xml.rels").decode("utf-8")
    rmap = dict(re.findall(r'Id="(rId\d+)"[^>]*Target="media/([^"]+)"', rels))
    m_ci = {}
    for ent in re.findall(r"<etc:cellImage>.*?</etc:cellImage>", ci, re.S):
        nm = re.search(r'name="(ID_[0-9A-F]{32})"', ent)
        em = re.search(r'r:embed="(rId\d+)"', ent)
        if nm and em: m_ci[nm.group(1)] = "xl/media/" + rmap.get(em.group(1), "")
    picdir = RUN / "pics"; picdir.mkdir(exist_ok=True)
    miss = []
    for s in sets:
        for x in s["items"]:
            mm = re.search(r"ID_[0-9A-F]{32}", x["pic"])
            media = m_ci.get(mm.group(0)) if mm else None
            if not media or media not in z.namelist():
                miss.append(x["row"]); continue
            data = z.read(media); ext = media.rsplit(".",1)[-1]
            (picdir / ("r%02d.%s" % (x["row"], ext))).write_bytes(data)
    if miss: raise SystemExit("图片缺失行：%s" % miss[:10])

    # 3) 转换模板
    tpl = RUN / "template"
    if not (tpl / "slides/03.slide").exists():
        subprocess.run(["slidep","template-reuse","convert",str(TPL_PPTX),str(RUN)], check=True)
    tpl_txt = (tpl / "slides/03.slide").read_text(encoding="utf-8")

    # 4) 文案生成（模板 20 段结构）
    def cat_of(name):
        n = str(name)
        rules = [("牛奶",["纯牛奶","牛奶","酪蛋白"]),("橄榄油",["橄榄油"]),("山茶油",["山茶油"]),
          ("紫苏籽油",["紫苏籽油"]),("食用油",["食用油"]),("茶",["毛峰","茶礼","果茶","茶·"]),
          ("坚果",["坚果","瓜子","果仁"]),("巧克力",["软心","巧克力"]),
          ("糕点",["糕点","酥","礼饼","蛋糕","什锦"]),
          ("肉卤味",["牛肉","鸭","卤","腊味","肉食","猪肉脯","肉肉"]),
          ("海鲜",["海鲜","水产"]),("果汁饮料",["果汁","椰子水","NFC","山楂","饮料"]),
          ("杂粮",["杂粮","燕麦","谷物","玉米"]),("粥羹食养",["米稀","食养","饼干"]),
          ("零食礼包",["零食","礼包"])]
        for c,ks in rules:
            if any(k in n for k in ks): return c
        return "礼盒"
    def texts(s):
        items = s["items"]; brands = [x["brand"] for x in items]
        cats = []
        for x in items:
            c = cat_of(x["name"])
            if c not in cats: cats.append(c)
        gs = ms = 0.0
        for x in items:
            sp = str(x["spec"]); g = ml = 0.0
            for mm in re.finditer(r"([\d.]+)\s*(kg|g|ml|mL|ML)", sp):
                v=float(mm.group(1)); u=mm.group(2).lower()
                if u=="kg": g+=v*1000
                elif u=="g": g+=v
                else: ml+=v
            if not g and not ml:
                mm=re.search(r"(\d+(?:\.\d+)?)\s*\*\s*(\d+)",sp)
                if mm: g=float(mm.group(1))*int(mm.group(2))
            gs+=g; ms+=ml
        wp=[]
        if gs: wp.append("%dg"%round(gs))
        if ms: wp.append("%dml"%round(ms))
        title="%s %s组合（净含量%s）"%("/".join(brands),"".join(cats),"+".join(wp) or "见规格")
        def sb(b,n):
            return n[len(b):].lstrip() if n.startswith(b) and n[len(b):].lstrip() else n
        lines=["%s %s"%(x["brand"],sb(x["brand"],x["name"])) for x in items]
        m=round(s["m"],1); m=int(m) if m==int(m) else m
        k=round(s["k"],1)
        links=["%d、%s"%(i,x["link"].strip() or "待更新") for i,x in enumerate(items,1)]
        return [title,"",*lines,"","","零售价：%s元"%m,"","",
                "配送范围：全国除偏","","京东链接：",*links,"",
                "供应商：上海甜卿，%s元"%k]
    def extract_body(s):
        i=s.index("txBody={{")+len("txBody={{"); d=0; ins=False; esc=False; j=i
        while j<len(s):
            c=s[j]
            if ins:
                if esc: esc=False
                elif c=="\\": esc=True
                elif c=='"': ins=False
            else:
                if c=='"': ins=True
                elif c=="{": d+=1
                elif c=="}":
                    d-=1
                    if d==-1: break
            j+=1
        return i,j,json.loads("{"+s[i:j]+"}")

    for i,s in enumerate(sets,1):
        for j,x in enumerate(s["items"]):
            c=list(picdir.glob("r%02d.*"%x["row"]))
            shutil.copyfile(c[0], tpl/"assets"/("set%02d_%d%s"%(i,j,c[0].suffix)))
        txt=tpl_txt; _,_,body=extract_body(txt); paras=texts(s)
        assert len(paras)==20, "段落数 %d" % len(paras)
        import copy
        for p,nt in zip(body["p"],paras):
            runs=p.get("egTextRun") or []
            if not nt: p["egTextRun"]=[]; continue
            if runs:
                r0=runs[0]
                if "r" in r0: r0["r"]["t"]=nt
                else: r0["r"]={"t":nt,"rPr":{"sz":1600,"b":True}}
                p["egTextRun"]=[r0]
            else:
                nr=copy.deepcopy(body["p"][2]["egTextRun"][0]); nr["r"]["t"]=nt
                p["egTextRun"]=[nr]
        raw=json.dumps(body,ensure_ascii=False,separators=(",",":"))
        bi,bj,_=extract_body(txt); txt=txt[:bi]+raw[1:-1]+txt[bj:]
        for j,x in enumerate(s["items"]):
            mm=re.search(r'(<Picture id="0000c%d" src=")([^"]+)(")'%(4+j),txt)
            ext=list(picdir.glob("r%02d.*"%x["row"]))[0].suffix.lstrip(".")
            txt=txt[:mm.start(2)]+("assets\\set%02d_%d.%s"%(i,j,ext))+txt[mm.end(2):]
        (RUN/"slides"/("%02d.slide"%(i+2))).write_text(txt,encoding="utf-8")
    for src,dst in [("01.slide","01.slide"),("02.slide","02.slide"),("05.slide",None)]:
        shutil.copyfile(tpl/"slides"/src, RUN/"slides"/(dst or "%02d.slide"%(len(sets)+2)))
    total=len(sets)+3
    out=Path(a.out); out.parent.mkdir(parents=True,exist_ok=True)
    subprocess.run(["slidep","template-reuse","init",str(RUN),"--out",str(out)],check=True)
    # 第 1 页带 theme
    subprocess.run(["slidep","upsert-dsl",str(out),"--dsl-file",str(RUN/"slides/01.slide"),
        "--project-dir",str(tpl),"--theme",str(tpl/"theme.json"),"--strict-resources"],check=True)
    for n in range(2,total+1):
        subprocess.run(["slidep","upsert-dsl",str(out),"--dsl-file",str(RUN/"slides/%02d.slide"%n),
            "--project-dir",str(tpl),"--strict-resources"],check=True)
    print("已生成 %s（%d 页：封面+品牌墙+%d 套方案+末页）"%(out,total,len(sets)))

if __name__=="__main__":
    main()
