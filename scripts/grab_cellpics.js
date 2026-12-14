// 从金山文档（kdocs）在线表格逐格导图：Range.ToImageDataURL -> <DISPIMG_ID>.png
//
// 为什么必须走这条路：
//   kdocs 导出的 xlsx 只保留 _xlfn.DISPIMG("ID_xxx",1) 公式与 ID，
//   xl/media 和 xl/cellimages.xml 是空的 —— 图片字节不会被导出。
//   所以只能拿 ID + 行号回到在线文档，把该单元格渲染成图片导出来。
//
// 用法:
//   node grab_cellpics.js --plan build/pics_plan.json --out build/pics [--url https://www.kdocs.cn/l/xxx]
//                          [--zoom 300] [--sheet 独家定制,官栈（入仓）] [--col M]
//                          [--cdp 9333 | --cdp ws://127.0.0.1:9333/devtools/page/XXX]
//   plan 结构: {"表名": [{"row":58,"col":"M","id":"ID_..."}]}   row 为 0-based
//
// 前置:
//   · 本机装 Chrome（下面 CHROME 两个路径任一存在）
//   · 分享链接对匿名浏览器可读（link_range=anyone）；若弹出登录遮挡，脚本会尝试关掉
//   · 无需 kdocs 连接器授权，纯浏览器渲染
//   · --cdp：接管一个**已登录**的浏览器（比如用 bsk / 用户自己的 Chrome 开着金山文档），
//     登录态下金山才会给原图；匿名态一律只回 ~100px 缩略图（见下）
//
// 清晰度真相（2026-11-16 实测，别再试了）:
//   · ActiveWindow.Zoom 300 / 600 / 900 导出的 PNG **字节完全相同** —— 在线渲染在 300% 封顶，
//     所以 --zoom 设再大也没用，脚本会夹到 300。
//   · 匿名态单元格图来自 https://ksc-bj.ag.wps.cn/api/thumbnail/3_<key>/compatible，
//     真实像素只有 ~100–140px；attachment/shapes 接口的 raw 与 thumbnail 同址。
//     → 匿名导图的有效清晰度天花板就是「单元格 300px 里那 100px 原图放大」。
//   · 想要真高清只有两条：① 原始文件（kdocs 里那份 159MB 原件，导出件只有 447KB）取 xl/media；
//     ② 登录态浏览器（--cdp）让 WPS 回原图。见 SKILL.md「产品图片」章节。
const { spawn } = require('child_process');
const fs = require('fs');
const os = require('os');
const path = require('path');
const { CDP } = require('./cdp');

const CHROME = ['C:/Program Files/Google/Chrome/Application/chrome.exe',
  'C:/Program Files (x86)/Google/Chrome/Application/chrome.exe',
  path.join(process.env.LOCALAPPDATA || '', 'Google/Chrome/Application/chrome.exe')].find(p => p && fs.existsSync(p));
const PORT = Number(process.env.CDP_PORT || 9261);
// 默认用 skill 的专用 profile（登录态跨任务复用）；要临时干净环境就设 CHROME_PROFILE 前缀
const PROFILE = process.env.CHROME_PROFILE
  ? path.join(os.tmpdir(), process.env.CHROME_PROFILE)
  : path.join(os.homedir(), '.workbuddy', 'cache', 'product-combo-generator', 'chrome-profile');
const sleep = ms => new Promise(r => setTimeout(r, ms));
const ZOOM_CAP = 300;   // 在线渲染上限，超过它导出的字节完全一样

// ---- 参数 ----
function arg(name, dflt) {
  const i = process.argv.indexOf('--' + name);
  return i > 0 && process.argv[i + 1] ? process.argv[i + 1] : dflt;
}
const PLAN = arg('plan', 'build/pics_plan.json');
const OUTDIR = arg('out', 'build/pics');
const ZOOM_ASK = Number(arg('zoom', '300'));
const ZOOM = Math.min(ZOOM_CAP, ZOOM_ASK);
const CDP_TARGET = arg('cdp', '');       // 已登录浏览器：端口或 ws 地址
const ONLY_SHEETS = (arg('sheet', '') || '').split(',').map(s => s.trim()).filter(Boolean);
const FORCE_COL = arg('col', '');

// URL：优先 --url，其次读 skill 的 sources.config.json 里第一个 required 源
function resolveUrl() {
  const u = arg('url', '');
  if (u) return u;
  for (const p of ['assets/sources.config.json', path.join(__dirname, '../assets/sources.config.json')]) {
    try {
      const cfg = JSON.parse(fs.readFileSync(p, 'utf8'));
      const items = Object.values(cfg.items || {});
      const hit = items.find(x => x.required) || items[0];
      if (hit && hit.url) return hit.url;
    } catch (e) { /* 继续找 */ }
  }
  throw new Error('没有 URL：请传 --url，或在 assets/sources.config.json 里配 items[].url');
}

// 接一个已存在的浏览器（--cdp 9333 / --cdp ws://...），否则自己拉无头 Chrome
const USE_PORT = /^\d+$/.test(CDP_TARGET) ? Number(CDP_TARGET) : PORT;

async function alive(port) {
  try {
    await new Promise((res, rej) => require('http')
      .get({ host: '127.0.0.1', port, path: '/json/version' }, r => { r.resume(); res(); })
      .on('error', rej));
    return true;
  } catch (e) { return false; }
}

async function pickPage(port) {
  const list = await new Promise((res, rej) => require('http')
    .get({ host: '127.0.0.1', port, path: '/json/list' }, r => { let b = ''; r.on('data', d => b += d); r.on('end', () => res(JSON.parse(b))); })
    .on('error', rej));
  const page = list.find(x => x.type === 'page' && /kdocs\.cn/.test(x.url)) || list.find(x => x.type === 'page');
  if (!page) throw new Error('没有可用的 page 目标');
  return page;
}

(async () => {
  const plan = JSON.parse(fs.readFileSync(PLAN, 'utf8'));
  fs.mkdirSync(OUTDIR, { recursive: true });
  const URL_ = resolveUrl();
  let child = null;
  let c;

  if (CDP_TARGET && !/^\d+$/.test(CDP_TARGET)) {
    // 直接给 ws 地址
    c = await CDP.attach(CDP_TARGET);
    console.log('接管已有浏览器页面', CDP_TARGET.slice(0, 60));
  } else {
    if (!CHROME && !CDP_TARGET) throw new Error('找不到 Chrome，请改 CHROME 常量');
    if (!await alive(USE_PORT)) {
      if (CDP_TARGET) throw new Error(`--cdp ${CDP_TARGET} 上没有可接管的浏览器（端口未开）`);
      child = spawn(CHROME, ['--headless=new', '--disable-gpu', '--no-first-run', '--no-default-browser-check',
        '--window-size=1400,1000', `--remote-debugging-port=${USE_PORT}`, `--user-data-dir=${PROFILE}`, 'about:blank'],
        { stdio: 'ignore' });
      for (let i = 0; i < 40; i++) { await sleep(500); if (await alive(USE_PORT)) break; }
    } else if (CDP_TARGET) {
      console.log('接管已登录浏览器（端口', USE_PORT, '）——登录态通常能拿到比匿名更高的原图');
    }
    const page = await pickPage(USE_PORT);
    c = await CDP.attach(page.webSocketDebuggerUrl);
  }

  // 超时保护：WPS 某些表 Activate()/ToImageDataURL() 的 Promise 永不 resolve，会挂死整批
  const evalT = (expr, ms = 30000) => Promise.race([
    c.evaluate(expr),
    new Promise((_, rej) => setTimeout(() => rej(new Error('eval-timeout')), ms)),
  ]);

  await c.send('Page.enable');
  await c.send('Runtime.enable');
  // 已登录浏览器可能已经开着这份文档，能省掉一次 15 秒重载
  const cur = await c.evaluate('location.href').catch(() => '');
  const docId = (URL_.match(/\/l\/([A-Za-z0-9]+)/) || [])[1] || '';
  if (docId && String(cur).includes(docId)) {
    console.log('页面已打开该文档，直接复用', String(cur).slice(0, 70));
  } else {
    console.log('打开', URL_);
    await c.send('Page.navigate', { url: URL_ });
    await sleep(15000);
  }
  for (let i = 0; i < 40; i++) {
    if (await c.evaluate('!!(window.WPSOpenApi && window.WPSOpenApi.Application)').catch(() => false)) break;
    await sleep(2000);
  }
  if (!await c.evaluate('!!(window.WPSOpenApi && window.WPSOpenApi.Application)').catch(() => false)) {
    throw new Error('WPSOpenApi 未就绪：多半是文档要求登录，或链接不是 kdocs 分享链接');
  }

  const names = await c.evaluate(`(async()=>{const wb=WPSOpenApi.Application.ActiveWorkbook;const n=await wb.Sheets.Count;const out=[];
    for(let i=1;i<=n;i++){try{out.push(await wb.Sheets.Item(i).Name);}catch(e){out.push('?');}}return out;})()`);
  console.log('在线表数', names.length);

  // 关掉登录遮挡 / 「用 WPS 打开文档」浮层
  try {
    await c.evaluate(`(()=>{let n=0;[...document.querySelectorAll('*')].forEach(e=>{const tx=(e.textContent||'').trim();
      if(e.childElementCount===0&&(tx==='立即登录'||tx==='用 WPS 打开文档')){let p=e;
      for(let i=0;i<7&&p;i++){if(p.offsetWidth>280&&p.offsetHeight>140){p.style.display='none';n++;break}p=p.parentElement}}});return n})()`);
  } catch (e) { /* 没有遮挡就算了 */ }

  const report = [];
  let srcCeiling = 0;
  if (ZOOM_ASK > ZOOM_CAP) {
    console.log(`[缩放] 请求 ${ZOOM_ASK}%，但在线渲染在 ${ZOOM_CAP}% 封顶（更高导出的字节完全一样），按 ${ZOOM}% 跑`);
  }
  for (const [sheet, items0] of Object.entries(plan)) {
    if (ONLY_SHEETS.length && !ONLY_SHEETS.includes(sheet)) continue;
    const idx = names.indexOf(sheet) + 1;
    if (idx <= 0) { console.log('!! 找不到表', sheet); report.push({ sheet, err: 'no-sheet' }); continue; }

    // 激活并回读校验（Sheets.Item("名字") 会静默失败，必须按索引 + 校验）
    let act;
    try {
      act = await evalT(`(async()=>{const wb=WPSOpenApi.Application.ActiveWorkbook;
      try{ await wb.Sheets.Item(${idx}).Activate(); }catch(e){ return 'E:'+e.message; }
      await new Promise(r=>setTimeout(r,1500));
      return await WPSOpenApi.Application.ActiveSheet.Name; })()`, 25000);
    } catch (e) {
      console.log('!! 激活超时', sheet, e.message); report.push({ sheet, err: 'activate-timeout' }); continue;
    }
    if (String(act) !== sheet) {
      console.log('!! 激活校验失败', sheet, '->', act); report.push({ sheet, err: 'activate:' + act }); continue;
    }

    await c.evaluate(`(async()=>{ try{ WPSOpenApi.Application.ActiveWindow.Zoom = ${ZOOM}; }catch(e){} return 1 })()`);
    await sleep(1800);
    const z = await c.evaluate(`(async()=>String(await WPSOpenApi.Application.ActiveWindow.Zoom))()`);

    // 顺手量一下「源图真实像素」：单元格图在 DOM 里是 <img>，
    // 它的 naturalWidth 就是线上实际能拿到的最大细节，决定交付表清晰度天花板。
    if (!srcCeiling) {
      try {
        const p = await c.evaluate(`(()=>{const a=[...document.querySelectorAll('img')]
          .filter(e=>/ksc-bj|thumbnail\\/3_/.test(e.src||''));
          const m=a.reduce((s,e)=>Math.max(s,e.naturalWidth||0,e.naturalHeight||0),0);
          return JSON.stringify({n:a.length,max:m})})()`);
        const o = JSON.parse(String(p) || '{}');
        if (o.max > 0) {
          srcCeiling = o.max;
          console.log(`  源图真实像素上限 ≈ ${o.max}px（${o.n} 张可见单元格图）`);
          if (o.max < 300) {
            console.log('  [提示] 这个文档匿名态只给缩略图，导图清晰度到顶就是它；'
              + '要更清见 SKILL.md「产品图片」→ 原始件 / 登录态（--cdp）');
          }
        }
      } catch (e) { /* 量不到就算了，不阻断 */ }
    }

    const items = FORCE_COL ? items0.map(it => ({ ...it, col: FORCE_COL })) : items0;
    console.log(`表 ${sheet} 缩放 ${z} / ${items.length} 格`);

    for (const it of items) {
      const col = it.col || 'M';
      const cell = `${col}${it.row + 1}`;
      const out = path.join(OUTDIR, it.id + '.png');
      if (fs.existsSync(out) && fs.statSync(out).size > 800) continue;

      let r;
      try {
        // 必须先把单元格滚进视口：视口外的 DISPIMG 是懒加载占位图（灰底破图），
        // 直接 ToImageDataURL 会截到占位符而不是产品图。
        // 只靠 Select() 对「远离当前视口的高行」会失效——表现为 ToImageDataURL 的 Promise
        // 永远不 resolve（等 90 秒也还是 timeout）。必须先显式 ScrollRow 再 Select。
        try {
          await evalT(`(async()=>{try{const app=WPSOpenApi.Application;
            app.ActiveWindow.ScrollRow = ${it.row + 1};
            app.ActiveSheet.Range(${JSON.stringify(cell)}).Select();}catch(e){} return 1})()`, 12000);
        } catch (e) { /* 滚动失败不致命 */ }
        await sleep(Number(process.env.GRAB_WAIT || 1500));
        r = await evalT(`(async()=>{
          try{
            const sh=WPSOpenApi.Application.ActiveSheet;
            const rng=sh.Range(${JSON.stringify(cell)});
            const u=await rng.ToImageDataURL();
            const s=String(u);
            if(!s.startsWith('data:image')) return JSON.stringify({err:'not-data',v:s.slice(0,60)});
            return JSON.stringify({ok:1,d:s});
          }catch(e){ return JSON.stringify({err:e.message}); }
        })()`, Number(process.env.GRAB_TIMEOUT || 40000));
      } catch (e) {
        // 单格假死很常见（尤其一批里第一格）：等 2 秒再试一次，多半就过了
        let retried = false;
        try {
          await sleep(2000);
          await evalT(`(async()=>{try{const app=WPSOpenApi.Application;
            app.ActiveWindow.ScrollRow = ${it.row + 1};
            app.ActiveSheet.Range(${JSON.stringify(cell)}).Select();}catch(e){} return 1})()`, 12000);
          await sleep(1500);
          r = await evalT(`(async()=>{
            try{
              const sh=WPSOpenApi.Application.ActiveSheet;
              const u=await sh.Range(${JSON.stringify(cell)}).ToImageDataURL();
              const s=String(u);
              if(!s.startsWith('data:image')) return JSON.stringify({err:'not-data'});
              return JSON.stringify({ok:1,d:s});
            }catch(e){ return JSON.stringify({err:e.message}); }
          })()`, Number(process.env.GRAB_TIMEOUT || 40000));
          retried = true;
        } catch (e2) { /* 重试也失败 */ }
        if (!retried) {
          report.push({ sheet, row: it.row, col, id: it.id, err: 'cell-timeout' });
          console.log('  ERR', sheet, cell, 'timeout');
          continue;
        }
        console.log('  RETRY-OK', sheet, cell);
      }
      let o;
      try { o = JSON.parse(r); } catch (e) { o = { err: 'parse' }; }
      if (o.ok) {
        fs.writeFileSync(out, Buffer.from(o.d.split(',')[1], 'base64'));
        report.push({ sheet, row: it.row, col, id: it.id, ok: 1, size: fs.statSync(out).size });
      } else {
        report.push({ sheet, row: it.row, col, id: it.id, err: o.err || o.v });
        console.log('  ERR', sheet, cell, o.err || o.v);
      }
    }
  }

  const okN = report.filter(x => x.ok).length;
  console.log(`完成：成功 ${okN}，失败 ${report.length - okN}`);
  if (srcCeiling) {
    console.log(`源图真实像素上限 ≈ ${srcCeiling}px —— 交付表图片的清晰度天花板由它决定（不是脚本能再拉高的）`);
  }
  fs.writeFileSync(path.join(OUTDIR, '_report.json'), JSON.stringify({
    meta: { zoom: ZOOM, zoom_requested: ZOOM_ASK, zoom_cap: ZOOM_CAP,
            src_ceiling_px: srcCeiling, logged_in_cdp: !!CDP_TARGET, url: URL_ },
    items: report,
  }, null, 1), 'utf8');
  c.close();
  if (child) { try { require('child_process').execSync(`taskkill /PID ${child.pid} /T /F`, { stdio: 'ignore' }); } catch (e) {} }
})().catch(e => { console.error('ERR', e.message); process.exit(1); });
