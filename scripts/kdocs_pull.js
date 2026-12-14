// 从金山文档（kdocs）把表格/原件导出并下载到本地：一条命令，走「已登录的专用 profile」
//
// 为什么需要它：
//   kdocs 分享链接没有匿名直链，refresh_sources.py --download 只会拿到登录页 HTML。
//   浏览器里点「下载 / 导出为 Excel」本质是两步异步接口：
//     ① GET  /api/v3/office/file/<fid>/download            → 原生文件
//        或 POST /api/v3/office/file/<fid>/async-export     → 转成 xlsx
//        两者都返回 {task_id, task_type:"normal_export"}
//     ② GET  /api/v3/office/asynctasks/<task_type>?id=<tid> → status=finished 后
//        data.url 是签名地址（weboffice ks3 /tmp/exportfiles/…，约 1 小时有效）
//   签名地址可以脱离浏览器下载（不带 cookie 也行），所以只要拿到 url 就行。
//
// 实测（2026-11-18）：
//   · 原生格式 = 文档本身格式。价册 A 是 WPS `.et`（下载回来 530MB，头 d0cf11e0，含全部真原图）；
//     价册 B 是 `.xlsx`（1.1GB，PK 头，xl/media 里 1422 张真原图 + xl/cellimages.xml 映射）。
//     → B 一次下载，数据和图片都到手；A 的原件只解决图片，数据仍需 xlsx 导出。
//   · 大小 1.1GB 的导出件，服务器端生成约 2 分钟，然后普通 https 下载 1–2 分钟。
//
// 登录态：
//   本 skill 专用 Chrome profile（~/.workbuddy/cache/product-combo-generator/chrome-profile），
//   第一次加 --login 开窗口扫码，之后无头运行免登录，不碰用户自己的 Chrome。
//
// 用法：
//   node kdocs_pull.js --share "https://www.kdocs.cn/l/xxxx" --out build/A.xlsx
//   node kdocs_pull.js --share "..." --out ... --login        # 首次登录（开可见窗口）
//   node kdocs_pull.js --share "..." --out ... --mode xlsx    # 强制要 xlsx（.et 文档走云盘转档）
//   node kdocs_pull.js --file-id 575042020302 --base "<分享链接>" --out ...
//
// 退出码：0 成功 / 2 参数或环境问题 / 3 未登录 / 4 超时或下载失败 / 5 拿到的不是表格文件
const { spawn } = require('child_process');
const fs = require('fs');
const os = require('os');
const path = require('path');
const https = require('https');
const { CDP } = require('./cdp');

const CHROME = ['C:/Program Files/Google/Chrome/Application/chrome.exe',
  'C:/Program Files (x86)/Google/Chrome/Application/chrome.exe',
  path.join(process.env.LOCALAPPDATA || '', 'Google/Chrome/Application/chrome.exe')].find(p => p && fs.existsSync(p));
const SKILL_PROFILE = path.join(os.homedir(), '.workbuddy', 'cache', 'product-combo-generator', 'chrome-profile');

const sleep = ms => new Promise(r => setTimeout(r, ms));
function arg(name, dflt) {
  const i = process.argv.indexOf('--' + name);
  return i > 0 && process.argv[i + 1] ? process.argv[i + 1] : dflt;
}
const has = n => process.argv.includes('--' + n);

const SHARE = arg('share', '');
const OUT = arg('out', '');
const BASE = arg('base', SHARE || 'https://www.kdocs.cn/');
const FID = arg('file-id', '');
const MODE = arg('mode', 'native');            // native | xlsx
const PORT = parseInt(arg('port', '9444'), 10);
const TIMEOUT = parseInt(arg('timeout', '600'), 10) * 1000;
const PROFILE = arg('profile', SKILL_PROFILE);
const LOGIN = has('login');

function die(code, msg) { console.error('✗ ' + msg); process.exit(code); }
function httpLocal(p, method = 'GET') {
  return new Promise((res, rej) => {
    const req = require('http').request({ host: '127.0.0.1', port: PORT, path: p, method }, r => {
      let b = ''; r.on('data', d => (b += d)); r.on('end', () => res(b));
    });
    req.on('error', rej); req.end();
  });
}
async function alive() { try { await httpLocal('/json/version'); return true; } catch (e) { return false; } }

// 下载签名地址（可能是 302 → 真正对象存储）
function download(url, dest, depth = 0) {
  return new Promise((resolve, reject) => {
    if (depth > 5) return reject(new Error('重定向过多'));
    const req = https.get(url, { headers: { 'User-Agent': 'Mozilla/5.0 Chrome/124.0' } }, r => {
      if (r.statusCode >= 300 && r.statusCode < 400 && r.headers.location) {
        r.resume();
        return download(new URL(r.headers.location, url).toString(), dest, depth + 1).then(resolve, reject);
      }
      if (r.statusCode !== 200) {
        r.resume();
        return reject(new Error('HTTP ' + r.statusCode));
      }
      const total = parseInt(r.headers['content-length'] || '0', 10);
      const fd = fs.createWriteStream(dest);
      let done = 0, lastLog = 0;
      r.on('data', c => {
        done += c.length;
        if (total && (done - lastLog > 50 * 1048576)) {
          lastLog = done;
          console.log(`   下载中 ${(done / 1048576).toFixed(0)}/${(total / 1048576).toFixed(0)} MB`);
        }
      });
      r.pipe(fd);
      fd.on('finish', () => resolve({ size: done }));
      fd.on('error', reject);
      r.on('error', reject);
    });
    req.on('error', reject);
    req.setTimeout(180000, () => req.destroy(new Error('下载超时')));
  });
}
function sniff(p) {
  const fd = fs.openSync(p, 'r');
  const buf = Buffer.alloc(8);
  fs.readSync(fd, buf, 0, 8, 0);
  fs.closeSync(fd);
  const hex = buf.toString('hex');
  if (hex.startsWith('504b0304')) return { kind: 'xlsx', hex };
  if (hex.startsWith('d0cf11e0')) return { kind: 'et', hex };
  return { kind: 'other', hex };
}

(async () => {
  if (!OUT) die(2, '缺少 --out <本地文件>');
  if (!SHARE && !FID) die(2, '缺少 --share <分享链接> 或 --file-id <id>');
  if (!CHROME) die(2, '找不到 Chrome');

  let child = null, c = null;
  const CDPT = arg('cdp', '');
  if (CDPT) {
    c = await CDP.attach(CDPT);
  } else if (await alive()) {
    const list = JSON.parse(await httpLocal('/json/list'));
    const page = list.find(x => x.type === 'page');
    c = await CDP.attach(page.webSocketDebuggerUrl);
    console.log('接管已开调试端口的浏览器', PORT);
  } else {
    const args = ['--no-first-run', '--no-default-browser-check',
      `--remote-debugging-port=${PORT}`, `--user-data-dir=${PROFILE}`, 'about:blank'];
    if (!LOGIN) args.unshift('--headless=new', '--disable-gpu', '--window-size=1400,1000');
    console.log(LOGIN ? '打开可见窗口（专用 profile），请扫码登录金山文档…'
      : '启动无头 Chrome（复用专用 profile 的登录态）');
    child = spawn(CHROME, args, { stdio: 'ignore' });
    let ws = '';
    for (let i = 0; i < 80; i++) {
      await sleep(500);
      try {
        const r = JSON.parse(await httpLocal('/json/new?about:blank', 'PUT'));
        ws = r.webSocketDebuggerUrl || '';
        if (ws) break;
      } catch (e) { }
    }
    if (!ws) die(2, 'Chrome 没起来：专用 profile 可能被没退干净的窗口占着（关掉那个窗口再试）');
    c = await CDP.attach(ws);
  }

  const cleanup = async () => {
    try { await c.send('Browser.close'); } catch (e) { }
    if (child) {
      for (let i = 0; i < 20; i++) { await sleep(300); try { process.kill(child.pid, 0); } catch (e) { child = null; break; } }
      if (child) { try { require('child_process').execSync(`taskkill /PID ${child.pid} /T /F`, { stdio: 'ignore' }); } catch (e) { } }
    }
    c && c.close && c.close();
  };

  await c.send('Page.enable');
  await c.send('Runtime.enable');

  // 1) 打开文档，拿 file_id
  await c.send('Page.navigate', { url: BASE }).catch(() => { });
  const t0 = Date.now();
  let fid = FID;
  while (!fid && Date.now() - t0 < 60000) {
    await sleep(1500);
    fid = String(await c.evaluate(
      `(function(){try{return String(window.urlFileId || (window.fileInfo&&window.fileInfo.id) || '')}catch(e){return ''}})()`)
      .catch(() => '') || '');
    if (!fid && LOGIN && (Date.now() - t0) % 15000 < 1600) console.log('· 等你扫码登录…');
  }
  if (!fid) {
    const html = String(await c.evaluate(
      `(function(){try{return document.documentElement.outerHTML.slice(0,200000)}catch(e){return ''}})()`).catch(() => ''));
    const m = /"fileid"\s*:\s*"?([A-Za-z0-9]+)/i.exec(html) || /fileid=([A-Za-z0-9]+)/i.exec(html);
    if (m) fid = m[1];
  }
  if (!fid) { await cleanup(); die(3, '拿不到 file_id：多半是没登录。加 --login 开窗口扫码一次，之后免登录'); }
  console.log('· file_id =', fid);

  // 2) 触发导出任务
  let api, body = null;
  if (MODE === 'xlsx') {
    api = `/api/v3/office/file/${fid}/async-export`;
    body = `{format:'xlsx', options:{}, clientID:((window.__WPSENV__||{}).conn_id||''),` +
           ` spilt_book:false, store_type:'temp', password:''}`;
  } else {
    api = `/api/v3/office/file/${fid}/download`;
  }
  const first = String(await c.evaluate(
    `(async function(){var o={credentials:'include'` +
    (body ? `,method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(${body})` : '') +
    `};var r=await fetch('${api}',o);return r.status+' '+(await r.text());})()`).catch(e => 'ERR ' + e.message));
  if (/^(401|403)/.test(first) || /userNotLogin|notLogin/.test(first)) {
    await cleanup();
    die(3, '服务器说未登录：加 --login 扫码一次（登录态存在专用 profile 里，之后免登录）\n   '
      + first.slice(0, 200));
  }
  let j = {};
  try { j = JSON.parse(first.slice(first.indexOf('{'))); } catch (e) { }
  let url = j.download_url || j.url || '';
  const tt = j.task_type || 'normal_export';
  const tid = j.task_id || '';
  console.log('· 任务 ' + tt + (url ? '（直接给了地址）' : '（等服务器生成，大表 1–3 分钟）'));

  // 3) 轮询到 finished
  if (!url && tid) {
    let last = '';
    while (Date.now() - t0 < TIMEOUT) {
      await sleep(4000);
      const s = String(await c.evaluate(
        `(async function(){var r=await fetch('/api/v3/office/asynctasks/${tt}?id=' + encodeURIComponent(${JSON.stringify(tid)}),{credentials:'include'});` +
        `return r.status+' '+(await r.text());})()`).catch(e => 'ERR ' + e.message));
      const el = Math.round((Date.now() - t0) / 1000);
      if (s !== last) { console.log('   ' + el + 's ' + s.slice(0, 150)); last = s; }
      let bd = {};
      try { bd = JSON.parse(s.slice(s.indexOf('{'))); } catch (e) { }
      if (bd.status === 'finished') {
        const d = bd.data || {};
        url = d.url || d.download_url || '';
        if (!url && d.file_id) {   // 少数情况只生成了云盘副本 → 再取一次直链
          const again = String(await c.evaluate(
            "(async function(){var r=await fetch('/api/v3/office/file/" + d.file_id +
            "/download',{credentials:'include'});return r.status+' '+(await r.text());})()").catch(() => ''));
          try { const j2 = JSON.parse(again.slice(again.indexOf('{'))); url = j2.download_url || j2.url || ''; } catch (e) { }
          if (!url) console.log('!! 只拿到云盘副本 file_id=' + d.file_id + '，没有直链：' + JSON.stringify(d).slice(0, 160));
          else console.log('!! 转档产物在你云盘里（file_id=' + d.file_id + '），用完可手动删');
        }
        break;
      }
      if (bd.status === 'failed') { await cleanup(); die(5, '导出任务失败：' + s.slice(0, 200)); }
    }
  }
  await cleanup();
  if (!url) die(4, '等不到导出地址（超时 ' + (TIMEOUT / 1000) + 's）。大表首次导出偏慢，可加大 --timeout 再试');

  // 4) 下载 + 校验
  fs.mkdirSync(path.dirname(path.resolve(OUT)), { recursive: true });
  const part = OUT + '.part';
  console.log('· 下载…');
  const dl = await download(url, part).catch(e => { try { fs.unlinkSync(part); } catch (x) { } die(4, '下载失败：' + e.message); });
  const sn = sniff(part);
  if (sn.kind === 'other') {
    fs.renameSync(part, OUT + '.bad');
    die(5, `拿到的不是表格文件（文件头 ${sn.hex}）→ 已留 ${OUT}.bad 供排查`);
  }
  fs.renameSync(part, OUT);
  console.log(`✓ ${sn.kind === 'et' ? 'WPS 原件(.et)' : 'xlsx'} ${(dl.size / 1048576).toFixed(1)} MB → ${OUT}`);
  process.exit(0);
})().catch(e => { console.error('!! ' + e.message); process.exit(2); });
