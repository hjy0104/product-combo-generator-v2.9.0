// 通过浏览器把价册**原始件**下载到本地（那份含真原图字节的文件，通常几十~几百 MB）
//
// 为什么需要它：
//   金山文档「导出为 xlsx」的产物只有 447KB，xl/media 与 cellimages 全空；
//   同一份文档的原始件有 159MB，里面 xl/media/* 是真实分辨率的商品图。
//   原始件的下载地址（ksc-bj.ag.wps.cn/api/object/2_xxx）**需要登录态**，匿名一律
//   返回 {"result":"userNotLogin"}。所以只能用「已登录的浏览器」去取字节。
//
// 用法：
//   node origin_fetch.js --dl "<签名下载地址>" --out <本地文件> --launch
//   node origin_fetch.js --dl "<地址>" --out <文件> --cdp 9222          # 接已开调试端口的浏览器
//   node origin_fetch.js --dl "<地址>" --share <分享链接> --out <文件> --login
//        # 打开**可见**窗口让你扫码登录。用的是本 skill 的专用 profile
//        # (~/.workbuddy/cache/product-combo-generator/chrome-profile)，
//        # 登录一次之后 --launch/无头运行都能直接用，也不会碰你自己的 Chrome。
//
// 退出码：0 成功 / 3 未登录 / 4 超时 / 2 参数或环境问题 / 5 服务器返回的不是文件
const { spawn } = require('child_process');
const fs = require('fs');
const os = require('os');
const path = require('path');
const { CDP } = require('./cdp');

const CHROME = ['C:/Program Files/Google/Chrome/Application/chrome.exe',
  'C:/Program Files (x86)/Google/Chrome/Application/chrome.exe',
  path.join(process.env.LOCALAPPDATA || '', 'Google/Chrome/Application/chrome.exe')].find(p => p && fs.existsSync(p));

// 专用持久 profile：不碰你自己的 Chrome，登录一次（扫码）就能长期复用。
// 想改用自己 Chrome 的登录态，先彻底退出 Chrome 再传 --profile "<User Data 目录>"。
const SKILL_PROFILE = path.join(os.homedir(), '.workbuddy', 'cache', 'product-combo-generator', 'chrome-profile');

const sleep = ms => new Promise(r => setTimeout(r, ms));

function arg(name, dflt) {
  const i = process.argv.indexOf('--' + name);
  return i > 0 && process.argv[i + 1] ? process.argv[i + 1] : dflt;
}
const has = name => process.argv.includes('--' + name);

const DL = arg('dl', '');
const OUT = path.resolve(arg('out', ''));
const SHARE = arg('share', '');
const CDP_TARGET = arg('cdp', '');
const LAUNCH = has('launch');
const LOGIN = has('login');
const PROFILE = arg('profile', '') || SKILL_PROFILE;
const TIMEOUT = Number(arg('timeout', '900')) * 1000;
const PORT = /^\d+$/.test(CDP_TARGET) ? Number(CDP_TARGET) : Number(process.env.CDP_PORT || 9333);
const DL_DIR = fs.mkdtempSync(path.join(os.tmpdir(), 'kdldl_'));

function die(code, msg) { console.error('!! ' + msg); process.exit(code); }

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
    .get({ host: '127.0.0.1', port, path: '/json/list' }, r => {
      let b = ''; r.on('data', d => b += d); r.on('end', () => res(JSON.parse(b)));
    }).on('error', rej));
  const page = list.find(x => x.type === 'page' && /kdocs\.cn/.test(x.url)) || list.find(x => x.type === 'page');
  if (!page) throw new Error('浏览器里没有可用页面');
  return page;
}

// 目录里「已完成」的下载文件（排除 .crdownload 临时文件）
function finished() {
  const fs2 = fs.readdirSync(DL_DIR).filter(n => !n.endsWith('.crdownload') && !n.startsWith('.'));
  if (!fs2.length) return null;
  let best = null;
  for (const n of fs2) {
    const p = path.join(DL_DIR, n);
    const st = fs.statSync(p);
    if (!best || st.size > best.size) best = { path: p, size: st.size, name: n };
  }
  return best;
}

function pending() {
  return fs.readdirSync(DL_DIR).some(n => n.endsWith('.crdownload'));
}

async function sizeNow() {
  let n = 0;
  for (const f of fs.readdirSync(DL_DIR)) {
    try { n += fs.statSync(path.join(DL_DIR, f)).size; } catch (e) { /* 正在改名 */ }
  }
  return n;
}


// 走 HTTP 端口操作标签（登录等待时用：新开一个后台标签去试下载，不打断用户扫码）
function devtools(method, p) {
  return new Promise((res, rej) => {
    const req = require('http').request({ host: '127.0.0.1', port: PORT, path: p, method }, r => {
      let b = ''; r.on('data', d => b += d); r.on('end', () => res(b));
    });
    req.on('error', rej); req.end();
  });
}

async function probeTab() {
  let id = '';
  try {
    const raw = await devtools('PUT', '/json/new?' + encodeURIComponent(DL));
    id = (JSON.parse(raw) || {}).id || '';
  } catch (e) { return 'err'; }
  for (let i = 0; i < 14; i++) {
    await sleep(500);
    if ((await sizeNow()) > 0) { if (id) devtools('GET', '/json/close/' + id).catch(() => {}); return 'ok'; }
  }
  if (id) devtools('GET', '/json/close/' + id).catch(() => {});
  return 'login';
}

(async () => {
  if (!DL) die(2, '缺少 --dl <签名下载地址>（用 kdocs 连接器 download_file 取）');
  if (!OUT) die(2, '缺少 --out <本地文件>');

  let child = null, c;
  if (CDP_TARGET && !/^\d+$/.test(CDP_TARGET)) {
    c = await CDP.attach(CDP_TARGET);
    console.log('接管页面', CDP_TARGET.slice(0, 64));
  } else {
    if (CDP_TARGET && await alive(PORT)) {
      const page = await pickPage(PORT);
      c = await CDP.attach(page.webSocketDebuggerUrl);
      console.log('接管已开调试端口的浏览器', PORT);
    } else {
      if (CDP_TARGET) die(2, `--cdp ${CDP_TARGET} 端口没开。用 --launch 自己拉一个，或 --login 扫码登录`);
      if (!CHROME) die(2, '找不到 Chrome');
      if (LOGIN && !PROFILE) die(2, '登录模式需要 Chrome 的 User Data 目录（--profile 指定）');
      const args = ['--no-first-run', '--no-default-browser-check',
        `--remote-debugging-port=${PORT}`,
        PROFILE ? `--user-data-dir=${PROFILE}` : `--user-data-dir=${path.join(os.tmpdir(), 'kdldl_' + Date.now())}`,
        'about:blank'];
      if (!LOGIN) args.unshift('--headless=new', '--disable-gpu', '--window-size=1400,1000');
      console.log(LOGIN ? '打开可见窗口（专用 profile），请在窗口里扫码登录金山文档' : '启动无头 Chrome（复用专用 profile 里的登录态）');
      child = spawn(CHROME, args, { stdio: 'ignore' });
      for (let i = 0; i < 60; i++) { await sleep(500); if (await alive(PORT)) break; }
      if (!await alive(PORT)) die(2, 'Chrome 没起来：这个专用 profile 可能被上一次没退干净的窗口占着，关掉那个窗口再试');
      const page = await pickPage(PORT);
      c = await CDP.attach(page.webSocketDebuggerUrl);
    }
  }

  const cleanup = async () => {
    // 先让 Chrome 自己正常退出（登录 cookie 才会落盘；直接 kill 可能丢掉刚扫的登录态）
    try { await c.send('Browser.close'); } catch (e) {}
    if (child) {
      for (let i = 0; i < 20; i++) {
        await sleep(300);
        try { process.kill(child.pid, 0); } catch (e) { child = null; break; }
      }
      if (child) { try { require('child_process').execSync(`taskkill /PID ${child.pid} /T /F`, { stdio: 'ignore' }); } catch (e) {} }
    }
    c && c.close && c.close();
  };

  await c.send('Page.enable');
  await c.send('Runtime.enable');

  // 下载落盘目录：让 Chrome 直接写盘，不经过 JS 内存（159MB 也能扛）
  try {
    await c.send('Browser.setDownloadBehavior',
      { behavior: 'allow', downloadPath: DL_DIR, eventsEnabled: true });
  } catch (e) {
    await c.send('Page.setDownloadBehavior', { behavior: 'allow', downloadPath: DL_DIR });
  }

  const t0 = Date.now();
  let loginWarned = false;
  let started = false;

  if (LOGIN) {
    await c.send('Page.navigate', { url: SHARE || 'https://www.kdocs.cn/' }).catch(() => {});
    console.log('\n窗口已打开。请在里面登录金山文档（微信扫码即可）。');
    console.log('登录后会自动开始下载，这个窗口不用你操作。最多等 ' + (TIMEOUT / 60000).toFixed(0) + ' 分钟。\n');
    while (Date.now() - t0 < TIMEOUT) {
      const r = await probeTab();
      if (r === 'ok') { started = true; break; }
      if (!loginWarned) { console.log('· 还没登录，等你扫码…'); loginWarned = true; }
      await sleep(5000);
    }
    if (!started) { await cleanup(); die(4, '等不到登录（超时）。可以稍后重跑本命令，登录态会保留'); }
    console.log('✓ 登录有效，已开始下载');
  } else {
    while (Date.now() - t0 < TIMEOUT) {
      await c.send('Page.navigate', { url: DL }).catch(() => {});
      for (let i = 0; i < 5; i++) {
        await sleep(500);
        if ((await sizeNow()) > 0) break;
        const txt = await c.evaluate('document.body ? document.body.innerText.slice(0, 300) : ""').catch(() => '');
        if (/userNotLogin|notLogin|"result"\s*:/.test(String(txt))) {
          await cleanup();
          die(3, '这台浏览器的金山文档登录态无效（服务器回 userNotLogin）。\n'
            + '   改用：python scripts/fetch_origin.py --tag ' + (process.env.TAG || 'A') + ' --dl "<地址>" --login\n'
            + '   （会开一个窗口让你扫码，登录态保存在专用 profile 里，之后免登录）');
        }
      }
      if ((await sizeNow()) > 0) { started = true; break; }
      await sleep(3000);
    }
    if (!started) { await cleanup(); die(4, '超时没拿到文件'); }
  }

  // 等下载完成：没有 .crdownload 且大小两次采样不变
  {
    let prev = -1, same = 0, lastMb = 0, lastLog = 0;
    while (Date.now() - t0 < TIMEOUT) {
      const sz = await sizeNow();
      if (sz !== prev) { same = 0; prev = sz; } else { same++; }
      const mb = sz / 1048576;
      if (mb - lastMb >= 8 || Date.now() - lastLog > 15000) {
        console.log(`   下载中 ${mb.toFixed(0)} MB`);
        lastLog = Date.now(); lastMb = mb;
      }
      if (finished() && !pending() && same >= 2) break;
      await sleep(1500);
    }
  }

  const f = finished();
  await cleanup();
  if (!f) die(4, '下载没有落盘');
  if (f.size < 1024 * 1024) {
    die(5, `拿到的不是原文件（只有 ${f.size} 字节）——多半是登录态失效或地址过期`);
  }
  fs.mkdirSync(path.dirname(OUT), { recursive: true });
  try { fs.unlinkSync(OUT); } catch (e) {}
  fs.renameSync(f.path, OUT);
  console.log(`✓ 原始件已下载 ${(f.size / 1048576).toFixed(1)} MB → ${OUT}`);
  process.exit(0);
})().catch(e => {
  console.error('!! ' + e.message);
  process.exit(2);
});
