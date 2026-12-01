// 对比工程本地服务（HTTPS 静态站 + 本机 Office 转换 + exchange 反代备用）
//   node tools/serve.js            默认 8124，只监听 127.0.0.1
//   node tools/serve.js 9000       指定端口
//   node tools/serve.js 8124 --open  起好后自动打开浏览器
//   node tools/serve.js 8124 --lan   监听 0.0.0.0，局域网内其他人可访问（启动时打印可用地址）
//
// 2026-11-06 起 Univer 的 xlsx 导入导出默认走**本机转换**：
//   POST /local-exchange/import|export → @univerjs-pro/exchange-node（原生绑定，见 tools/local-exchange/）
// 样本不出网、不需要 office.univer.ai 的匿名会话；导入不耗授权，导出消耗授权额度。
// /universer-api/* 反代保留为备用（页面 ?uni=remote 可切回远端对照）。
//
// 发布/分享时要知道的三件事：
//   ① **不能只发静态文件**。本服务的 /local-exchange/* 路由和 /universer-api/* 反代都得跟着走，
//      纯静态托管下 Univer 侧导入导出会挂（SpreadJS 侧不受影响，它是浏览器本地解析）。
//   ② **HTTPS 不能省**。exchange 会话 cookie 带 Secure，http 下存不住。公网部署要用真证书，
//      自签证书换机器就会告警。
//   ③ **授权要单独处理**：js/license.js 是明文 Pro 授权（发布 = 任何人 F12 可拷走，且载荷
//      2026-12-03 到期），本机转换的导出额度也用它；SpreadJS 侧是 Evaluation Version 试用授权，
//      公开演示前先确认条款。
//
// 自签证书在 tools/cert.pem|key.pem（首次自动生成，Playwright 用 ignoreHTTPSErrors 忽略告警）。
const http = require('http');
const https = require('https');
const fs = require('fs');
const os = require('os');
const path = require('path');
const url = require('url');
const zlib = require('zlib');
const { exec } = require('child_process');

const ROOT = path.join(__dirname, '..', '..');
const PORT = Number(process.argv[2] || process.env.PORT || 8124);
const OPEN = process.argv.includes('--open');
// 默认仍绑 127.0.0.1：跑批脚本、抓图脚本都按 127.0.0.1:8124 访问，默认值不能动。
// 要给同事看就加 --lan（绑 0.0.0.0），或 --host=<某个网卡地址> 只绑那一个。
const HOST_ARG = (process.argv.find((a) => a.startsWith('--host=')) || '').split('=')[1];
const LAN = process.argv.includes('--lan');
const HOST = HOST_ARG || (LAN ? '0.0.0.0' : '127.0.0.1');
const UPSTREAM = 'https://office.univer.ai';
const CERT = path.join(__dirname, 'cert.pem');
const KEY = path.join(__dirname, 'key.pem');

// 页面地址相对 ROOT：/<工程目录名>/index.html（工程目录名是中文，必须转义）
// ROOT 是工程目录的**上一级**，所以站点根 / 不是页面；下面 handle() 里把 / 和 /index.html
// 都重定向到 PAGE，避免有人只输 https://127.0.0.1:8124/ 看到一个 404 以为没起来。
const PROJ_DIR = path.basename(path.join(__dirname, '..'));
const PAGE = '/' + encodeURIComponent(PROJ_DIR) + '/index.html';

const MIME = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.mjs': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.svg': 'image/svg+xml',
  '.woff': 'font/woff',
  '.woff2': 'font/woff2',
  '.ttf': 'font/ttf',
  '.pem': 'text/plain',
};

function proxy(req, res) {
  const target = UPSTREAM + req.url;
  const headers = Object.assign({}, req.headers);
  headers.host = 'office.univer.ai';
  headers.origin = UPSTREAM;
  if (headers.referer) headers.referer = UPSTREAM + '/';
  // 上游是 https，客户端到我们是 https；把 cookie 原样带上（含 showcase_visitor_session）
  const p = https.request(target, { method: req.method, headers }, (pr) => {
    const h = Object.assign({}, pr.headers);
    // 不能删 content-encoding：上游返回 gzip，浏览器要靠这个头解压；
    // 删了会把压缩字节当明文喂给 JSON.parse（表现为 import 静默返回 undefined）。
    // set-cookie 里的 Domain 若是 office.univer.ai 要摘掉，否则本机存不下
    if (h['set-cookie']) {
      h['set-cookie'] = h['set-cookie'].map((c) =>
        c.replace(/;\s*Domain=[^;]+/i, '').replace(/;\s*Secure/i, '')
      );
    }
    res.writeHead(pr.statusCode, h);
    pr.pipe(res);
  });
  p.on('error', (e) => {
    console.error('[proxy error]', e.message);
    if (!res.headersSent) res.writeHead(502, { 'content-type': 'application/json' });
    res.end(JSON.stringify({ error: 'proxy failed: ' + e.message }));
  });
  req.pipe(p);
}

// 预压缩缓存：vendor 里 4 个大包合计 41M（univer-pro.bundle.js 单个 25.1M），
// gzip 后 10.3M（实测）。不缓存的话每次刷新都要重压 25M，CPU 要烧一秒多，
// 别人第一次打开更是干等。只缓存压完 >1M 的，小文件压起来本来就快、不必占内存。
const GZ_CACHE = new Map();

function gzipBuf(file, st, cb) {
  const hit = GZ_CACHE.get(file);
  if (hit && hit.mtimeMs === st.mtimeMs) return cb(null, hit.buf);
  const chunks = [];
  fs.createReadStream(file)
    .pipe(zlib.createGzip({ level: 6 }))
    .on('data', (c) => chunks.push(c))
    .on('end', () => {
      const buf = Buffer.concat(chunks);
      if (buf.length > 1 << 20) GZ_CACHE.set(file, { mtimeMs: st.mtimeMs, buf });
      cb(null, buf);
    })
    .on('error', cb);
}

// ---------- 本机 Office 文件转换（@univerjs-pro/exchange-node） ----------
// 把 xlsx ↔ unit data 的转换从 office.univer.ai 挪到本进程：
//   POST /local-exchange/import?name=xx.xlsx   请求体=文件字节，返回 {ms, unit}
//   POST /local-exchange/export                请求体=wb.save() 的 JSON，返回 xlsx 字节
//   GET  /local-exchange/quota                 导出额度（导出会消耗授权额度，导入不消耗）
//   GET  /local-exchange/ping                  存活探针
// 转换器是本地原生二进制（tools/local-exchange/node_modules/...-win32-x64-msvc），不出网。
const LOCAL_EX = path.join(__dirname, 'local-exchange');
let bridgePromise = null;
let exchangeReady = null;

function readLicenseFromJs() {
  try {
    const s = fs.readFileSync(path.join(__dirname, '..', 'js', 'license.js'), 'utf8');
    const a = /UNIVER_LICENSE\s*=\s*"([^"]+)"/.exec(s);
    const b = /UNIVER_LICENSE_KEY\s*=\s*"([^"]+)"/.exec(s);
    if (a && b) return { license: a[1], licenseKey: b[1] };
  } catch (e) {}
  return null;
}

function getBridge() {
  if (!bridgePromise) {
    bridgePromise = import(url.pathToFileURL(path.join(LOCAL_EX, 'bridge.mjs')).href);
  }
  return bridgePromise;
}

async function initExchange() {
  if (exchangeReady) return exchangeReady;
  exchangeReady = (async () => {
    const b = await getBridge();
    const lic = readLicenseFromJs();
    if (lic) await b.configureExchange(lic);
    const q = await b.getExportQuota().catch((e) => ({ error: e.code || e.message }));
    console.log('[exchange] 本地转换就绪 ' + (lic ? '（已用 js/license.js 的授权）' : '（未配置授权，导出走 Free）') + ' 额度: ' + JSON.stringify(q));
    return b;
  })();
  return exchangeReady;
}

function readBody(req, limit = 96 << 20) {
  return new Promise((resolve, reject) => {
    const chunks = [];
    let size = 0;
    req.on('data', (c) => {
      size += c.length;
      if (size > limit) { reject(new Error('请求体过大（上限 96MB）')); req.destroy(); return; }
      chunks.push(c);
    });
    req.on('end', () => resolve(Buffer.concat(chunks)));
    req.on('error', reject);
  });
}

async function localExchange(req, res, u) {
  const sendJson = (code, obj) => {
    res.writeHead(code, { 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store' });
    res.end(JSON.stringify(obj));
  };
  try {
    if (u.pathname === '/local-exchange/ping') return sendJson(200, { ok: true, ready: !!exchangeReady });
    const b = await initExchange();
    if (u.pathname === '/local-exchange/quota') return sendJson(200, await b.getExportQuota());

    if (u.pathname === '/local-exchange/import') {
      const buf = await readBody(req);
      const name = new URLSearchParams(u.query || '').get('name') || 'import.xlsx';
      const { unit, ms } = await b.importSheet(buf, name);
      res.writeHead(200, { 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store' });
      return res.end(JSON.stringify({ ok: true, ms, unit }));
    }

    if (u.pathname === '/local-exchange/export') {
      const unit = JSON.parse((await readBody(req)).toString('utf8'));
      const { buf, ms } = await b.exportSheet(unit);
      res.writeHead(200, {
        'content-type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'content-length': buf.length,
        'cache-control': 'no-store',
        'x-export-ms': String(ms),
      });
      return res.end(buf);
    }

    return sendJson(404, { ok: false, error: '未知路由 ' + u.pathname });
  } catch (e) {
    console.error('[exchange] ' + u.pathname + ' 失败:', e.code || '', e.message);
    return sendJson(500, { ok: false, code: e.code || '', error: e.message });
  }
}

function handle(req, res) {
  const u = url.parse(req.url);
  if (u.pathname.startsWith('/local-exchange/')) return localExchange(req, res, u);
  if (u.pathname.startsWith('/universer-api/')) return proxy(req, res);

  let p = decodeURIComponent(u.pathname);
  // 只输根地址也要能进页面：ROOT 是工程的上一级，根目录本身没有 index.html。
  // 这里必须**302 跳转**，不能把 index.html 的字节直接吐在 / 上——页面里的
  // vendor/、js/ 都是相对路径，URL 停在 / 时会去找 /vendor/... 直接 404，
  // 结果是"页面有样式、两侧全空白"（样例：js/app.js 404 → 引擎永远不初始化）。
  if (p === '/' || p === '/index.html') {
    // 查询串必须带上：?module=print&sample=… 这类参数（模块/样本/精度）全靠它
    res.writeHead(302, { location: PAGE + (u.search || ''), 'cache-control': 'no-store' });
    return res.end();
  }
  if (p.endsWith('/')) p += 'index.html';
  // 浏览器自动请求的 favicon 不挡道（否则控制台永远挂一条 404，容易和真错误混在一起）
  if (p === '/favicon.ico') { res.writeHead(204); return res.end(); }
  const file = path.join(ROOT, p);
  if (!file.startsWith(ROOT)) {
    res.writeHead(403);
    return res.end('forbidden');
  }
  fs.stat(file, (err, st) => {
    if (err || !st.isFile()) {
      res.writeHead(404, { 'content-type': 'text/plain; charset=utf-8' });
      return res.end('404 ' + p);
    }
    const mime = MIME[path.extname(file).toLowerCase()] || 'application/octet-stream';
    // 只压文本类：xlsx / ttf / png 本身已是压缩格式，再压一遍只会更大
    const gzOk = /\bgzip\b/.test(String(req.headers['accept-encoding'] || ''))
      && st.size > 1024
      && /^(?:text\/|application\/(?:json|javascript|x-javascript)|image\/svg)/.test(mime);
    if (gzOk) {
      return gzipBuf(file, st, (e, buf) => {
        if (e) {
          res.writeHead(500, { 'content-type': 'text/plain; charset=utf-8' });
          return res.end('500 gzip ' + e.message);
        }
        // 压缩后长度变了，不能再发原始的 content-length，要发压完的
        res.writeHead(200, {
          'content-type': mime,
          'content-encoding': 'gzip',
          vary: 'accept-encoding',
          'content-length': buf.length,
          'cache-control': 'no-cache',
        });
        res.end(buf);
      });
    }
    res.writeHead(200, {
      'content-type': mime,
      'content-length': st.size,
      'cache-control': 'no-cache',
    });
    fs.createReadStream(file).pipe(res);
  });
}

// 局域网访问时要告诉别人该用哪个地址，否则只有 127.0.0.1 等于没说
function lanAddresses() {
  const out = [];
  const nets = os.networkInterfaces();
  Object.keys(nets).forEach((name) => {
    (nets[name] || []).forEach((n) => {
      if (n.family === 'IPv4' && !n.internal) out.push({ name, addr: n.address });
    });
  });
  return out;
}

const useHttps = fs.existsSync(CERT) && fs.existsSync(KEY);
// 0.0.0.0 是"监听所有网卡"，浏览器打不开，本机自用的地址仍旧写 127.0.0.1
const SELF = HOST === '0.0.0.0' ? '127.0.0.1' : HOST;
const PAGE_URL = (useHttps ? 'https' : 'http') + '://' + SELF + ':' + PORT + PAGE;

const server = useHttps
  ? https.createServer({ cert: fs.readFileSync(CERT), key: fs.readFileSync(KEY) }, handle)
  : http.createServer(handle);

// 端口占用是最常见的启动失败，不要吐一整屏堆栈，给一句能照着做的提示
server.on('error', (e) => {
  console.error('');
  if (e.code === 'EADDRINUSE') {
    // 先确认占着端口的是不是"另一个自己"：是的话不用重启，直接打开地址就行
    const probe = (useHttps ? https : http).get(
      { host: '127.0.0.1', port: PORT, path: '/local-exchange/ping', rejectUnauthorized: false, timeout: 1500 },
      (r) => {
        r.resume();
        if (r.statusCode === 200) {
          console.error('[已在运行] 端口 ' + PORT + ' 上已经有一份对比工程在跑，不用再启动。');
          console.error('  直接打开： ' + (useHttps ? 'https' : 'http') + '://127.0.0.1:' + PORT + PAGE);
        } else {
          console.error('[启动失败] 端口 ' + PORT + ' 被别的程序占用（返回 ' + r.statusCode + '）。');
          console.error('  换个端口： node tools/serve.js ' + (PORT + 1) + ' --open');
        }
        console.error('');
        process.exit(1);
      }
    );
    probe.on('error', () => {
      console.error('[启动失败] 端口 ' + PORT + ' 已被占用（可能上次的服务还没关）。');
      console.error('  换个端口启动：  node tools/serve.js ' + (PORT + 1) + ' --open');
      console.error('  或查谁占着：    netstat -ano | findstr :' + PORT);
      console.error('  或直接双击 start.cmd（会自动找空闲端口）');
      console.error('');
      process.exit(1);
    });
    probe.on('timeout', () => { probe.destroy(); });
    return;
  } else if (e.code === 'EACCES') {
    console.error('[启动失败] 端口 ' + PORT + ' 无权限（1024 以下需要管理员）。请换一个 1024 以上的端口。');
  } else {
    console.error('[启动失败] ' + e.message);
  }
  console.error('');
  process.exit(1);
});

server.listen(PORT, HOST, () => {
  console.log('');
  if (!useHttps) {
    console.log('  [HTTP 模式] 缺少 tools/cert.pem，exchange 会话建不起来（导入导出会 401，只够看 UI）');
  }
  console.log('  对比工程: ' + PAGE_URL);
  if (HOST !== '127.0.0.1') {
    // 只有绑到 0.0.0.0 / 具体网卡时，局域网里的别人才够得着
    const list = lanAddresses();
    if (list.length) {
      console.log('');
      console.log('  局域网地址（发给同事，同一网络下直接打开）：');
      list.forEach((a) => {
        console.log('    ' + (useHttps ? 'https' : 'http') + '://' + a.addr + ':' + PORT + PAGE + '    [' + a.name + ']');
      });
      console.log('  证书是自签的：对方浏览器会先拦一次，点「高级 → 继续前往」即可；');
      console.log('  Edge/Chrome 若只给空白页，在该标签页敲 thisisunsafe 也能进。');
    } else {
      console.log('  [提示] 没找到局域网网卡地址，检查是否连了网络。');
    }
    console.log('');
    console.log('  Windows 防火墙首次会弹窗询问是否允许 Node.js 访问网络 —— 要选「允许」，');
    console.log('  否则同事连不上（专用网络勾上即可，不必开公用网络）。');
  }
  if (useHttps) console.log('  自签证书：浏览器首次会提示"不安全"，点"继续访问"即可');
  console.log('  Office 转换: /local-exchange/*  → 本机 @univerjs-pro/exchange-node（不出网）');
  console.log('  （备用）exchange 代理: /universer-api/* -> ' + UPSTREAM + ' —— 页面默认不走它');
  console.log('  停止服务：Ctrl+C');
  console.log('');
  // 预热转换器：第一次 import 要加载原生绑定，提前加载好，免得页面上第一次导入看起来特别慢
  initExchange().catch((e) => console.error('[exchange] 预热失败：' + (e.code || '') + ' ' + e.message));
  if (OPEN) exec('start "" "' + PAGE_URL + '"', { shell: 'cmd.exe' }, () => {});
});
