// 通用用例跑批：打开对比台 → 跑指定模块 → 落盘 JSON
//   NODE_PATH=../poc-compare/node_modules node tools/run_cases.js charts
//   node tools/run_cases.js charts --no-sample     不导入样本（纯 API 用例）
//   node tools/run_cases.js formula            SpreadJS 默认按 CALC_PRECISION=15 跑（与 Excel 同一把尺子）
//   node tools/run_cases.js formula --prec-default   退回引擎默认精度（只用于复现历史数据）
//   node tools/run_cases.js pivot --uni=remote        Univer 导入走远程 exchange 服务（对照本机转换器）
const { chromium } = require('playwright');
const fs = require('fs');
const path = require('path');

const MOD = process.argv[2] || 'charts';
const NO_SAMPLE = process.argv.includes('--no-sample');
// 精度模式必须显式传进 URL：app.js 的规则是"URL 没带 prec 就按 15 算"，
// 早先这里只把 PREC 置 null 而不给参数，app.js 照样按 15 跑，落盘的 env 却写 default
// —— 数据和标签对不上。现在把模式串直接写进 URL，boot 后再断言一次。
const PREC_MODE = process.argv.includes('--prec-default') ? 'default' : '15';
const PREC = PREC_MODE === 'default' ? null : 15;
const UNI_REMOTE = process.argv.includes('--uni=remote');
// --raw：Univer 侧改用 getRawValues()（默认 getValues() 只回 12 位有效数字），落盘到 *-raw-* 文件不覆盖正式数据
const RAW = process.argv.includes('--raw')
// --uni=131：把 Univer 切回冻结的 1.3.1 bundle（页面按 ?uni=131 换脚本）。判词锚在哪一版，复跑就必须带哪个版本。
const UNI_ARG = (process.argv.find((a) => a.indexOf('--uni=') === 0) || '');
const UNI_V = UNI_ARG.split('=')[1] || '';
// env 里的版本标签必须跟着实际加载的 bundle 走。原先写死 '1.3.1 Pro (local bundle)'，
// 后来默认切到 1.5.0 也没改，于是 1.5.0 的跑批数据一路标着 1.3.1 —— 溯源直接失效。
const UNI_LABEL = UNI_V === '131' ? '1.3.1 Pro (local bundle)'
  : UNI_V === 'base' ? '1.5.0 Pro (local bundle, 无表 UI)'
  : '1.5.0 Pro + sheets-table-ui (local bundle)';
const BASE = 'https://127.0.0.1:8124/' + encodeURIComponent('对比工程') + '/index.html';
const OUT = path.join(__dirname, '..', 'out', 'data');

(async () => {
  fs.mkdirSync(OUT, { recursive: true });
  const browser = await chromium.launch({ channel: 'msedge', headless: true });
  const ctx = await browser.newContext({ ignoreHTTPSErrors: true, viewport: { width: 1680, height: 1000 } });
  // 剪贴板权限：Univer 的 copy()/paste() 走系统剪贴板（navigator.clipboard.read），
  // 不授权会直接报 "Read permission denied"，看上去像"没有粘贴能力"。
  await ctx.grantPermissions(['clipboard-read', 'clipboard-write'], { origin: 'https://127.0.0.1:8124' });
  const page = await ctx.newPage();
  const errs = [];
  page.on('pageerror', (e) => errs.push('PAGEERROR ' + String(e).slice(0, 200)));
  page.on('console', (m) => { if (m.type() === 'error') errs.push(m.text().slice(0, 200)); });

  const url = BASE + '?module=' + MOD + (NO_SAMPLE ? '&autoload=0' : '') + '&prec=' + PREC_MODE + (UNI_REMOTE ? '&uni=remote' : '') + (RAW ? '&raw=1' : '') + (UNI_V ? '&uni=' + UNI_V : '');
  await page.goto(url, { waitUntil: 'domcontentloaded', timeout: 120000 });
  for (let i = 0; i < 120; i++) {
    const ok = await page.evaluate(() => window.APP && APP.booted && APP.ready.sjs && APP.ready.uni);
    if (ok) break;
    await page.waitForTimeout(1000);
  }
  const boot = await page.evaluate(() => ({ sjs: APP.ready.sjs, uni: APP.ready.uni, anon: APP.anonUser || null }));
  console.log('boot', JSON.stringify(boot));

  // 精度自检：拿不到或对不上就直接退出，别让"标签是 default、实际跑 15"的数据蒙混落盘
  const actualPrec = await page.evaluate(() => (window.APP && APP.calcPrecision != null) ? APP.calcPrecision : 'default');
  console.log('calcPrecision 实际生效值 =', actualPrec, '（期望', PREC_MODE === 'default' ? 'default' : 15, '）');
  if (String(actualPrec) !== String(PREC_MODE === 'default' ? 'default' : 15)) {
    console.log('精度不符，终止');
    await browser.close();
    process.exit(1);
  }

  // 等样本导入完成（图表探针会在工作簿里加临时表，必须先让导入落定）
  if (!NO_SAMPLE) {
    for (let i = 0; i < 90; i++) {
      const done = await page.evaluate(() => !!(APP.lastImport && APP.lastImport.sjs && APP.lastImport.uni));
      if (done) break;
      await page.waitForTimeout(1000);
    }
    const imp = await page.evaluate(() => APP.lastImport);
    console.log('import', JSON.stringify(imp));
  }

  const t0 = Date.now();
  // force：公式/工作表/格式在界面上是「只导入」（客户不能误点几分钟的跑批），
  // 跑批脚本必须能过这道 UI 闸门，否则报告里写的复现命令是跑不出东西的。
  const summary = await page.evaluate(async (m) => await APP.runCases(m, { force: true }), MOD);
  const secs = ((Date.now() - t0) / 1000).toFixed(1);
  if (!summary) { console.log('没有结果'); await browser.close(); process.exit(1); }

  const payload = {
    module: MOD,
    at: new Date().toISOString(),
    env: {
      sjs: await page.evaluate(() => (window.GC && GC.Spread && GC.Spread.Sheets.Version) ? GC.Spread.Sheets.Version.getProductVersion() : 'unknown'),
      univer: UNI_LABEL,
      browser: 'msedge headless',
      calcPrecision: PREC_MODE === 'default' ? 'default' : PREC,
    },
    ...summary,
  };

  // 打印模块另挂一组元素层数字（21 项三档判定）。**只挂不改**：
  // 元素层是画面判定、判不了自动化，由 tools/build_print_matrix_verdict.py 从
  // out/data/print-matrix-items.json 生成。写进同一个文件是为了"报告里的两组数
  // 出自同一次跑批"，而不是把两个分母合成一个。
  if (MOD === 'print') {
    const vf = path.join(OUT, 'print-matrix-verdict.json');
    if (fs.existsSync(vf)) {
      const v = JSON.parse(fs.readFileSync(vf, 'utf8'));
      payload.elements = { total: v.items.length, sample: v.sample, at: v.at, summary: v.summary, by_group: v.by_group };
      console.log('元素层（不并入上面的 35 项）', JSON.stringify(v.summary.sjs), JSON.stringify(v.summary.uni));
    } else {
      console.log('元素层数据缺失：先跑 python tools/build_print_matrix_verdict.py');
    }
  }
  const file = path.join(OUT, MOD + (PREC_MODE === 'default' ? '-pdefault' : '') + (UNI_REMOTE ? '-remote' : '') + (RAW ? '-raw' : '') + '-cases.json');
  fs.writeFileSync(file, JSON.stringify(payload, null, 1), 'utf8');
  console.log('用时', secs + 's', '总项', summary.total);
  console.log('SpreadJS', JSON.stringify(summary.sjs), 'Univer', JSON.stringify(summary.uni));
  console.log('FAIL 明细：');
  for (const r of summary.results) {
    if (r.sjs !== 'PASS' || r.uni !== 'PASS') console.log(' ', r.id, r.name, '|', r.sjs, r.uni, '|', r.note.slice(0, 160));
  }
  console.log('写出', file);
  if (errs.length) console.log('页面错误', errs.slice(0, 5));
  await browser.close();
})().catch((e) => { console.error(e); process.exit(1); });
