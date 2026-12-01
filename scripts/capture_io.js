// 导入 / 导出兼容性抓取
//   NODE_PATH=../poc-compare/node_modules node tools/capture_io.js [module...] [--rt]
// 产物：
//   out/shots/<module>-<side>.png        导入后的渲染截图（SJS / Univer）
//   out/shots/<module>-<side>-rt.png     [仅 --rt] 导出文件重新打开后的截图（往返验证）
//   out/export/<module>-<side>.xlsx      各自导出的文件（用于 XML 级差异比对）
//   out/data/<module>-io.json            导入耗时、渲染等待、对象计数、导出字节数/耗时
//
// 默认**单次导入**：每个引擎只喂一次样本，导入耗时、截图、统计、导出都取自这一次。
// 加 --rt 才会把刚导出的 xlsx 再喂回去重开一次（每侧多一次导入），
// 只为生成 -io-roundtrip.png 那种"导出也保真"的取证图；不需要时别开，白花一倍时间。
const { chromium } = require('playwright');
const fs = require('fs');
const path = require('path');

const ARGV = process.argv.slice(2);
const WITH_RT = ARGV.includes('--rt');
const MODS = ARGV.filter((a) => !a.startsWith('--'));
const TARGETS = MODS.length ? MODS : ['charts', 'print', 'worksheet', 'format', 'table', 'formula'];
const BASE = 'https://127.0.0.1:8124/' + encodeURIComponent('对比工程') + '/index.html';
// SHOT_VIEWPORT=1600x1500  截"整页区块"时把窗口拉高，两侧才有足够行可见
// SHOT_SOLO=1              点面板右上角「全屏」，让单侧独占宽度再截（默认两侧各半屏，字太小）
// SHOT_SUFFIX=-solo        给产物加后缀，避免覆盖两侧并排那套图
const SHOT_SOLO = process.env.SHOT_SOLO === '1';
const SHOT_SUFFIX = process.env.SHOT_SUFFIX || '';
const VP = (process.env.SHOT_VIEWPORT || '1680x1000').split('x').map(Number);
const ROOT = path.join(__dirname, '..');
const SHOTS = path.join(ROOT, 'out', 'shots');
const EXPD = path.join(ROOT, 'out', 'export');
const DATA = path.join(ROOT, 'out', 'data');

const saveDataUrl = (dataUrl, file) => {
  const b64 = String(dataUrl).replace(/^data:[^,]+,/, '');
  fs.writeFileSync(file, Buffer.from(b64, 'base64'));
};

// 摘掉评测版夹带的授权提示表（正版无此表）。实现见 tools/strip_eval_sheet.py，
// 失败只告警不中断——导出件本身已落盘，后面的对账会立刻暴露没摘干净。
const stripEvalSheet = (file) => {
  const r = require('child_process').spawnSync(
    'python', [path.join(__dirname, 'strip_eval_sheet.py'), file], { encoding: 'utf-8' });
  if (r.status !== 0) {
    console.warn('  [warn] 授权表摘除失败：', (r.stderr || r.stdout || '').trim().slice(0, 200));
    return false;
  }
  return true;
};

// 让两边都停在**同一张表**的 A1、适应窗口，截图才可比
// 坑 1：setActiveSheet(sheet 对象) 在这版里不刷新画布，要用 setActiveSheetIndex
// 坑 2：图表样本两家的表顺序不同（SJS 首表"组合图"、Univer 首表"新式图表"），
//       必须按**表名**对齐，不能各取第 0 张
// 坑 3：SpreadJS 试用版会把 "Evaluation Version" 授权提示表插在**第一张**（导出文件里也有），
//       直接 setActiveSheetIndex(0) 会截到那张空白授权页 —— 必须跳过它
const isEvalSheet = (n) => /evaluation/i.test(String(n || ''));

const alignViews = (page, wantName) => page.evaluate((want) => {
  const isEval = (n) => /evaluation/i.test(String(n || ''));
  let first = want || null;
  try {
    const sp = APP.sjs;
    const n = sp.getSheetCount();
    let idx = -1;
    if (first) {
      for (let i = 0; i < n; i++) { if (sp.getSheet(i).name() === first) { idx = i; break; } }
    }
    if (idx < 0) {
      for (let i = 0; i < n; i++) {
        const nm = sp.getSheet(i).name();
        if (!isEval(nm)) { idx = i; first = nm; break; }
      }
    }
    if (idx < 0) idx = 0;
    sp.setActiveSheetIndex(idx);
    const sh = sp.getSheet(idx);
    first = first || sh.name();
    sh.setActiveCell(0, 0);
    // 视口复位有两个坑：
    // ① setActiveCell 只移焦点，不回滚视口；
    // ② 有冻结行时（公式样本冻结 4 行），showCell(0,0) 作用在冻结区，滚不动下面的滚动视口，
    //    要把**第一个非冻结行**顶到顶部才行（实测 viewportTopRow(1) 从 243 变 4）。
    // 另外 xlsx 里存了上次的滚动位置，SpreadJS 会还原（Univer 不还原），不复位两边截图就对不上。
    try {
      const fr = sh.frozenRowCount ? sh.frozenRowCount() : 0;
      sh.showRow(fr, GC.Spread.Sheets.VerticalPosition.top);
      sh.showColumn(0, GC.Spread.Sheets.HorizontalPosition.left);
    } catch (e) {}
    // 截图前把缩放压到 80%，否则整页区块截不全。
    // 但 zoom 是**工作簿状态**，改了会跟着导出件一起写进 xlsx（sheetView@zoomScale），
    // 让「导出前后逐属性对账」凭空多出一条 100 → 80 的假差异。
    // 所以先把原值记下来，截完图、导出前再还原（restoreView）。
    window.__sjsZoomMap = window.__sjsZoomMap || {};
    if (!(first in window.__sjsZoomMap)) window.__sjsZoomMap[first] = sh.zoom();
    sh.zoom(0.8);
  } catch (e) {}
  try {
    const wb = APP.uni.getActiveWorkbook();
    const target = (first && wb.getSheetByName(first)) || wb.getSheets()[0];
    wb.setActiveSheet(target);
    target.getRange('A1').activate();
  } catch (e) {}
  window.__alignedSheet = first;
}, wantName || null);

// 还截图时改过的视图状态（目前只有 zoom），必须在导出前调，
// 否则「为截图而做的调整」会被写进导出件，变成假差异。
const restoreView = (page) => page.evaluate(() => {
  try {
    const sp = APP.sjs;
    const map = window.__sjsZoomMap || {};
    for (let i = 0; i < sp.getSheetCount(); i++) {
      const sh = sp.getSheet(i);
      const z = map[sh.name()];
      if (z != null) sh.zoom(z);
    }
  } catch (e) {}
});

// 数一遍两侧的工作表名，用来取证「导出的文件里到底多没多表」
const sheetNames = (page, side) => page.evaluate((s) => {
  try {
    if (s === 'sjs') {
      const sp = APP.sjs, out = [];
      for (let i = 0; i < sp.getSheetCount(); i++) out.push(sp.getSheet(i).name());
      return out;
    }
    const wb = APP.uni.getActiveWorkbook();
    return wb.getSheets().map((x) => x.getSheetName());
  } catch (e) { return null; }
}, side);

// 截图：默认直截面板；SHOT_SOLO 时先点「全屏」让一侧独占，截完按 Esc 还原
async function shotPane(page, side, file) {
  if (SHOT_SOLO) {
    await page.evaluate((s) => {
      const b = document.querySelector('.solo[data-solo="' + s + '"]');
      if (b) b.click();
    }, side);
    await page.waitForTimeout(1000);
  }
  await page.locator(side === 'sjs' ? '#paneSjs' : '#paneUni').screenshot({ path: file });
  if (SHOT_SOLO) {
    await page.keyboard.press('Escape');
    await page.waitForTimeout(800);
  }
}

(async () => {
  [SHOTS, EXPD, DATA].forEach((d) => fs.mkdirSync(d, { recursive: true }));
  const browser = await chromium.launch({ channel: 'msedge', headless: true });
  const ctx = await browser.newContext({ ignoreHTTPSErrors: true, viewport: { width: VP[0], height: VP[1] } });
  const page = await ctx.newPage();
  page.on('pageerror', (e) => console.log('PAGEERR', String(e).slice(0, 160)));

  const all = {};
  for (const mod of TARGETS) {
    process.stdout.write('\n=== ' + mod + ' ===\n');
    await page.goto(BASE + '?module=' + mod, { waitUntil: 'domcontentloaded', timeout: 120000 });
    for (let i = 0; i < 120; i++) {
      const ok = await page.evaluate(() => window.APP && APP.booted && APP.ready.sjs && APP.ready.uni);
      if (ok) break;
      await page.waitForTimeout(1000);
    }
    for (let i = 0; i < 120; i++) {
      const done = await page.evaluate(() => !!(APP.lastImport && APP.lastImport.sjs && APP.lastImport.uni));
      if (done) break;
      await page.waitForTimeout(1000);
    }
    const info = await page.evaluate(() => ({ sample: APP.sample && APP.sample.name, imp: APP.lastImport }));
    if (!info.imp.uni && !info.imp.sjs) { console.log('  导入失败，跳过'); continue; }
    // lastImport 里存的是 { ms, waitMs, name }，别把对象直接打进日志
    const im = (s) => (info.imp[s] ? info.imp[s].ms + 'ms' + (info.imp[s].waitMs ? '(+渲染 ' + info.imp[s].waitMs + 'ms)' : '') : '失败');
    console.log('  样本', info.sample, '| 单次导入 SJS', im('sjs'), '/ Univer', im('uni'));

    // 让两边都停在**同一张表**的 A1、适应窗口，截图才可比（对齐逻辑见文件顶部 alignViews）
    await alignViews(page, process.env.SHOT_SHEET || null);
    await page.waitForTimeout(1600);

    await shotPane(page, 'sjs', path.join(SHOTS, mod + '-sjs' + SHOT_SUFFIX + '.png'));
    await shotPane(page, 'uni', path.join(SHOTS, mod + '-uni' + SHOT_SUFFIX + '.png'));

    const stats = await page.evaluate(() => ({ sjs: APP.statsSjs(), uni: APP.statsUni() }));

    // 导出（顺手计时：只量 export 调用本身，不含写盘）
    await restoreView(page);   // 先把截图改过的 zoom 还原，导出件才只反映导入结果
    const exp = {};
    for (const side of ['sjs', 'uni']) {
      const t0 = Date.now();
      try {
        const u = await page.evaluate((s) => (s === 'sjs' ? APP.exportSjs() : APP.exportUni()), side);
        const ms = Date.now() - t0;
        const f = path.join(EXPD, mod + '-' + side + '.xlsx');
        saveDataUrl(u, f);
        // 评测版导出会在包里夹一张「Evaluation Version」授权提示表（正版没有），
        // 留着它会造出三重假差异：表数 +1、activeTab 偏一位、局部名称 localSheetId 全部 +1。
        // 导出后立刻按正版口径摘掉，后面的 XML 对账与往返读回都走干净件。
        if (side === 'sjs') stripEvalSheet(f);
        exp[side] = { file: f, bytes: fs.statSync(f).size, ms };
      } catch (e) { exp[side] = { error: String(e.message).slice(0, 200) }; }
    }
    console.log('  导出 SJS', exp.sjs.bytes || exp.sjs.error, '(', exp.sjs.ms || '-', 'ms)',
      '| Univer', exp.uni.bytes || exp.uni.error, '(', exp.uni.ms || '-', 'ms)');

    // 导出侧取证（可选）：把各家刚导出的 xlsx 重新打开，单独截图。
    // 这一步回答的是「导出的文件本身还能不能读、内容还在不在」，
    // 和上面的「导入后视图」合起来才是完整的导入 / 导出两个环节。默认关闭。
    const rt = {};
    const wantSheet = await page.evaluate(() => window.__alignedSheet || null);
    for (const side of (WITH_RT ? ['sjs', 'uni'] : [])) {
      if (!(exp[side] && exp[side].file)) { rt[side] = { error: '导出失败，跳过' }; continue; }
      const rel = 'out/export/' + mod + '-' + side + '.xlsx';
      try {
        // 注意：page.evaluate 只接受**一个**参数，多参会抛 "Too many arguments"
        // 用 importOne 的**返回值**当导入耗时（那是纯导入时间），不要用外面包一圈 Date.now
        const ms = await page.evaluate(({ s, u }) => APP.importOne(s, u, u), { s: side, u: rel });
        // 按第一次导入时对齐的那张表来对，避开试用版插在最前面的授权提示表
        await alignViews(page, wantSheet);
        await page.waitForTimeout(1600);
        const shot = mod + '-' + side + '-rt.png';
        await page.locator(side === 'sjs' ? '#paneSjs' : '#paneUni')
          .screenshot({ path: path.join(SHOTS, shot) });
        const st = await page.evaluate(
          (s) => (s === 'sjs' ? APP.statsSjs() : APP.statsUni()), side);
        const names = await sheetNames(page, side);
        rt[side] = {
          ms, shot,
          totals: (st && st.totals) || null,
          sheets: names ? names.length : null,
          // 导出文件里是否夹带试用版授权表（SpreadJS 独有，正式授权版不会有）
          evalSheet: names ? names.filter(isEvalSheet) : null,
          sheetNames: names ? names.slice(0, 3) : null,
        };
        console.log('  往返 ' + side + ' 重开成功', ms + 'ms', shot,
          '表数', names ? names.length : '?',
          names && names.filter(isEvalSheet).length ? '（含授权提示表）' : '');
      } catch (e) {
        rt[side] = { error: String(e.message).slice(0, 200) };
        console.log('  往返 ' + side + ' 失败：', String(e.message).slice(0, 160));
      }
    }

    all[mod] = { sample: info.sample, importMs: info.imp, stats, export: exp };
    if (WITH_RT) all[mod].roundtrip = rt;
    fs.writeFileSync(path.join(DATA, mod + '-io.json'), JSON.stringify(all[mod], null, 1), 'utf8');
  }
  // 合并写入：单模块重跑不能把别的模块结果冲掉（compose 的页脚统计依赖它）
  const allFile = path.join(DATA, '_io-all.json');
  let merged = {};
  try { merged = JSON.parse(fs.readFileSync(allFile, 'utf8')); } catch (e) {}
  Object.assign(merged, all);
  fs.writeFileSync(allFile, JSON.stringify(merged, null, 1), 'utf8');
  console.log('\n写出 out/data/_io-all.json（本次 ' + Object.keys(all).length + ' 个模块，累计 ' + Object.keys(merged).length + ' 个，'
    + (WITH_RT ? '含往返' : '单次导入') + '）');
  await browser.close();
})().catch((e) => { console.error(e); process.exit(1); });
