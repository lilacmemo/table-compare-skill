// 量图表尺寸：导入后逐表读每个图表对象的 size（Univer 侧同时读 position 判断是否越界）
const { chromium } = require('playwright');
const BASE = 'https://127.0.0.1:8124/' + encodeURIComponent('对比工程') + '/index.html?autoload=0';
(async () => {
  const b = await chromium.launch({ channel: 'msedge', headless: true });
  const ctx = await b.newContext({ ignoreHTTPSErrors: true, viewport: { width: 1680, height: 1000 } });
  const p = await ctx.newPage();
  await p.goto(BASE, { waitUntil: 'networkidle' });
  await p.waitForFunction(() => window.APP && APP.booted === true, null, { timeout: 90000 });
  await p.evaluate(() => APP.importOne('uni', 'samples/Excel原生图表效果.xlsx', 'charts.xlsx'));
  await p.waitForTimeout(6000);
  const r = await p.evaluate(() => {
    const wb = APP.uni.getActiveWorkbook();
    const rows = [];
    wb.getSheets().forEach((s) => {
      let charts = [];
      try { charts = s.getCharts() || []; } catch (e) {}
      charts.forEach((c) => {
        const i = c.getInfo ? c.getInfo() : {};
        rows.push({
          sheet: s.getSheetName(),
          w: (i.size && i.size.width) || null,
          h: (i.size && i.size.height) || null,
          unit: (i.size && i.size.unit) || null,
          x: (i.position && i.position.x) || null,
          y: (i.position && i.position.y) || null,
        });
      });
    });
    const hs = rows.map((r) => r.h).filter((v) => typeof v === 'number');
    const tiny = rows.filter((r) => typeof r.h === 'number' && r.h < 20).length;
    return { count: rows.length, tiny, min: Math.min(...hs), max: Math.max(...hs), sample: rows.slice(0, 6) };
  });
  console.log(JSON.stringify(r, null, 1));
  await b.close();
})();
