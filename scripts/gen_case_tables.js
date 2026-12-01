// 把 out/data/<module>-cases.json 的逐条结果生成 md 表格，追加为对应文档的「附录 A」
//   node tools/gen_case_tables.js            六个模块全刷
//   node tools/gen_case_tables.js format     只刷一个
//
// 为什么要有这一步：§4 只给分组通过率，客户/销售追问"哪个 case 没过"时无法当场回答。
// 附录 A 与 §4 同源（都来自 cases.json），不会出现两份数字打架。
const fs = require('fs');
const path = require('path');

const ROOT = path.join(__dirname, '..');
const DATA = path.join(ROOT, 'out', 'data');
const DOCS = path.join(ROOT, 'docs');
const MARK = '## 附录 A';

const MAP = {
  // charts 不生成附录：01-图表.md 的 §4 已经按 A~L 分节列了全部 103 项逐条表，重复会打架
  print: {
    doc: '02-打印与PDF.md', title: '打印与 PDF', unit: '项',
    note: '本模块 PASS = 该打印配置项有公开 API 且设置后读回语义一致；Univer 侧没有 getter，读回走 `BeforeSheetPrintConfirm` 事件载荷。`P5~P8` 例外：按「能力」判 PASS——打印配置无 `repeatRow/Column` 字段，能力由 `setFrozenRows/Columns` 提供（§3.3.7 有实测）。',
  },
  worksheet: { doc: '03-工作表与工作簿.md', title: '工作表 / 工作簿', unit: '项', summary: '§3' },
  format: { doc: '04-格式与条件格式.md', title: '格式与条件格式', unit: '项' },
  table: {
    doc: '05-表-排序-筛选-验证.md', title: '表 / 排序 / 筛选 / 验证', unit: '项',
    note: '本模块部分用例的说明列记录了实测读回值（如表名、区域、样式 ID），便于复核，不代表 FAIL。',
  },
  formula: {
    doc: '06-公式.md', title: '公式', unit: '个函数',
    note: '**本模块 PASS 的含义与其他模块不同**：PASS = 计算结果与 Excel oracle **一致**；FAIL = 结果不一致，或 `#NAME?` 不支持（两类在 §3.3.4.1 与 §3.3.4.2 分开统计，不要混成一个数）。表里四列值是**导入后单元格上显示的那个数**（15 位有效数字归一后的文本），不是 Excel 的 17 位存储值；`（空）` = 读回 null（如 `HYPERLINK`），`（1×1）` 这类后缀 = 实际返回形状与 Excel 不同（如 `LINEST` 只回斜率、不溢出）。',
  },
  drawing: {
    doc: '07-绘图对象.md', title: '绘图对象（图片 / 形状 / 文本框 / 超链接）', unit: '项',
    note: '分母口径：89 项中 **88 项进 SpreadJS 分母、85 项进 Univer 分母**（F9 压缩图片两侧都 NA；C8/C9/G9 是 SpreadJS 扩展，Univer 侧 NA）。B 组两侧比的是「同一种锚定效果」而非同一个 API：SpreadJS 用 `dynamicMove`/`dynamicSize` 两个布尔，Univer 用三值枚举 `SheetDrawingAnchorType`。判 FAIL 前已排除用法问题：SpreadJS 椭圆枚举是 `oval`（无 `ellipse` 键）、`shapes.group()` 必须传 Shape 对象数组、Univer `setHyperLink()` 必须带 label 才能读回。',
  },
  pivot: {
    doc: '08-数据透视表.md', title: '数据透视表（含切片器 / 透视图）', unit: '项',
    note: 'PASS = 结构可读回且按 Excel 网格锚点（`TableRange2`）逐格数值一致。纯标签文案差异（`金额合计汇总` vs `金额合计`）不计入数值判定，由 P-J-07 单列度量。P-D-05/06、P-E-04/07、P-G-03 的 FAIL 都附「新建表对照」实测（见 §2.2），用于区分「接口根本没有」与「接口有、只是导入的现成表上不生效」。',
  },
  clipboard: {
    doc: '12-剪贴板与粘贴.md', title: '剪贴板与粘贴', unit: '项', summary: '§3.1',
    note: '本模块判的是**目标区读回结果**（值 / 公式 / 格式 / 填充 / 合并 / 批注 / 验证 / 条件格式 / 行高列宽），不比错误文案、不比命令返回值——两侧失败形态不同（SpreadJS 命令返回 false、Univer 抛错、Excel 弹框），拿返回值比就成了比文案。`NA` 一律是"本引擎测不到"而非"做不到"，逐条原因见 §3.1 的 NA 构成表。J7-01 的 Univer 侧是先把前置用运行时 `protect()` 补上再判的（说明列会带 `runtime-protect`），不是拿文件里的保护态判的。',
  },
  formcontrol: {
    doc: '09-表单控件.md', title: '表单控件', unit: '项', summary: '§3.1',
    note: '本模块 Univer 侧的 FAIL 全部是"没有这层对象"，三重否证见 §3.3；它在**单元格层**的等价物（`requireCheckbox` / `requireValueInList`）在 §4.1 / §4.2 单独实测，**不进本表分母** —— 控件是浮在网格上的对象，单元格验证是单元格的一个属性，两者混在一起会同时高估 Univer 的控件能力、低估它的录入能力。C7（列表框多选）是超出 Excel 表单控件范围的一项，见 §3.2 注。',
  },
  // 公式机制篇（补充篇）：只放对象层 37 项。F6 序列化十项判的是文件写法、F7 安全三项判的是
  // "有没有这个语义"、F5 界面八项只能看图，三者分母不同，都在正文各自章节里成表，不并进这里。
  'formula-mech': {
    doc: '17-公式-机制与引用.md', title: '公式机制与引用', unit: '项', summary: '§4.1',
    note: 'PASS = 两侧执行同一段操作后，`getValue()` / `getFormula()` 的读回值与 Excel 本体一致（数值 15 位有效数字归一、错误值比英文名、日期折算 1900 序列号）。**所有读回值都是强制重算之后取的**——两家导入后都不自动重算，直接读会读到文件里的旧缓存，这一点见正文 §2.1，是历史误判的主要来源。失分全部是引擎行为差异、不是用法问题：SpreadJS 只有 F8-03（1900-02-29）；Univer 是 F1-07 / F1-09（语法不识别）、F3-01 / F4-02（同源）、F2-07 / F2-08 / F2-12 / F2-09（计算控制无对应入口）。',
  },
};

// 表格单元格里不能有竖线和换行，否则整张表错位
const cell = (s) => String(s == null ? '' : s).replace(/\|/g, '\\|').replace(/\r?\n/g, ' ').trim();

// 探针会把整段 JSON 塞进说明（`sample={"id":"tid-a1","subUnitId":"IZiV18…`）。
// subUnitId 这类字段对读者无意义，且长度会把有用的前半句挤掉，统一收成 {…}。
const tidy = (s) => String(s == null ? '' : s)
  .replace(/\{[^{}]{25,}\}/g, '{…}')
  .replace(/\{[^{}]*$/, '{…}');

// 截断时不能停在半个 JSON / 半个括号里（否则出现「（颜色须 rgb 形」这种断头句）：
// 若尾巴有未闭合的 { 或 （，就回退到它之前再收尾。
const clip = (s, n) => {
  let t = tidy(cell(s));
  if (t.length <= n) return t;
  t = t.slice(0, n);
  const cut = Math.max(t.lastIndexOf('{'), t.lastIndexOf('（'), t.lastIndexOf('“'));
  if (cut > n * 0.45) t = t.slice(0, cut);
  // 不要停在半个英文单词/字段名上（否则出现「…showHeader,sho」）
  const tail = t.match(/[A-Za-z0-9_]{2,}$/);
  if (tail) t = t.slice(0, t.length - tail[0].length).replace(/[,，;；\s]+$/, '');
  return t.replace(/[，、；：,;\s]+$/, '') + '…';
};

// ---------- 公式模块专用表 ----------
// 为什么单开一张：别的模块判"设置生效没有"，一行 PASS 就够；
// 公式判"算得对不对"，读者必须能直接看到三家各自算出了什么。
// 四列值都是**导入后单元格显示的那个数**（run_cases 已归一到 15 位有效数字），
// 不是 Excel 的 17 位存储值——两者的差别见文档 §2.1。
const ORACLE_FILE = path.join(ROOT, 'js', 'data', 'formula-oracle-v3.json');

function loadOracle() {
  if (!fs.existsSync(ORACLE_FILE)) return {};
  const o = JSON.parse(fs.readFileSync(ORACLE_FILE, 'utf8'));
  const m = {};
  (o.rows || []).forEach((r) => { m[r.name] = r; });
  return m;
}

// 与 js/cases/formula.js 的 numText/disp 同一套规则：15 位有效数字、去掉尾随 0。
// 必须同源：Excel 列若照抄 double 的 17 位（1.0471975511965976），和右边两列的 15 位
// 摆在一起会像"Excel 更准"，读者会拿这个当差异。
const SIG = 15;
function numText(x) {
  if (!isFinite(x)) return String(x);
  if (x === 0) return '0';
  let s = x.toPrecision(SIG);
  if (s.indexOf('e') >= 0) {
    const m = /^(-?[\d.]+)e([+-]\d+)$/.exec(s);
    return m ? m[1].replace(/(\.\d*?)0+$/, '$1').replace(/\.$/, '') + 'e' + m[2] : s;
  }
  if (s.indexOf('.') >= 0) s = s.replace(/0+$/, '').replace(/\.$/, '');
  return s;
}

const one = (v) => {
  if (v === null || v === undefined) return '（空）';
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (typeof v === 'number') return Number.isInteger(v) ? String(v) : numText(v);
  return String(v);
};

// 溢出块按「前 4 格 + …」展示；形状与 Excel 不一致时把实际形状标出来，
// 否则 LINEST 这种"只回斜率"会被读成"算错一位小数"
function block(vals, shape, expect, volatile) {
  if (volatile) return '（每次不同）';
  if (!vals || !vals.length) return '（空）';
  const flat = [].concat.apply([], vals);
  const empty = flat.every((v) => v === null || v === undefined);
  let s = empty ? '（空）' : flat.slice(0, 4).map(one).join('，');
  if (!empty && flat.length > 4) s += '，…';
  if (shape && expect && shape !== expect) {
    s = empty ? '（空 · ' + shape + '）' : s + '（' + shape + '）';
  }
  return s;
}

function buildFormula(d, meta, rs) {
  const oracle = loadOracle();
  const lines = [];
  lines.push('---');
  lines.push('');
  lines.push(MARK + '　逐条用例结果（全量 ' + rs.length + ' ' + meta.unit + '）');
  lines.push('');
  lines.push('> 与 §3 汇总**同源**，数据来自 `out/data/formula-cases.json`；判定口径见 §3.2.2。');
  lines.push('> 中间三列是**导入后界面上显示的那个数**：`Excel` 取自 `js/data/formula-oracle-v3.json`（COM 读 Value2 后按 15 位有效数字渲染），`SpreadJS` / `Univer Pro` 取自跑批时读回的底层值，同一套 `disp()`。');
  lines.push('>');
  lines.push('> 布尔与 1/0 同值（判定口径 §3.2.2），所以 `AND` 一行 Excel 显示 `TRUE`、Univer 显示 `1`，仍判 PASS；这一列看的是"显示出来的样子"，不是判定依据。');
  if (meta.note) {
    lines.push('>');
    lines.push('> ' + meta.note);
  }
  lines.push('');
  lines.push('**合计 ' + rs.length + ' ' + meta.unit
    + '：SpreadJS PASS ' + rs.filter((r) => r.sjs === 'PASS').length
    + ' / FAIL ' + rs.filter((r) => r.sjs === 'FAIL').length
    + '　｜　Univer Pro PASS ' + rs.filter((r) => r.uni === 'PASS').length
    + ' / FAIL ' + rs.filter((r) => r.uni === 'FAIL').length + '**');
  lines.push('');
  lines.push('| # | ID | 测试项（常规用法） | Excel | SpreadJS | Univer Pro | 判定 |');
  lines.push('| ---: | --- | --- | --- | --- | --- | :-: |');
  rs.forEach((r, i) => {
    const o = oracle[r.id] || null;
    const expShape = o ? (o.rows + 'x' + o.cols) : (r.expect || null);
    const ex = block(o && o.values, expShape, r.expect, r.volatile);
    const sj = block(r.sjsVals, r.sjsShape, r.expect, r.volatile);
    const un = block(r.uniVals, r.uniShape, r.expect, r.volatile);
    lines.push('| ' + (i + 1) + ' | `' + cell(r.id) + '` | ' + clip(r.name, 90)
      + ' | ' + cell(ex) + ' | ' + cell(sj) + ' | ' + cell(un)
      + ' | ' + r.sjs + ' / ' + r.uni + ' |');
  });
  lines.push('');
  return lines.join('\n');
}

function build(mod, d) {
  const meta = MAP[mod];
  const rs = d.results || [];
  if (mod === 'formula') return buildFormula(d, meta, rs);
  const c = (k) => rs.filter((r) => r[k] === 'PASS').length;
  const n = (k, v) => rs.filter((r) => r[k] === v).length;

  const lines = [];
  lines.push('---');
  lines.push('');
  lines.push(MARK + '　逐条用例结果（全量 ' + rs.length + ' ' + meta.unit + '）');
  lines.push('');
  const sec = meta.summary || '§4';
  lines.push('> 与 ' + sec + ' 汇总**同源**，数据来自 `out/data/' + mod + '-cases.json`；判定口径见 ' + sec + '。');
  lines.push('> 说明列主要写 `FAIL` / `NA` 的原因，`PASS` 多数记 `—`；个别模块为便于复核在 `PASS` 行也留了实测读回值，见下方模块注。过长说明截断到 180 字，全文在 JSON 里。');
  if (meta.note) {
    lines.push('>');
    lines.push('> ' + meta.note);
  }
  lines.push('');
  // PASS* 单列：它是「可达但有前提」，混进 PASS 会让人以为一步到位，混进 FAIL 又低报能力
  const star = (k) => n(k, 'PASS*');
  // 超基准项（Excel 本身没有的能力）单列：混在总数里会让人以为它们也参与了评分
  const rsBase = rs.filter((r) => (r.name || '').indexOf('[超基准]') !== 0);
  const nb = (k, v) => rsBase.filter((r) => r[k] === v).length;
  const pb = (k) => rsBase.filter((r) => r[k] === 'PASS' || r[k] === 'PASS*').length;
  if (rsBase.length !== rs.length) {
    const seg = (k) => 'PASS ' + nb(k, 'PASS') + (nb(k, 'PASS*') ? ' + PASS* ' + nb(k, 'PASS*') : '')
      + ' = ' + pb(k) + '，FAIL ' + nb(k, 'FAIL') + (nb(k, 'NA') ? '，NA ' + nb(k, 'NA') : '');
    lines.push('**合计 ' + rs.length + ' ' + meta.unit + '，其中可判 ' + rsBase.length + ' 项：'
      + 'SpreadJS ' + seg('sjs') + '　｜　Univer Pro ' + seg('uni')
      + '；另 ' + (rs.length - rsBase.length) + ' 项为 Excel 本身没有的能力，单列、不上分母**');
  } else {
    lines.push('**合计 ' + rs.length + ' ' + meta.unit
      + '：SpreadJS PASS ' + c('sjs') + (star('sjs') ? ' + PASS* ' + star('sjs') : '')
      + ' / FAIL ' + n('sjs', 'FAIL') + ' / NA ' + n('sjs', 'NA')
      + '　｜　Univer Pro PASS ' + c('uni') + (star('uni') ? ' + PASS* ' + star('uni') : '')
      + ' / FAIL ' + n('uni', 'FAIL') + ' / NA ' + n('uni', 'NA') + '**');
  }
  lines.push('');
  lines.push('| # | ID | 测试项 | SpreadJS | Univer Pro | 说明 |');
  lines.push('| ---: | --- | --- | :-: | :-: | --- |');
  rs.forEach((r, i) => {
    lines.push('| ' + (i + 1) + ' | `' + cell(r.id) + '` | ' + clip(r.name, 90)
      + ' | ' + r.sjs + ' | ' + r.uni + ' | ' + clip(r.note || '—', 180).replace(/\\?\|/g, '｜') + ' |');
  });
  lines.push('');
  return lines.join('\n');
}

function run(mod) {
  const meta = MAP[mod];
  if (!meta) { console.log('未知模块', mod); return; }
  const jf = path.join(DATA, mod + '-cases.json');
  const df = path.join(DOCS, meta.doc);
  if (!fs.existsSync(jf)) { console.log('[skip]', mod, '没有 cases.json'); return; }
  if (!fs.existsSync(df)) { console.log('[skip]', mod, '没有文档', meta.doc); return; }

  const d = JSON.parse(fs.readFileSync(jf, 'utf8'));
  const table = build(mod, d);

  let doc = fs.readFileSync(df, 'utf8');
  const i = doc.indexOf(MARK);
  // 附录 A 之后可能还有附录 B/C：整段保留，不能跟着重写一起丢掉
  let tail = '';
  if (i >= 0) {
    const rest = doc.slice(i);
    const j = rest.search(/\n## 附录 (?!A)/);
    if (j > 0) tail = '\n' + rest.slice(j + 1);
  }
  // 去掉尾部自带的 '---' 及其前后空白：表格自己会 push 一条，否则重复跑会越叠越多
  if (i >= 0) doc = doc.slice(0, i).replace(/\s*---\s*$/, '').replace(/\s+$/, '') + '\n\n';
  else doc = doc.replace(/\s+$/, '') + '\n\n';

  fs.writeFileSync(df, doc + table.replace(/\s+$/, '') + '\n' + tail, 'utf8');
  console.log('写出', meta.doc, '附录 A', (d.results || []).length, '行');
}

const args = process.argv.slice(2).filter((a) => !a.startsWith('--'));
( args.length ? args : Object.keys(MAP) ).forEach((m) => run(m));
