# scripts 索引与同步状态

> 最后同步：2026-12-01，与 `D:\workbuddy\spreadjs vs univer\对比工程\tools\` 对齐。

## 当前使用边界

该索引保留 2026-12-01 的工程脚本与路径约定。现行名称不代表对任意新工程即插即用；先检查根目录、版本、授权、断言和输出路径。旧生成器的统计不能替代当前证据裁定，`api_gen_report.py` 已禁止直接执行。

新增 `audit_results.py` / `test_audit_results.py` 为独立标准库工具，可在技能目录运行；前者接收显式输入和证据根目录，不依赖工程相对位置。用法见 `references/result-audit-schema.md`。旧 `build_delivery_all.py` / `pack_delivery_all.py` 的输出须按 `references/report-delivery.md` 再验收，特别检查绝对路径、node_modules、凭据与截图语义。

## 一、先看这条：工程脚本要在哪跑

`scripts/` 里的脚本**不是**拿来原地跑的。它们按「自己在 `<工程>/tools/` 下」推导路径：

```python
ROOT  = 脚本所在目录的上一级      # → <工程>/
SHOTS = ROOT/out/shots
ASSETS= ROOT/docs/assets
```

所以正确用法是**复制进目标工程的 `tools/` 再运行**：

```bash
cp scripts/run_cases.js <目标工程>/tools/
cd <目标工程> && NODE_PATH=../poc-compare/node_modules node tools/run_cases.js charts
```

直接在本目录 `node scripts/run_cases.js` 会把产物写到 skill 目录里，且找不到 `index.html`、`samples/`、`poc-compare/node_modules`。

## 二、两层的区别

| 位置 | 含义 | 可信度 |
| :-- | :-- | :-- |
| `scripts/` 顶层 | 与对比工程 `tools/` **同名同内容**的现行版 | 可直接复用 |
| `scripts/_superseded/` | 被改名取代的旧快照（`io_*` 前缀那一批） | 勿用，只留作追溯 |
| `scripts/` 其余（`probe_*` / `compose_*` / `mech_*` / `m1_*` 等） | 2026-11 那一轮对比的模块专属探针，写法可参考 | 依赖当时的样本与页面结构，照抄大概率跑不通 |

判断标准：**文件名在对比工程 `tools/` 里能找到同名文件的，就是现行版**；找不到的，就是历史探针。

## 三、链路主脚本（这才是真正跨模块复用的部分）

| 脚本 | 作用 | 上下游 | 关键约束 |
| :-- | :-- | :-- | :-- |
| `serve.js` | HTTPS 静态站 + `/universer-api` 反代 + 本机 xlsx 转换 | 一切的前提 | 只监听 `127.0.0.1`；反代**不能删 `content-encoding`**；`set-cookie` 要摘 `Domain`/`Secure`；自签证书 `cert.pem`/`key.pem` |
| `run_cases.js` | 通用跑批：开对比台 → 跑指定模块 → 落 `out/data/<模块>-cases.json` | 需 `serve.js` 在跑 | `NODE_PATH=../poc-compare/node_modules`；`--no-sample` 跑纯 API 用例；`formula` 默认 `CALC_PRECISION=15`，`--prec-default` 只用于复现历史数据 |
| `capture_io.js` | 导入截图 + 导出 xlsx + **导出后重开截图** `<模块>-<side>-rt.png` | 接 `run_cases.js` | 内置四处修复：`setActiveSheetIndex`、按表名对齐、跳过 `Evaluation Version` 表、`showRow(frozenRowCount())` 复位视口 |
| `diff_io.py` | 导出文件双层比对：zip 部件层 + openpyxl 内容层 | 接 `capture_io.js` | chartEx 单列；两份文件都缺同一部件时不算差异 |
| `shoot_excel_io.py` | 拍 Excel 365 基准栏，一个会话抓完所有模块 | 拼图前一步 | 一次 `DispatchEx`，避免反复开关 Excel 撞恢复窗格弹窗；Excel 常开在副屏时截屏要 `all_screens` |
| `compose_io_three_col.py` | **三栏横排** Excel｜SJS｜Univer，2172px | 出 `docs/assets/<模块>-io-compare.png` | 这是唯一在用的拼图脚本 |
| `compose_io_figure.py` | **已停用空壳**，运行即 `exit 1` 并提示改用三栏 | — | 只拼两栏、缺基准栏；原 `--doc` 分支会静默覆盖三栏图，所以被拦掉 |
| `gen_case_tables.js` | `cases.json` → 文档末尾「附录 A 逐条表」 | 接 `run_cases.js` | 幂等；单元格净化；边界安全截断；与 §4 同源，不会两份数字打架 |
| `shot_sheet.js` | 按表名切表、两侧同缩放截图 | 独立 | 第 4 个参数是缩放比，**缩放优先于滚动** |
| `build_delivery_all.py` | 各模块 md + json → 合并 HTML 报告 + 用例总表 | 报告定稿后 | 数字只从 `out/data/*.json` 取，禁止手写 |
| `pack_delivery_all.py` | 按 `docs/00-交付清单与阅读指引.md` 装包出 zip | 接 `build_delivery_all.py` | `vendor/`、`license.js` 永不入包；旧目录改名为 `-old-时间戳` 而不是删除；打包前关预览面板，否则旧目录改不了名 |
| `build_print_matrix_verdict.py` | `print-matrix-items.json` → 判定 JSON + `js/cases/print-elements.js` | 打印元素矩阵 | 单一数据源，`print-cases.json.elements` 只挂不并 |
| `rebuild_print_matrix.ps1` | 串起判定、复核页、截图 | 接上 | `-SkipSample` 约 5 秒，只重算判定 |

标准顺序：

```
serve.js → run_cases.js → capture_io.js → diff_io.py
        → shoot_excel_io.py → compose_io_three_col.py
        → gen_case_tables.js → build_delivery_all.py → pack_delivery_all.py
```

## 四、命名对照（旧名已被取代）

| 旧名（`_superseded/`） | 现行名 | 差异 |
| :-- | :-- | :-- |
| `io_serve_https.js` | `serve.js` | 5.6 KB → 16.6 KB：加了 `/local-exchange` 本机转换、`--lan`、端口参数、自动开浏览器 |
| `io_run_cases.js` | `run_cases.js` | 3.3 KB → 7.2 KB：加了 `--no-sample`、`--prec-default`、`--uni=remote`、精度开关 |
| `io_capture.js` | `capture_io.js` | 9.4 KB → 13.6 KB：往返截图与四处视口修复 |
| `io_diff.py` | `diff_io.py` | 基本同，chartEx 判定细化 |
| `io_gen_case_tables.js` | `gen_case_tables.js` | 5.4 KB → 15.7 KB：多模块批量、净化与截断加固 |
| `io_shot_sheet.js` | `shot_sheet.js` | 内容一致，仅改名 |
| `io_compose_figure.py` | `compose_io_three_col.py` | 两栏 → 三栏（补 Excel 基准栏）；旧脚本已置为停用壳 |

## 五、本次同步做了什么

- 6 个 `io_*` 旧名脚本 → 复制 `tools/` 现行版为规范名，旧的移入 `_superseded/`。
- `compose_io_figure.py` → 换成停用壳；新增 `compose_io_three_col.py`、`shoot_excel_io.py`。
- 新增 4 个原本缺的链路脚本：`build_delivery_all.py`、`pack_delivery_all.py`、`build_print_matrix_verdict.py`、`rebuild_print_matrix.ps1`。
- 5 个同名但内容分叉的脚本用 `tools/` 版覆盖：`compose_print_preview.py`、`excel-print-oracle.ps1`、`export_print_pdf.js`、`render_pdf_pages.js`、`measure_chart_size.js`（这个 6.1 KB → 1.7 KB：旧版接单个 xlsx，带 `--stretch` 做 `setSize` 拉伸验证、用 pngjs 算墨迹比，连的是旧工程 `chart-probe` 页；新版直接连对比台按模块批量读 `size`/`position`，Univer 侧顺带判越界）。
- 其余同名脚本逐一 md5 核对，内容一致，未动。
- `SKILL.md` 与 `references/workbench-architecture.md` 里的旧脚本名全部替换，现 0 命中。

## 六、下次复用时怎么确认没跑偏

```bash
# 1) 看哪些脚本在目标工程里有同名真身
ls scripts/*.js scripts/*.py | xargs -n1 basename | while read f; do
  [ -f "<目标工程>/tools/$f" ] && echo "现行 $f"
done

# 2) 内容是否已再次分叉
for f in run_cases.js capture_io.js diff_io.py serve.js gen_case_tables.js; do
  md5sum "scripts/$f" "<目标工程>/tools/$f"
done
```

md5 不一致就说明对比工程又改过，以 `tools/` 为准重新复制一遍，并回来更新本文件的「本次同步」一节。
