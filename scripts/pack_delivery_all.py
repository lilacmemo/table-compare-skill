# -*- coding: utf-8 -*-
"""打包「功能测试 + 性能测试」合并交付目录。

用法：python tools/pack_delivery_all.py
产物：docs/交付-全量/SpreadJS-vs-Univer-交付包/
      docs/交付-全量/SpreadJS-vs-Univer-交付包.zip
前置：先跑 python tools/build_delivery_all.py（生成最终报告 HTML 与用例总表 CSV）
"""
import datetime
import os
import re
import shutil
import sys
import time
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DOCS = os.path.join(ROOT, 'docs')
STAGE = os.path.join(DOCS, '交付-全量')
PKG = os.path.join(STAGE, 'SpreadJS-vs-Univer-对比测试-交付包')
PERF = os.path.join(ROOT, '..', '性能测试工程')

REPORTS = [
    ('00-方法论与工程.md', '00-方法论与工程.md'),
    ('01-图表.md', None),
    ('02-打印与PDF.md', None), ('03-工作表与工作簿.md', None),
    ('04-格式与条件格式.md', None), ('05-表-排序-筛选-验证.md', None),
    ('06-公式.md', None), ('06-公式-官网892例三方对照.html', None),
    ('07-绘图对象.md', None), ('08-数据透视表.md', None),
    ('09-表单控件.md', None), ('10-设计器与Ribbon.md', None),
    ('12-剪贴板与粘贴.md', None),
    ('14-界面观感与迁移成本.md', None), ('15-SJS超出Excel的特有功能.md', None),
    ('16-Univer-1.4-1.5-新增功能补充测试.md', None),
    ('17-公式-机制与引用.md', None),
    ('18-界面可配置性.md', None),
]

DATA = [
    # 9 份逐条判定
    'print-cases.json', 'worksheet-cases.json', 'format-cases.json', 'table-cases.json',
    'formula-cases.json', 'drawing-cases.json', 'pivot-cases.json',
    'formcontrol-cases.json', 'clipboard-cases.json',
    # 01 图表（API 单元 + 63 类型画面判定）
    'charts-cases.json', 'chart-type-verdict.json',
    # 18 界面可配置性
    'uiconfig-cases.json',
    # 10 Ribbon 覆盖
    'ribbon-excel.json', 'ribbon-sjs.json', 'ribbon-univer.json', 'ribbon-matrix.json',
    # 14 界面观测
    'ui-observe-excel.json', 'ui-observe-sjs.json', 'ui-observe-uni.json',
    'ui-entry-points.json',
    # 15 缺口清单
    's15-cmd.json', 's15-runtime-facts.json', 's15-periph.json',
]

PERF_DOCS = ['性能对比报告.md', '测试公平性措施.md', 'API调用实录.md']


def clear_dir(path):
    """旧目录不删，改名留档：一是避免批量删除守卫，二是预览面板占用文件时改名仍可行。"""
    if not os.path.isdir(path):
        return
    dst = path + '-old-' + time.strftime('%Y%m%d-%H%M%S')
    try:
        os.rename(path, dst)
        print('  旧目录改名为 %s（确认新包无误后手工删除）' % os.path.basename(dst))
    except OSError as e:
        print('  旧目录改名失败（多半是预览面板占用，关掉预览再跑）:', e)
        raise


def copy_assets(md_paths, dst_dir):
    """拷贝 docs/assets 下全部截图原图（正文引用的 + 备查的）。"""
    src_dir = os.path.join(DOCS, 'assets')
    os.makedirs(dst_dir, exist_ok=True)
    n = 0
    for fn in sorted(os.listdir(src_dir)):
        if fn.lower().endswith(('.png', '.jpg', '.jpeg', '.webp')):
            shutil.copy2(os.path.join(src_dir, fn), os.path.join(dst_dir, fn))
            n += 1
    return n


MANIFEST = '''# 交付清单 · SpreadJS 19.2.2 vs Univer Pro 功能与性能对比测试

> 交期：2026-11-20　｜　交付内容：**13 份功能测试报告 + 3 份性能测试文档 + 1 份合并最终报告**
> 基准：Excel 365（16.0.20527）　｜　受测：SpreadJS 19.2.2（Designer 全量包）· Univer Pro 1.3.1 / 1.5.0（本地授权 bundle）

## 一、5 分钟怎么读

1. 先开 `最终报告-功能与性能.html`（单文件、双击即开、26 张对比图已内嵌）——第 1 章一页结论、第 4 章 Top 8 缺口、第 5 章性能、第 6 章每模块 5 行摘要。
2. 要追某条结论：最终报告图注末尾有 `assets/xxx.png` 文件名，正文有 `§模块` 链接 → 打开 `功能测试/报告/` 里对应 md。
3. 要查某条用例：`用例总表.csv`（1177 行，UTF-8 BOM，Excel 直接打开可筛选）或最终报告 §9 的内嵌筛选表。
4. 要复跑：见第四节。

## 二、目录结构

```
最终报告-功能与性能.html     单文件合并报告（26 图内嵌，1.4 MB）
用例总表.csv                 1177 条逐条判定（模块 / ID / 测试项 / SJS / Univer / 依据）
功能测试/
  00-方法论与工程.md         判定口径 PASS/FAIL/NA、UI 降级=FAIL、举证五问
  报告/                      13 份模块报告（{rep_lines} 行，{rep_figs} 张图）
    assets/                  {asset_n} 张被正文引用的截图原图
  数据/                      {data_n} 份机读结果（*-cases.json、ribbon-*、ui-observe-*、s15-*）
  样本/                      {samp_n} 份 xlsx，全部由 Excel 365 本体生成
性能测试/
  性能对比报告.md            30 条动作逐条结果、分组解读、轮间劣化
  测试公平性措施.md          13 条公平性措施与代价、口径变化说明
  API调用实录.md             每条用例两侧实际调用的 API 轨迹
  数据/perf-cases.json       原始结果（每轮原始值、中位数、P95、CV、堆增）
```

## 三、版本与口径（先看这一条）

| 范围 | Univer 版本 | 说明 |
|---|---|---|
| 05 表 / 15 缺口清单 | **1.5.0** | 05 含 `@univerjs/sheets-table-ui`；15 的被检包为 92 个 `@univerjs*` 包 |
| 02 / 03 / 04 / 06 / 07 / 08 / 09 / 10 / 12 / 14 | **1.3.1** | 跑批数据与报告首行标注一致 |
| 17 公式（二） | 页首 1.3.1，**实测 bundle 1.5.0** | 报告内已注明；结论为机制层对比，不受版本差影响 |
| 性能 30 条 | **1.3.1** | 裸引擎口径（无工具栏），视口 1600×900，3 轮 + 1 轮预热 |

- 跨模块横向比较请看版本列，**不要把 05/15 的 1.5.0 结论直接套到 1.3.1 模块上**。
- 用例总表 1177 行 = 9 份 `*-cases.json` 全量；10 / 14 / 15 / 17 四份没有同格式 JSON，逐条表在各自报告里（10 为 224 项覆盖矩阵、17 为 50 项机制层、15 为 264 条缺口清单、14 为界面观测）。
- 另有 5 处「总表行数 ≠ 报告分母」已在最终报告 §9 列表说明：03 的 13 项（Excel 不具备）、04 的 K/L 归属、06 的 4 个特殊函数、07 的 89→85（人工复核）、12 的 28 项剪贴板抓取。

## 四、复跑

```bash
# 功能测试（在本工程根目录）
node tools/serve.js 8124                     # 必须 HTTPS
# → https://127.0.0.1:8124/对比工程/index.html
node tools/run_cases.js table                # 模块：print/worksheet/format/table/formula/drawing/pivot/formcontrol/clipboard

# 性能测试（在 性能测试工程 目录）
node tools/run_perf_cases.js both 3 all      # 两侧各 3 轮 + 1 轮预热
node tools/gen_perf_doc.js                   # 由 JSON 重出性能报告
```

## 五、不可外发

`js/license.js` 与 `vendor/` 下的 Univer Pro bundle 属受控内容，**未入包**，也不得随报告外发；复核请在本机工程内跑。
性能大簿样本（`perf-10w.xlsx` 等，合计 9.8 MB）同样未入包，可由 `性能测试工程/tools/gen_perf_samples.js` 现场生成。

## 六、文件清单核对

- 功能报告 {rep_n} 份（含 00 方法论）、{rep_lines} 行、{rep_figs} 张图引用
- 截图原图 {asset_n} 张、机读数据 {data_n} 份、样本 {samp_n} 份
- 性能文档 3 份（{perf_lines} 行）+ 1 份结果 JSON
- 合并最终报告 26 张内嵌图、1177 条可筛选用例
'''


def main():
    clear_dir(PKG)
    for d in ('功能测试/报告/assets', '功能测试/数据', '功能测试/样本', '性能测试/数据'):
        os.makedirs(os.path.join(PKG, d.replace('/', os.sep)), exist_ok=True)

    # 1) 报告 md + 引用到的图
    md_paths = []
    rep_lines = 0
    for src, rename in REPORTS:
        p = os.path.join(DOCS, src)
        if not os.path.exists(p):
            print('  缺报告', src)
            continue
        dst = os.path.join(PKG, '功能测试', '报告', rename or src)
        shutil.copy2(p, dst)
        md_paths.append(p)
        if p.lower().endswith('.md'):
            rep_lines += len(open(p, encoding='utf-8').read().splitlines())
    asset_n = copy_assets(md_paths, os.path.join(PKG, '功能测试', '报告', 'assets'))

    # 2) 数据
    data_n = 0
    for fn in DATA:
        src = os.path.join(ROOT, 'out', 'data', fn)
        if os.path.exists(src):
            shutil.copy2(src, os.path.join(PKG, '功能测试', '数据', fn))
            data_n += 1
    pc = os.path.join(PERF, 'out', 'data', 'perf-cases.json')
    if os.path.exists(pc):
        shutil.copy2(pc, os.path.join(PKG, '性能测试', '数据', 'perf-cases.json'))

    # 3) 样本
    samp_n = 0
    src_dir = os.path.join(ROOT, 'samples')
    for fn in sorted(os.listdir(src_dir)):
        if fn.lower().endswith(('.xlsx', '.xlsm')) and not fn.startswith('~$'):
            shutil.copy2(os.path.join(src_dir, fn), os.path.join(PKG, '功能测试', '样本', fn))
            samp_n += 1

    # 4) 性能文档
    perf_lines = 0
    for fn in PERF_DOCS:
        p = os.path.join(PERF, 'docs', fn)
        if os.path.exists(p):
            shutil.copy2(p, os.path.join(PKG, '性能测试', fn))
            perf_lines += len(open(p, encoding='utf-8').read().splitlines())
    rd = os.path.join(PERF, 'README.md')
    if os.path.exists(rd):
        shutil.copy2(rd, os.path.join(PKG, '性能测试', '复现说明-README.md'))

    # 4.5) 销售与售前材料
    sale_src = os.path.join(DOCS, '销售与售前总结')
    sale_dst = os.path.join(PKG, '销售与售前总结')
    if os.path.isdir(sale_src):
        os.makedirs(sale_dst, exist_ok=True)
        for fn in os.listdir(sale_src):
            if fn.lower().endswith('.docx') and not fn.startswith('~$'):
                shutil.copy2(os.path.join(sale_src, fn), os.path.join(sale_dst, fn))

    # 5) 报告与总表
    for fn in ('最终报告-功能与性能.html', '用例总表.csv'):
        src = os.path.join(STAGE, fn)
        if os.path.exists(src):
            shutil.copy2(src, os.path.join(PKG, fn))
        else:
            print('  缺', fn, '（先跑 build_delivery_all.py）')

    # 6) 清单：单一源文件 docs/00-交付清单与阅读指引.md（手维护，含版本说明）
    manifest_src = os.path.join(DOCS, '00-交付清单与阅读指引.md')
    if os.path.exists(manifest_src):
        shutil.copy2(manifest_src, os.path.join(PKG, '00-交付清单与阅读指引.md'))
    else:
        print('  缺 docs/00-交付清单与阅读指引.md，跳过清单')
    rep_figs = 0
    for p in md_paths:
        if p.lower().endswith('.md'):
            rep_figs += len(re.findall(r'!\[[^\]]*\]\(assets/', open(p, encoding='utf-8').read()))

    # 7) 压缩：可传版本号，产物带版本与日期，旧版同名包自动清掉
    version = sys.argv[1] if len(sys.argv) > 1 else ''
    today = datetime.date.today().strftime('%Y-%m-%d')
    if version:
        zp = os.path.join(STAGE, 'SpreadJS-vs-Univer-交付包-%s-%s.zip' % (version, today))
        for fn in os.listdir(STAGE):
            if fn.startswith('SpreadJS-vs-Univer-交付包-') and fn.endswith('.zip') and fn != os.path.basename(zp):
                os.remove(os.path.join(STAGE, fn))
    else:
        zp = os.path.join(STAGE, 'SpreadJS-vs-Univer-交付包.zip')
    if os.path.exists(zp):
        os.remove(zp)
    with zipfile.ZipFile(zp, 'w', zipfile.ZIP_DEFLATED) as z:
        for root, _, files in os.walk(PKG):
            for fn in files:
                fp = os.path.join(root, fn)
                z.write(fp, os.path.relpath(fp, PKG))
    size = os.path.getsize(zp) / 1048576
    print('交付包 %s' % PKG)
    print('  报告 %d 份（md %d，行数 %d，图引用 %d）/ 数据 %d 份 / 样本 %d 份'
          % (len(md_paths), sum(1 for p in md_paths if p.lower().endswith('.md')), rep_lines, rep_figs,
             data_n, samp_n))
    print('  压缩包 %s（%.1f MB）' % (os.path.basename(zp), size))


if __name__ == '__main__':
    main()
