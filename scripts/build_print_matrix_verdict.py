# -*- coding: utf-8 -*-
"""打印元素矩阵：判定表 → verdict.json + 前端清单 print-elements.js

源数据
  out/data/print-matrix-items.json   **唯一数据源**。改判定只改这个文件，别改脚本。

产物
  out/data/print-matrix-verdict.json  逐项判定 + summary + by_group + 证据图清单
  js/cases/print-elements.js          window.PRINT_ELEMENTS（复核页 `打印元素矩阵.html` 读它）

口径
  - 基准 = Excel 本体（COM ExportAsFixedFormat 出 PDF，逐页渲染）
  - 判定三档（与图表模块 v3 对齐）
        consistent 一致：元素在输出里，位置/尺寸/内容与同页的 Excel 输出相符
        degraded   降级：元素在，但有可指名的可见差异（缺箭头、文字被压、位置偏移…）
        lost       丢失：输出里没有该元素（或只剩空框）
  - kind
        presence  元素存在性（打出来没有）
        behavior  行为一致性（Excel 本身也不打，看三家是否同行为）

证据
  页面映射同样来自 items.json 的 pages；每条判定必须指向 out/shots 里的具体页图，
  脚本会校验文件存在，缺图直接报错退出。

数据来源（2026-11-10 采集）
    Excel   → out/pdf/excel-print-matrix.pdf
    SJS     → out/pdf/sjs-print-matrix.pdf
    Univer  → out/shots/mx-uni-<sheet>-p<N>.png（打印对话框逐页 canvas）

用法
  python tools/build_print_matrix_verdict.py
  一键重建（造样本 → 三家出页 → 判定 → 出图 → 前端清单）：tools/rebuild_print_matrix.ps1
"""
import io
import json
import os
from datetime import datetime

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, 'out', 'data')
SHOTS = os.path.join(ROOT, 'out', 'shots')
SRC = os.path.join(DATA, 'print-matrix-items.json')
JS_OUT = os.path.join(ROOT, 'js', 'cases', 'print-elements.js')

LEVELS = ('consistent', 'degraded', 'lost')


def load_src():
    if not os.path.exists(SRC):
        raise SystemExit('[缺判定表] %s' % os.path.relpath(SRC, ROOT))
    with io.open(SRC, encoding='utf-8') as f:
        src = json.load(f)
    for k in ('sample', 'pages', 'items'):
        if k not in src:
            raise SystemExit('[判定表缺字段] %s' % k)
    seen = set()
    for it in src['items']:
        for k in ('id', 'group', 'name', 'kind', 'sheet', 'sjs', 'uni'):
            if k not in it:
                raise SystemExit('[%s 缺字段] %s' % (it.get('id', '?'), k))
        if it['id'] in seen:
            raise SystemExit('[重复 id] %s' % it['id'])
        seen.add(it['id'])
        for side in ('sjs', 'uni'):
            if it[side] not in LEVELS:
                raise SystemExit('[%s 判定档位非法] %s=%s' % (it['id'], side, it[side]))
        if it['sheet'] not in src['pages']['excel']:
            raise SystemExit('[%s 表名不在 pages 里] %s' % (it['id'], it['sheet']))
    return src


def ev_files(pages, side, sheet):
    """证图文件名列表：excel/sjs 走 mx-<side>-pN.png，uni 走 mx-uni-<sheet>-pN.png"""
    if side == 'uni':
        return ['mx-uni-%s-p%d.png' % (sheet, n) for n in pages['uni'][sheet]]
    return ['mx-%s-p%d.png' % (side, n) for n in pages[side][sheet]]


def main():
    src = load_src()
    pages, raw_items = src['pages'], src['items']

    items = []
    for it in raw_items:
        rec = dict(it)
        rec['evidence'] = {s: ev_files(pages, s, it['sheet']) for s in ('excel', 'sjs', 'uni')}
        # 基准侧恒记为"打出来了"；行为类项按 Excel 自身行为记（E16 分组轮廓 Excel 也不打）
        rec['excel'] = 'consistent'
        for side in ('excel', 'sjs', 'uni'):
            for f in rec['evidence'][side]:
                p = os.path.join(SHOTS, f)
                if not os.path.exists(p):
                    raise SystemExit('[缺证据图] %s ← %s' % (f, it['id']))
        items.append(rec)

    summary = {}
    for side in ('sjs', 'uni'):
        c = {k: sum(1 for i in items if i[side] == k) for k in LEVELS}
        c['total'] = len(items)
        c['usable'] = c['consistent'] + c['degraded']
        c['rate_consistent'] = round(c['consistent'] / c['total'] * 100, 1)
        c['rate_usable'] = round(c['usable'] / c['total'] * 100, 1)
        summary[side] = c

    by_group = {}
    order = []
    for it in items:
        g = it['group']
        if g not in by_group:
            by_group[g] = {'total': 0, 'sjs': {k: 0 for k in LEVELS}, 'uni': {k: 0 for k in LEVELS}}
            order.append(g)
        by_group[g]['total'] += 1
        for side in ('sjs', 'uni'):
            by_group[g][side][it[side]] += 1

    now = datetime.now().strftime('%Y-%m-%d %H:%M')
    out = dict(
        sample=src['sample'],
        at=now,
        levels=src.get('levels') or {'consistent': {'label': '一致'}, 'degraded': {'label': '降级'}, 'lost': {'label': '丢失'}},
        kinds=src.get('kinds') or {},
        pages=pages,
        summary=summary,
        by_group=by_group,
        group_order=order,
        items=items,
    )
    os.makedirs(DATA, exist_ok=True)
    p = os.path.join(DATA, 'print-matrix-verdict.json')
    io.open(p, 'w', encoding='utf-8', newline='\n').write(json.dumps(out, ensure_ascii=False, indent=1))
    print('写出', os.path.relpath(p, ROOT))

    # 前端清单：只带复核页要用的字段，证据图给相对路径（页面在 对比工程/ 根下）
    js = dict(
        sample=out['sample'],
        at=now,
        levels=out['levels'],
        kinds=out['kinds'],
        summary=summary,
        groupOrder=order,
        byGroup=by_group,
        items=[dict(
            id=i['id'], group=i['group'], name=i['name'], kind=i['kind'], sheet=i['sheet'],
            excel=i['excel'], sjs=i['sjs'], uni=i['uni'],
            sjsNote=i.get('sjs_note', ''), uniNote=i.get('uni_note', ''),
            evidence={s: ['out/shots/' + f for f in fs] for s, fs in i['evidence'].items()},
        ) for i in items],
    )
    head = (
        '// 打印元素矩阵 · 前端清单 —— 生成物，勿手改\n'
        '//   源   ：out/data/print-matrix-items.json（判定只改这里）\n'
        '//   生成 ：python tools/build_print_matrix_verdict.py\n'
        '//   消费 ：打印元素矩阵.html（复核页）\n'
        '//   口径 ：三档 一致/降级/丢失；分母 21 项，与 35 项字段层分开算\n'
    )
    io.open(JS_OUT, 'w', encoding='utf-8', newline='\n').write(
        head + 'window.PRINT_ELEMENTS = ' + json.dumps(js, ensure_ascii=False, indent=1) + ';\n')
    print('写出', os.path.relpath(JS_OUT, ROOT))

    for side in ('sjs', 'uni'):
        s = summary[side]
        print('%-4s 一致 %d / 降级 %d / 丢失 %d  →  一致 %.1f%%  可用 %.1f%%'
              % (side, s['consistent'], s['degraded'], s['lost'], s['rate_consistent'], s['rate_usable']))


if __name__ == '__main__':
    main()
