# -*- coding: utf-8 -*-
"""给「导入 / 导出对照图」批量拍 Excel 基线栏：一个 Excel 会话把所有模块抓完

为什么单独写一个，而不改 shoot_excel_pages.py：
  那个脚本一次只能开一个工作簿，且每次进出都 taskkill EXCEL.EXE。
  本表要 6 个模块 6 个工作簿，逐个会话要开关十几次 Excel，慢且容易撞上
  「上次未正常退出 → 恢复窗格」的弹窗。这里一次 DispatchEx 全跑完。

抓的是 EXCEL7 子窗口（网格区）：有列标行号、有筛选漏斗，无 Ribbon / 公式栏，
与 SpreadJS / Univer 面板里的网格区同构 —— 三栏并排才可比。

用法：
  python tools/shoot_excel_io.py                 # 全部
  python tools/shoot_excel_io.py print table     # 只跑指定模块
  python tools/shoot_excel_io.py --zoom 70       # 统一缩放（默认 70，对齐 SJS 0.8 的行高）

产物：out/shots/excel-io/<模块>.png
"""
import os
import sys
import time

import win32com.client as win32
import win32con
import win32gui

from shoot_excel_pages import dpi_aware, find_grid, find_main, grab

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUTDIR = os.path.join(ROOT, 'out', 'shots', 'excel-io')

# (模块, 样本工作簿, 工作表)
# 表名必须与 capture_io.js 里 alignViews 选中的那张一致：
#   它取「第一张非授权提示表」，也就是样本的第一张表（本工程各样本第一张都不是数据页）
#   table 例外 —— 那张 io 截图是在 SHOT_SHEET=B-表样式 下拍的，这里跟着对
PLAN = [
    ('print',     'samples/打印-PDF-多元素样本.xlsx',       'Data'),
    ('worksheet', 'samples/工作表与工作簿-能力域样本.xlsx', '00-封面'),
    ('format',    'samples/格式与条件格式-全量用例.xlsx',   '00索引'),
    ('table',     'samples/表-排序-筛选-验证-全量v2.xlsx',  'B-表样式'),
    ('drawing',   'samples/绘图对象-样本.xlsx',             '00索引'),
    # fc：表单控件落在 VML + ctrlProps，不在 DrawingML；PrintWindow 截 EXCEL7 能不能把
    # 控件画出来要实测（OLE/表单控件由 Excel 自己在网格窗口里绘制，理应能截到）
    ('fc',        'samples/表单控件-样本.xlsx',             '表单控件-全类型'),
]


def shot(app, hwnd, book, sheet, zoom, out):
    wb = app.Workbooks.Open(os.path.abspath(os.path.join(ROOT, book)), 0, True)
    try:
        # 每次开新簿都重新抢一次焦点窗口：Excel 会把每个簿开在同一个 XLMAIN 里，
        # 但标题会变，_find_main 按标题找不到就得回落到第一个候选
        h = find_main(os.path.splitext(wb.Name)[0]) or hwnd
        win32gui.ShowWindow(h, win32con.SW_RESTORE)
        time.sleep(0.4)
        for _ in range(3):
            win32gui.SetWindowPos(h, 0, 0, 0, 1100, 800, 0x0004)
            time.sleep(0.4)
            r = win32gui.GetWindowRect(h)
            if abs((r[2] - r[0]) - 1100) < 12 and abs((r[3] - r[1]) - 800) < 12:
                break
        try:
            app.CommandBars.ExecuteMso('MinimizeRibbon')
        except Exception:
            pass
        time.sleep(0.8)

        # 会话里**第一个**被打开的工作簿常常还带着展开的 Ribbon：MinimizeRibbon 是有动画的，
        # 0.8s 不够，于是网格区比后面几张矮了整整一条 Ribbon（实测 fc-sjs 490 vs fc 615，
        # 三栏拼起来底线不齐）。这里按网格窗口实际高度回读，不达标就再折叠一次、再摆一次窗口。
        for _ in range(3):
            gh = win32gui.GetWindowRect(find_grid(h))[3] - win32gui.GetWindowRect(find_grid(h))[1]
            if gh >= 560:
                break
            try:
                app.CommandBars.ExecuteMso('MinimizeRibbon')
            except Exception:
                pass
            win32gui.SetWindowPos(h, 0, 0, 0, 1100, 800, 0x0004)
            time.sleep(0.9)

        ws = wb.Worksheets(sheet)
        ws.Activate()
        time.sleep(0.4)
        win = app.ActiveWindow
        try:
            win.Zoom = zoom
        except Exception:
            pass
        rng = ws.Range('A1')
        rng.Select()
        # 设两次：切页后 Excel 会先按旧滚动位置摆一次，单次设容易不生效
        for _ in range(2):
            win.ScrollRow = 1
            win.ScrollColumn = 1
            time.sleep(0.35)
        time.sleep(0.6)
        size = grab(find_grid(h), out)
        print('  OK %-10s %-10s %s %s' % (os.path.basename(book), sheet, size,
                                          os.path.relpath(out, ROOT)))
    finally:
        wb.Close(False)


def main():
    args = sys.argv[1:]
    zoom = 70
    if '--zoom' in args:
        i = args.index('--zoom')
        zoom = int(args[i + 1])
        args = args[:i] + args[i + 2:]
    rt = '--rt' in args
    want = [a for a in args if not a.startswith('--')]
    plan = [p for p in PLAN if not want or p[0] in want]
    if not plan:
        print('没有匹配的模块')
        return

    os.makedirs(OUTDIR, exist_ok=True)
    dpi_aware()
    os.system('taskkill /F /IM EXCEL.EXE >NUL 2>&1')
    time.sleep(1.0)

    app = win32.DispatchEx('Excel.Application')
    app.Visible = True
    app.DisplayAlerts = False
    try:
        hwnd = None
        for _ in range(30):
            hwnd = find_main(None)
            if hwnd:
                break
            time.sleep(0.5)
        for mod, book, sheet in plan:
            if rt:
                # 往返侧让 Excel 当裁判：直接把两家导出的 xlsx 各开一次。
                # 三栏全是 Excel 画的，画面不同就只可能是文件内容不同 —— 这才是「导出保真」的证据。
                for side in ('sjs', 'uni'):
                    p = 'out/export/%s-%s.xlsx' % (mod, side)
                    try:
                        shot(app, hwnd, p, sheet, zoom,
                             os.path.join(OUTDIR, '%s-%s.png' % (mod, side)))
                    except Exception as e:
                        print('  FAIL %-10s %s %s' % (mod, side, e))
                continue
            try:
                shot(app, hwnd, book, sheet, zoom, os.path.join(OUTDIR, mod + '.png'))
            except Exception as e:
                print('  FAIL %-10s %s' % (mod, e))
    finally:
        try:
            app.Quit()
        except Exception:
            pass
        os.system('taskkill /F /IM EXCEL.EXE >NUL 2>&1')


if __name__ == '__main__':
    main()
