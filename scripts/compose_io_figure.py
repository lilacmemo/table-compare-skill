# -*- coding: utf-8 -*-
"""【已停用】两栏（SpreadJS | Univer）对照图生成器 —— 留空壳只为可追溯

停用原因：这个脚本只会拼两栏，缺了 Excel 基准栏。现在正文与汇报统一用
`tools/compose_io_three_col.py` 产出的三栏横排图（Excel 365 → SpreadJS → Univer，
2172px 宽，PPT 直接可用），两栏图会让人误以为「两家各自长这样」而没有尺子可比。

更要紧的是：它原来的 `--doc` 分支会写 docs/assets/<模块>-io-compare.png，
再跑一次就会**覆盖掉三栏图**，而且不报错、看不出被换掉了。所以这里直接拦掉。

要重出图请用：
  python tools/shoot_excel_io.py            # Excel 基准栏 + 两侧导入栏
  python tools/shoot_excel_io.py --rt       # 往返：Excel 分别打开原件与两家导出件
  python tools/compose_io_three_col.py      # → docs/assets/<模块>-io-compare.png / -io-roundtrip.png
"""
import sys

if __name__ == '__main__':
    mods = [a for a in sys.argv[1:] if not a.startswith('--')] or ['（未指定，即全部）']
    print('[已停用] compose_io_figure.py：只会拼两栏、缺 Excel 基准栏，'
          '且 --doc 分支会覆盖三栏图。')
    print('          目标模块：%s' % ' '.join(mods))
    print('          请改用：python tools/shoot_excel_io.py [--rt] && '
          'python tools/compose_io_three_col.py')
    sys.exit(1)
