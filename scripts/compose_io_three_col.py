# -*- coding: utf-8 -*-
"""导入 / 导出对照图 · 横向三栏

两种图，两种三栏：

  导入侧 `*-io-compare.png`
    Excel 原件  |  SpreadJS 导入后  |  Univer Pro 导入后
    回答「读进来对不对」。

  导出侧 `*-io-roundtrip.png`
    Excel 原件  |  Excel 打开 SpreadJS 导出件  |  Excel 打开 Univer 导出件
    回答「写出去的文件还读不读得回来」。
    三栏**全部由 Excel 自己画**，所以画面不同就只可能是文件内容不同 —— 这是最硬的证据。
    （若本栏放「各家重开自己的导出件」，实测与导入图逐像素相同，等于没提供新信息。）

为什么从「上下竖排」改成「横向三栏」：
  竖排时读者要在两张图之间来回找同一格，眼睛上下跳；横排后同一行内容落在同一水平线上，
  差异一眼可见。

为什么只截「网格区」：
  SpreadJS / Univer 的面板截图里，网格区上方是各自的 Ribbon、下方是标签条与状态栏。
  这三家的 Ribbon 长得完全不同，留下来只会让人以为「布局差异很大」。
  Excel 侧是 PrintWindow 直接截 EXCEL7，天生没有 Ribbon。所以三栏统一裁到「列标行 → 数据区底部」。

用法：
  python tools/compose_io_three_col.py            # 全部
  python tools/compose_io_three_col.py print      # 只出 print
  python tools/compose_io_three_col.py print rt   # 只出 print 的往返版
"""
import os
import sys

import numpy as np
from PIL import Image, ImageDraw, ImageFont

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SHOTS = os.path.join(ROOT, 'out', 'shots')
EXCEL_IO = os.path.join(SHOTS, 'excel-io')
ASSETS = os.path.join(ROOT, 'docs', 'assets')

COL_W = 700          # 每栏基准宽度；再宽文档里显示不下，再窄单元格里的字就糊了
GAP, PAD, HEAD, LABEL_H = 14, 22, 66, 26
BODY_H = 340         # 三栏共用的网格区高度（从列标行起算）

GREEN, RED, BLUE = '#15803d', '#b91c1c', '#1d4ed8'

# 导入侧：三条来源不同的截图，网格区起点各不相同
IMPORT_SIDES = [
    ('excel', 'Excel 365（基准）', GREEN),
    ('sjs', 'SpreadJS 19.2.2 导入后', RED),
    ('uni', 'Univer Pro 1.5.0 导入后', BLUE),
]
# 导出侧：三栏都由 Excel 打开，网格区都从 0 起
RT_SIDES = [
    ('xlo', 'Excel 打开原文件（基准）', GREEN),
    ('xls', 'Excel 打开 SpreadJS 导出件', RED),
    ('xlu', 'Excel 打开 Univer 导出件', BLUE),
]

# 网格区起点（列标行上边缘）。三家面板骨架是固定的，同一侧所有模块都一样，
# 所以按侧硬编码一次，比在代码里猜「哪里是列标行」可靠得多。
GRID_TOP = {'excel': 0, 'sjs': 220, 'uni': 140, 'xlo': 0, 'xls': 0, 'xlu': 0}


def font(size, bold=False):
    cands = (['C:/Windows/Fonts/msyhbd.ttc'] if bold else []) + [
        'C:/Windows/Fonts/msyh.ttc', 'C:/Windows/Fonts/simhei.ttf']
    for f in cands:
        if os.path.exists(f):
            try:
                return ImageFont.truetype(f, size)
            except Exception:
                pass
    return ImageFont.load_default()


def wrap(text, fnt, maxw, maxlines=6):
    lines, cur = [], ''
    for ch in text:
        if fnt.getlength(cur + ch) > maxw and cur:
            lines.append(cur)
            cur = ch
        else:
            cur += ch
    if cur:
        lines.append(cur)
    return lines[:maxlines]


def content_right(im, y0, y1):
    """找数据区最右侧有内容的列。列标行不参与判断。

    右侧 26px 必须排除：EXCEL7 和两侧面板都自带垂直滚动条，滑块是深灰的，
    不排掉它 content_right 永远返回整幅宽度，三栏就都按满宽裁，白边一堆、字被压小。
    """
    a = np.asarray(im.convert('L'))[y0:y1]
    lim = max(40, im.size[0] - 26)
    dark = (a[:, :lim] < 190).mean(axis=0) > 0.004
    xs = np.nonzero(dark)[0]
    return int(xs[-1]) + 10 if len(xs) else lim


def source(side, mod, kind):
    """导入侧 excel / sjs / uni，导出侧 xlo / xls / xlu —— 全落到具体文件。"""
    if kind == 'import':
        if side == 'excel':
            return os.path.join(EXCEL_IO, mod + '.png')
        return os.path.join(SHOTS, '%s-%s.png' % (mod, side))
    if side == 'xlo':
        return os.path.join(EXCEL_IO, mod + '.png')
    return os.path.join(EXCEL_IO, '%s-%s.png' % (mod, 'sjs' if side == 'xls' else 'uni'))


def grid_crop(im, side, base_w=None, body_h=None):
    y0 = GRID_TOP[side]
    y1 = min(im.size[1], y0 + (body_h or BODY_H))
    x1 = content_right(im, y0 + 22, y1)
    if base_w:
        x1 = min(x1, base_w)
    return im.crop((0, y0, min(im.size[0], x1), y1))


CASES = [
    dict(
        key='print', sheet='Data',
        title='打印模块 · 导入侧：三家都停在 Data 页，列与值一致',
        sub='samples/打印-PDF-多元素样本.xlsx · 页「Data」· 从 A1 起',
        cap={
            'excel': '11 列：区域 / Q1-Q4 / 合计 / 占比 / 日期 / 趋势（迷你图）。行高约 18.7px',
            'sjs': '列与值一致，趋势列照原样画出迷你图，占比保留 0.0% 格式；行高约 16px',
            'uni': '列与值一致，趋势列同样画出折线；行高约 18px，比 SpreadJS 略松',
        },
        note='这一栏只说明「读进来的画面」。打印模块真正的差异不在网格里，而在纸张方向、'
             '「适应 1 页宽」、页眉三栏、重复标题行与迷你图能不能打进 PDF —— 见 §3.2 的 '
             'print-el-1~8。三栏行高由各家渲染器决定，越往下行数差越大，属渲染差异而非内容差异。',
        rt_title='打印模块 · 导出侧：Excel 分别打开两家的导出件',
        rt_sub='左 Excel 原件 · 中 out/export/print-sjs.xlsx · 右 out/export/print-uni.xlsx',
        rt_cap={
            'xlo': '原件：11 列齐全，趋势列 12 条迷你图',
            'xls': '11 列与数值全在；迷你图作为扩展对象写回，Excel 照常画出折线',
            'xlu': '同上：11 列、数值、迷你图都在，线条形状与颜色和原件一致',
        },
        rt_note='三栏都由 Excel 自己渲染，画面一致就说明「写出去的 xlsx 里东西还在」。'
                '这是「文件内容」层面的保真；引擎自己的打印管线保真另看 print-el-1~8 那组'
                '（同一套元素各出各的 PDF 再比）。另：SpreadJS 导出件里多一张 '
                '`Evaluation Version` 授权提示表（试用版夹带，表数 4 vs 3），不影响本页内容。',
    ),
    dict(
        key='worksheet', sheet='00-封面',
        title='工作表与工作簿 · 导入侧：18 张表全部读进来，首屏停在封面页',
        sub='samples/工作表与工作簿-能力域样本.xlsx · 页「00-封面」· 从 A1 起',
        cap={
            'excel': '封面页：标题、生成时间、用法说明，下方是 Sheet / 能力域 / 承载内容三列表',
            'sjs': '内容与栏宽沿用文件，标题用原文件的无衬线字体，换行位置一致',
            'uni': '内容一致，但标题与正文都回落到衬线字体（宋体），行距更紧、字略小',
        },
        note='封面页是最好还原的一页，三家一比一，所以它证明不了什么。本模块真正的差异在'
             '「行为」上：可见性 / 保护 / 冻结 / 分组 / 序列化 —— 见 §3.1 的能力域逐项表。',
        rt_title='工作表与工作簿 · 导出侧：Excel 打开两家的导出件',
        rt_sub='左 Excel 原件 · 中 out/export/worksheet-sjs.xlsx · 右 out/export/worksheet-uni.xlsx',
        rt_cap={
            'xlo': '原件封面页',
            'xls': '封面页一字不差；但导出件里多出第 19 张表 `Evaluation Version`（试用版夹带）',
            'xlu': '封面页一字不差；表数 18，与原文件相同，无夹带',
        },
        rt_note='这一栏只核「文件能不能被 Excel 正常读回、内容有没有走样」。表数差异（SJS 19 vs 18）'
                '发生在页签条上，本图只截网格区所以看不见 —— 数字来自 out/data/worksheet-io.json。'
                '可见性 / 保护 / 冻结这些行为逐表核对见 §3.2。',
    ),
    dict(
        key='table', sheet='B-表样式', out_import='table-io-compare-150-v3.png',
        title='表 / 排序 / 筛选 / 验证 · 导入侧：B-表样式页，表头底色与镶边行都在',
        sub='samples/表-排序-筛选-验证-全量v2.xlsx · 页「B-表样式」· 从 A1 起',
        cap={
            'excel': 'B1 / B2 / B3 三个区块：Medium2 与「打开交替行」两种开关的对照',
            'sjs': '表头底色、镶边行、首末列高亮全部还原；右侧半透明字是试用版水印',
            'uni': '底色与镶边同样还原；行高比 SpreadJS 松，同高度下少显示 2~3 行',
        },
        note='「画得像」和「认得出来」是两件事：三栏颜色都对，但 Univer 导出时把样式名写成 '
             'xlsx-table-<hash>，Excel 再打开就认不出这是内置样式（§2.2）。'
             '筛选按钮与切片器不在这一页，见 图 4-1 与 图 4-5。',
        rt_title='表 / 排序 / 筛选 / 验证 · 导出侧：Excel 打开两家的导出件',
        rt_sub='左 Excel 原件 · 中 out/export/table-sjs.xlsx · 右 out/export/table-uni.xlsx',
        rt_cap={
            'xlo': '原件：Medium2 深蓝表头；B2 打开交替行后出现斑马纹，B3 换成列方向条纹',
            'xls': '表头底色、斑马纹、首末列全部照原样回来；样式名按原名写回，Excel 认得出是内置 Medium2',
            'xlu': '画面同样还原：表头蓝底、斑马纹都在 —— 但这是靠单元格内联填充画出来的，'
                   '表样式名已被写成 xlsx-table-<hash>',
        },
        rt_note='三栏像素几乎完全一致，这恰好说明「画面对了 ≠ 身份还在」：Univer 把表样式拆成内联'
                '填充写回，Excel 画得出来，但在「表样式」库里选不到 Medium2，也不随主题色联动；'
                'SpreadJS 存的是名字，往返无损。这条差异用肉眼看不出来，只能查 XML —— '
                '也正是本模块最容易误判的地方。',
    ),
    dict(
        # 索引页在 Excel 里横向铺得更开（内容宽 982 vs 面板 811），按 700 缩会把字压到 9px，
        # 单独放宽到 860，宁可整图宽一点也别让人眯眼
        key='drawing', sheet='00索引', col_w=860,
        title='绘图对象 · 导入侧：索引页说明九组载体，三家都能打开',
        sub='samples/绘图对象-样本.xlsx · 页「00索引」· 从 A1 起',
        cap={
            'excel': '索引表：A~I 九组分组的编号、载体、要验证的点',
            'sjs': '内容一致；绘图对象在浮动层，不在这一页',
            'uni': '内容一致；同样要翻到分组页才看得到对象',
        },
        note='索引页只证明「文件能开」。绘图对象的差异全在分组页：旋转翻转、填充边框阴影、'
             '裁剪压缩、放置在单元格里 —— 见 drawing-A~I 系列三栏图（每张都是 Excel / SJS / Univer）。',
        rt_title='绘图对象 · 导出侧：Excel 打开两家的导出件',
        rt_sub='左 Excel 原件 · 中 out/export/drawing-sjs.xlsx · 右 out/export/drawing-uni.xlsx',
        rt_cap={
            'xlo': '原件索引页',
            'xls': '索引页内容一致',
            'xlu': '索引页内容一致',
        },
        rt_note='索引页没有绘图对象，所以这张图只看「文件能被 Excel 打开、文字没乱」。'
                '真正要比的对象在分组页，导出侧的对照见 drawing-C-rt / drawing-D-rt / '
                'drawing-F-rt / drawing-I-rt 与 drawing-cellimg-rt。',
    ),
    dict(
        # 表单控件只出导出侧：导入侧那张 fc-import-compare 已经是三栏（Excel 原件 / SJS / Univer），
        # 没必要再造一张同构的。这里补的是「导出件里控件还在不在」——三栏全由 Excel 打开，
        # 画面有/没有就只可能是文件里有/没有，而不是「Excel 认不认得出」。
        # 控件区横向铺到 J 列（内容宽约 1056），按 700 缩字只剩 7px，放宽到 960；
        # 主体要从表头看到第 17 行禁用复选框，所以网格区高度也给高一点。
        key='fc', only_rt=True, sheet='表单控件-全类型', col_w=960, body_h=545,
        # 三栏里有两栏的 content_right 停在 893，只有 fc-sjs 那一栏报 1061 —— 多出来的是
        # 右侧滚动条边缘（28px 的排除量在这张图上不够）。按 max 取会让两侧各留 150px 白边，
        # 所以这里指定以原件那一栏为基准宽度。
        base_side='xlo',
        rt_title='表单控件 · 导出侧：Excel 分别打开原件与两家的导出件',
        rt_sub='左 Excel 原件 · 中 out/export/fc-sjs.xlsx · 右 out/export/fc-uni.xlsx',
        rt_cap={
            'xlo': '原件：C~E 列 19 个控件 —— 复选框（未勾选 / 已勾选）、三选一单选组、'
                   '按钮「立即提交」、下拉、列表框、分组框。F 列那个上下箭头是本样本的'
                   '**微调钮**，锚点压在「链接单元格」上，所以 F4 的 `FALSE` 被挡掉一半',
            'xls': '19 个控件全在，勾选态、文字、分组框范围都对得上，F 列同样被微调钮压住；'
                   '页签条多一张 `Evaluation Version`（试用版夹带）',
            'xlu': '同一片区域只剩 A 列类型名与 F/G 列文字：**一个控件对象都没有**'
                   '（包里 ctrlProps / `<controls>` / VML 三处全为 0）——'
                   '没有微调钮来挡，F4 的 `FALSE` 反而完整露出来了',
        },
        rt_note='三栏全由 Excel 自己渲染，所以「中栏有、右栏没有」只能说明文件里没有，'
                '不能说成「Excel 认不出来」。反过来也成立：Univer 没有这一层对象，'
                '导出时整片控件就没写进包，所以 fc-uni.xlsx 只剩文字。'
                '控件在包里的三处落点（ctrlProps / <controls> / VML）见 §2.3 的对账表。'
                '另：「Univer 打开别人的导出件」控件区同样是空的，这一条已由导入侧'
                '（fc-import-compare 右栏）覆盖，不再单独占一张图。',
    ),
]


def compose(case, kind='import'):
    sides = IMPORT_SIDES if kind == 'import' else RT_SIDES
    imgs = {s: Image.open(source(s, case['key'], kind)).convert('RGB') for s, _, _ in sides}

    # 三栏裁到**最大内容宽度**：宁可让窄的那栏右边留一条白，也不能切掉宽栏的最后一列字。
    # （早先按 min 裁，Univer 的「承载内容」列被从中间切断了。）
    widths = {}
    bh = case.get('body_h', BODY_H)
    for side, _, _ in sides:
        y0 = GRID_TOP[side]
        widths[side] = content_right(imgs[side], y0 + 22, min(imgs[side].size[1], y0 + bh))
    base_w = widths.get(case.get('base_side')) or max(widths.values())
    crops = {s: grid_crop(imgs[s], s, base_w, bh) for s, _, _ in sides}

    # 三栏必须用**同一个缩放系数**：按「各自缩到同一栏宽」会让宽度不同的图纵向比例不同，
    # 第一栏行高被放大、第二栏被缩小，往下走十行就错开一整行。
    colw = case.get('col_w', COL_W)
    k = colw / base_w
    panels = {}
    for side, _, _ in sides:
        w, h = crops[side].size
        panels[side] = crops[side].resize((max(1, round(w * k)), max(1, round(h * k))), Image.LANCZOS)
        print('  %-4s %-6s 源 %dx%d -> %dx%d  系数 %.3f' % (side, kind, w, h,
                                                          panels[side].size[0], panels[side].size[1], k))

    cap_src = case['cap'] if kind == 'import' else case['rt_cap']
    note = case['note'] if kind == 'import' else case['rt_note']
    title = case['title'] if kind == 'import' else case['rt_title']
    sub = case['sub'] if kind == 'import' else case['rt_sub']
    tag = '导入侧' if kind == 'import' else '导出侧'

    body_h = max(p.size[1] for p in panels.values())
    cap_h = max(len(wrap(cap_src[s], font(12), colw - 4)) for s in panels) * 17 + 10
    note_lines = wrap(note, font(12), colw * 3 + GAP * 2 - 4)
    note_h = len(note_lines) * 17 + 20

    W = PAD * 2 + colw * 3 + GAP * 2
    H = HEAD + LABEL_H + body_h + 10 + cap_h + note_h + PAD

    canvas = Image.new('RGB', (W, H), '#ffffff')
    d = ImageDraw.Draw(canvas)
    d.text((PAD, 12), title, font=font(19, True), fill='#1f2430')
    d.text((W - PAD - d.textlength(sub, font=font(12)), 19), sub, font=font(12), fill='#8a94a6')

    for i, (side, name, color) in enumerate(sides):
        x = PAD + i * (colw + GAP)
        d.rectangle([x, HEAD - 20, x + 9, HEAD - 11], fill=color)
        d.text((x + 15, HEAD - 26), name, font=font(14, True), fill='#2b3648')

    y = HEAD + LABEL_H
    for i, (side, name, color) in enumerate(sides):
        x = PAD + i * (colw + GAP)
        im = panels[side]
        canvas.paste(im, (x, y))
        # 截图窄一点的那栏补白底再描边，三栏边框等高，视觉上才是一排
        if im.size[1] < body_h:
            d.rectangle([x, y + im.size[1], x + colw, y + body_h - 1], fill='#ffffff')
        d.rectangle([x - 1, y - 1, x + colw, y + body_h], outline='#d3d8e2')

    ycap = HEAD + LABEL_H + body_h + 10
    for i, (side, name, color) in enumerate(sides):
        x = PAD + i * (colw + GAP)
        for k2, line in enumerate(wrap(cap_src[side], font(12), colw - 4)):
            d.text((x, ycap + k2 * 17), line, font=font(12), fill='#3c4759')

    ynote = ycap + cap_h
    d.line([PAD, ynote, W - PAD, ynote], fill='#e4e8ef')
    for k2, line in enumerate(note_lines):
        d.text((PAD, ynote + 9 + k2 * 17), line, font=font(12), fill='#6b7688')

    os.makedirs(ASSETS, exist_ok=True)
    suffix = 'io-roundtrip' if kind == 'rt' else 'io-compare'
    name = case.get('out_import') if (kind == 'import' and case.get('out_import')) else '%s-%s.png' % (case['key'], suffix)
    name = os.environ.get('OUT_NAME') or name
    out = os.path.join(ASSETS, name)
    canvas.save(out, optimize=True)
    print('写出 %s  %dx%d  %s' % (os.path.relpath(out, ROOT), canvas.size[0], canvas.size[1], tag))
    return out


if __name__ == '__main__':
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    only_mod = args[0] if args else None
    kinds = ['import', 'rt']
    if len(args) > 1:
        kinds = ['rt'] if args[1] == 'rt' else ['import']
    for c in CASES:
        if only_mod and c['key'] != only_mod:
            continue
        for k in kinds:
            if k == 'import' and c.get('only_rt'):
                continue
            compose(c, k)
