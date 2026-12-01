# -*- coding: utf-8 -*-
"""生成《SpreadJS vs Univer Pro 对比测试 · 最终报告》单文件 HTML。

用法：python tools/build_final_report.py
产物：docs/交付-全量/最终报告-功能与性能.html
      docs/交付-全量/用例总表.csv

设计约束：
  1. 单文件 —— 图片降采样后以 WebP base64 内嵌，HTML 可直接发邮件 / 拷 U 盘；
  2. 数字只从各模块报告取，脚本不重算判定；
  3. 每条结论都能落到「模块报告 → 用例 ID → 截图」三级，
     附录给出索引，正文不重复堆图。
"""
import base64
import io
import json
import os
import re
import sys

from PIL import Image

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DOCS = os.path.join(ROOT, 'docs')
OUTDIR = os.path.join(DOCS, '交付-全量')
MAX_W = 1100          # 内嵌图最大宽度
QUALITY = 78

# ---------------------------------------------------------------- 模块元数据
# rate 用字符串原样保留各报告自己的口径（有的按「可判」、有的分两条轨）
MODULES = [
    dict(code='01', doc='01-图表.md', short='图表',
         cases='63 种类型（画面判定）＋ 103 项 API 单元', judge='63 类型',
         sjs='一致 37（58.7%）· 可用 63/63', sjs_track='画面一致率',
         uni='一致 48（76.2%）· 可用 59/63', uni_track='画面一致率',
         extra='判定用「一致 / 降级 / 丢失」三档，不是 PASS/FAIL：一致＝与 Excel 同型同形态；'
               '降级＝能画但形态变了；丢失＝对象不存在。63 类各一张，样本由 Excel 365 本体生成后导入。',
         verdict='这是 Univer 唯一反超的模块：48 型画面与 Excel 一致（76.2%），SpreadJS 37 型（58.7%）。'
                 '换口径结论就翻过来——能画出图（降级也算）SpreadJS 63/63、Univer 59/63；'
                 'API 配置项 SpreadJS 88/103（85.4%）对 Univer 81/103（78.6%）。',
         gaps=['Univer：4 种曲面图对象不存在（导入导出都没有）；堆积折线不堆叠 4 型；股价图丢次轴折线',
               'SpreadJS：19 种三维类型全部按平面渲染，其中三维折线渲染成空白',
               '共性：柱体形状（圆柱 / 圆锥 / 棱锥）3 型两家都退成方柱'],
         figs=[('type-overview-组合图.png', '同一份 Excel 样本的导入渲染：组合图三栏对照'),
               ('type-diff-k-关键证据.png', 'K 组差异关键证据：同型不同形态的具体表现')]),
    dict(code='02', doc='02-打印与PDF.md', short='打印与 PDF',
         cases='35 项 ＋ 纸面元素 21 项（单列）', judge='35 / 35',
         sjs='35/35（100%）', sjs_track='配置字段',
         uni='19/35（54.3%）', uni_track='配置字段',
         extra='纸面元素 21 项：SJS 19 一致 / 0 降级 / 2 丢失；Univer 11 一致 / 3 降级 / 7 丢失',
         verdict='文件不坏、数据不丢，SpreadJS 的打印基本等于 Excel；Univer 的差距只有两处：'
                 '客户模板的页面设置导进来不落内存，以及打印层画不出图表和迷你图。',
         gaps=['Univer：方向 / 缩放 / 页眉页脚回落默认，「适应 1 页宽」不生效，同一张表被拆成 2 页',
               'Univer：打印渲染层画不出图表与迷你图（3 项降级 / 7 项丢失）'],
         figs=[('print-preview-compare.png', '打印预览三方对照：Excel 输出 / SpreadJS Designer / Univer Pro'),
               ('print-el-2-pages.png', '纸面元素 2：模板「适应 1 页宽」没被读进来，同一张表被拆成 2 页')]),
    dict(code='03', doc='03-工作表与工作簿.md', short='工作表 / 工作簿',
         cases='141 项（可判 128）', judge='128',
         sjs='125/128（97.7%）', sjs_track='全部用例',
         uni='93/128（72.7%）', uni_track='全部用例',
         extra='另 13 项为 Excel 本身不具备的能力，单列不计分母',
         verdict='骨架全部对得上，差 25 pp 集中在工作表级行为：保护、可见性、分组层级与拆分窗格。',
         gaps=['Univer：工作表保护体系按「用户 × 范围」授权，不认 xlsx 里的 Locked 位',
               '分组层级、拆分窗格、页签操作的入口与读回不完整'],
         figs=[('worksheet-io-compare.png', '工作表与工作簿：Excel / SpreadJS / Univer Pro 三栏对照'),
               ('worksheet-outline-compare.png', '分组导入后对照：SpreadJS 与 Univer，含折叠实操')]),
    dict(code='04', doc='04-格式与条件格式.md', short='格式与条件格式',
         cases='158 条（有 Excel 基准 154）', judge='154',
         sjs='146/154（94.8%）', sjs_track='有基准项',
         uni='119/154（77.3%）', uni_track='有基准项',
         extra='K 保护 / L 格式流转共 16 条按归属判在 03、12，不进本章分母',
         verdict='三家都能把样式画出来，差异在「能不能改回去」：Univer 缺条件格式的编辑入口，'
                 'SpreadJS 缺部分主题色与样式复用通道。',
         gaps=['Univer：条件格式只渲染不可编辑（数据条 / 色阶 / 图标集的阈值读不回）',
               'Univer：样式复用与主题色联动缺入口；数字格式自定义范围窄'],
         figs=[('format-io-gcf-import.png', 'G 组条件格式 · 导入侧三方对照'),
               ('format-io-afont-import.png', 'A 组字体 · 导入侧三方对照')]),
    dict(code='05', doc='05-表-排序-筛选-验证.md', short='表 / 排序 / 筛选 / 数据验证',
         cases='76 项（可判 75）', judge='75',
         sjs='75/76（98.7%）', sjs_track='全部用例',
         uni='39/76（51.3%）', uni_track='全部用例',
         extra='本章数据为 Univer Pro 1.5.0（含 sheets-table-ui），其余模块为 1.3.1',
         verdict='Univer 有表对象骨架——建表、列定义、计算列、结构化引用都能做——但没有控制面：'
                 '汇总行只能随导入显示、不能加行或开关，表样式不分层，排序依据只有单元格值。',
         gaps=['Univer：汇总行无 UI 开关、无运行时改写入口（`showFooter` 只标记末行）',
               'Univer：表样式无分层，导出把样式名改写成 `xlsx-table-<hash>`，Excel 认不出内置 Medium2',
               'Univer：筛选缺文本 / 日期组 / Top N；数据验证 10/17（缺时间、文本长度、输入提示、拦截）',
               'Univer：60 套内置主题只落实 6 套，7 个显示开关只落实 2 个',
               'SpreadJS：工作表级自定义序列 `customList` 导入即丢，拿状态重排变码点序（值对、状态不对）'],
         figs=[('table-capability-families-v2.png', '同一功能族的子项数：Excel / SpreadJS / Univer Pro 三方覆盖'),
               ('table-unsupported-total-v3.png', '汇总行：Excel 与 SpreadJS 各多出一行「总计」，Univer 传 showFooter 不增行')]),
    dict(code='06', doc='06-公式.md', short='公式',
         cases='519 函数（504 进判定）', judge='504',
         sjs='支持 494/504（98.02%）<br>准确 448/488（91.80%）', sjs_track='支持度 / 准确度',
         uni='支持 491/504（97.42%）<br>准确 439/485（90.52%）', uni_track='支持度 / 准确度',
         extra='导出保真：3774 条公式 / 498 个函数逐格一致，两家 100%',
         verdict='支持面差 3 个函数，准确度差 1.28 pp，两家最大相对误差都在 1e-6 以内；'
                 '默认显示的差异来自缺省有效位数（Excel 10 / SpreadJS 17 / Univer 12），不是算错。',
         gaps=['共同缺口 7 个：`FORECAST.ETS` 全族 4 个 + `INFO` / `PHONETIC` / `DETECTLANGUAGE`',
               '多值溢出：Univer 29/36（`LINEST` 不溢出、`TREND`/`LOGEST` 只存 12 位）',
               'SpreadJS 须显式开启 `allowDynamicArray`，默认关闭'],
         figs=[('formula-display-3way.png', '同一份 xlsx 导入后：三家的默认显示'),
               ('formula-display-zoom.png', '典型差异放大：同一数值、不同有效位数')]),
    dict(code='07', doc='07-绘图对象.md', short='绘图对象',
         cases='85 项（A～I 九组，另有 4 条导入导出观测）', judge='85',
         sjs='79/85（92.9%）', sjs_track='附录 A 判定',
         uni='74/85（87.1%）', uni_track='附录 A 判定',
         extra='8 种图片格式、48 个常规对象、7 张单元格内图片另做导入导出对账',
         verdict='形状、图片、文本框、超链接四类都齐；差异集中在细粒度样式（阴影 / 发光 / 裁剪）'
                 '与文本绑定单元格这类扩展能力。',
         gaps=['Univer：按名称查找对象、替代文字导出落盘、形状文字绑定单元格无入口',
               'SpreadJS：图片压缩无入口（Excel 对象模型同样没有，本项不计分）'],
         figs=[('drawing-imgfmt.png', '图片格式：8 种格式在三方的呈现'),
               ('drawing-C-transform.png', '绘图对象 C 组：旋转与翻转')]),
    dict(code='08', doc='08-数据透视表.md', short='数据透视表',
         cases='71 项（P-A～P-J 十组）', judge='71',
         sjs='63/71（88.7%）', sjs_track='全部用例',
         uni='53/71（74.6%）', uni_track='全部用例',
         extra='两家的短板正好互补：SpreadJS 透视图 0/4，Univer 计算字段 0/5',
         verdict='Univer 在聚合与值显示方式上反超（17/17 对 15/17），但计算字段与计算项 0/5、'
                 '日期分组与标签筛选缺；SpreadJS 恰好相反，透视图整项没有。',
         gaps=['Univer：计算字段 / 计算项 0/5；日期分组、标签筛选缺',
               'SpreadJS：透视图 0/4；值显示方式 15/17'],
         figs=[('pivot-ev-01-calcfield.png', '计算字段三方对照：Univer 无此入口'),
               ('pivot-ev-02-pivotchart.png', '透视图三方对照：SpreadJS 无此对象')]),
    dict(code='09', doc='09-表单控件.md', short='表单控件',
         cases='43 项（控件层）＋ 单元格组件单列', judge='43',
         sjs='43/43（100%）', sjs_track='控件层',
         uni='0/43（0%）', uni_track='控件层',
         extra='导入 19/19 对 0/19；导出包 `ctrlProps`：SJS 19，Univer 0',
         verdict='差距不是「少几个方法」，是建模层次不同：SpreadJS 有浮在网格上的控件对象层，'
                 'Univer 只有单元格类型这一层（2 类，SpreadJS 12 类）。',
         gaps=['Univer：控件对象层整层缺失，API 无入口、导入读回 0、导出 `ctrlProps` 0',
               '单元格组件：Univer 2 类（复选、下拉），SpreadJS 12 类'],
         figs=[('fc-import-compare.png', '表单控件样本导入对照：左 Excel 原件 / 中 SpreadJS / 右 Univer Pro'),
               ('cc-celltypes.png', '单元格组件实测：SpreadJS 12 类逐格渲染')]),
    dict(code='10', doc='10-设计器与Ribbon.md', short='设计器与 Ribbon',
         cases='Excel 224 项一级控件 ＋ 5 套右键菜单 ＋ 142 次点击', judge='224',
         sjs='128/224（57.1%）', sjs_track='Ribbon 一级控件',
         uni='60/224（26.8%）', uni_track='Ribbon 一级控件',
         extra='并入右键菜单后 58.0% vs 29.0%；224 项里 94 项两家都缺（42.0%）',
         verdict='SpreadJS 覆盖 128/224（57.1%），Univer 60/224（26.8%），差 68 项、2.13 倍；'
                 '而且这是单向差——「只有 Univer 有」的仅 2 项。两家都缺的 94 项（Power Query、公式审核、窗口管理）占 42%。',
         gaps=['Univer：只有 5 个 tab、70 个按钮，没有页面布局与审阅；仅 2 项「只有 Univer 有」',
               '两家都缺 94 项（42.0%）：Power Query、Office 脚本、窗口管理、高级插图',
               'SpreadJS 自身最弱：视图与窗口 26.7%、审阅 54.5%'],
         figs=[('ribbon-domain-coverage.png', '按功能域拆覆盖率：SpreadJS 与 Univer 逐域对照'),
               ('ribbon-3way-页面布局.png', '页面布局 tab 三方实拍：Univer 无此 tab')]),
    dict(code='12', doc='12-剪贴板与粘贴.md', short='剪贴板与粘贴',
         cases='76 项（J1～J7；Univer 可判 74）', judge='76 / 74',
         sjs='67/76（88.2%）', sjs_track='全部用例',
         uni='39/74（52.7%）', uni_track='可判用例',
         extra='自动跑批覆盖 48 项（J1/J2/J4/J7），另 28 项靠 Windows 剪贴板原始抓取逐项比对',
         verdict='基础复制 / 剪切 / 粘贴三家都能做，差距在三处：选择性粘贴的参数维度、'
                 '复制通道（SpreadJS 右键复制不写系统剪贴板）、权限与事件可控性。',
         gaps=['Univer：选择性粘贴只有 5 项固定子菜单，运算 / 转置 / 粘贴链接 / 图片等 17 项无入口（6/24）',
               'Univer：导入丢保护态，粘贴可写进锁定格；事件拿不到目标区与粘贴类型',
               'SpreadJS：右键「复制」不写系统剪贴板，跨应用粘贴拿不到内容'],
         figs=[('clip-3way-paste-special.png', '三方选择性粘贴对话框'),
               ('clip-3way-contextmenu.png', '三方右键菜单')]),
    dict(code='14', doc='14-界面观感与迁移成本.md', short='界面观感与迁移成本',
         cases='20 个高频功能入口 ＋ 3 张对照表（无通过率口径）', judge='—',
         sjs='网格 540px · 首屏 27 行 · 底部 50px', sjs_track='骨架',
         uni='网格 640px（80.0%）· 首屏 32 行', uni_track='骨架',
         extra='20 个高频功能：SpreadJS 入口齐、平均多 0.1 击；Univer 缺 3 个入口',
         verdict='SpreadJS 的骨架与 Excel 同构，代价是入口层级深；Univer 默认视觉与 Excel 不同族，'
                 '首屏多 6 行但高频功能缺 3 个入口。',
         gaps=['Univer：20 个高频功能缺 3 个入口；右键菜单分组逻辑与 Excel 不同',
               'SpreadJS：页眉页脚等入口深一层，平均多 0.1 击'],
         figs=[('ui-initial.png', 'S1 空白首屏：三家骨架与信息密度'),
               ('ui-ctxmenu-strip.png', '右键菜单三态：SpreadJS 未复制 / SpreadJS 复制后 / Univer')]),
    dict(code='15', doc='15-SJS超出Excel的特有功能.md', short='SpreadJS 独有能力（缺口清单）',
         cases='269 条核查（源自 605 条功能清单）', judge='—',
         sjs='264 条 Univer 缺口 / 16 个方向', sjs_track='缺口条数',
         uni='整类没有 102 · 不在工作表 72 · 深度不够 90', uni_track='分层',
         extra='核查面 92 个包 / 1020 条命令 ID；另有 14 条外设与内置 UI 候选，8 条成立',
         verdict='264 条缺口分三层：整类没有 102 条（ReportSheet、单元格控件、条码）、不在工作表 72 条（集算表、甘特、AI 助手）、'
                 '深度不够 90 条（迷你图、Ribbon、Worker）。卡住选型的是前两层。',
         gaps=['整类没有 102 条：ReportSheet 52、单元格控件 19、条码 12、单元格状态 10',
               '有但不在工作表 72 条：集算表 51、甘特 18——要拆成独立 App，不能与 sheet 同屏、不能被公式引用',
               '深度不够 90 条：迷你图少 19 种类型、Ribbon 要自己拼、Worker 要自己装配，可用工程量补'],
         figs=[('s15-band-report-sjs-web.png', 'ReportSheet：模板单元格按行列自动扩展，Univer 无此层'),
               ('s15-barcode-sjs-web.png', '条码：12 种码制在单元格内渲染，随行列滚动')]),
    dict(code='17', doc='17-公式-机制与引用.md', short='公式（二）机制与引用',
         cases='50 项（对象 37 + 序列化 10 + 安全 3）', judge='50',
         sjs='49/50（98.0%）', sjs_track='机制层',
         uni='37/50（74.0%）', uni_track='机制层',
         extra='界面层 8 项单列 §2.9，不计入分母；与 06 分母不重叠、不相加',
         verdict='机制层两家均可用，差 12 项集中在引用运算符、计算控制、外部引用序列化、公式保护；'
                 '`A1#` 溢出引用在 Univer 两条路径都不可用：手工输入返回 `#VALUE!`，导入改写后结果由 21 变 1。',
         gaps=['Univer：结构化引用、交集 / 联合运算符缺；计算控制无模式 / 粒度 / 挂起',
               'Univer：外部引用导出成静态值、不生成 `externalLinks`；公式保护无 `protect` / `hidden`',
               'SpreadJS：名称与跨表 3/4（1900-02-29 一条不通过）'],
         figs=[('mech-row-import.png', '导入后默认视图：同一格 Excel 21 / SpreadJS 21 / Univer 1'),
               ('mech-row-roundtrip.png', '导出往返：三份文件全部由 Excel 打开渲染')]),
    dict(code='18', doc='18-界面可配置性.md', short='界面可配置性（二次开发面）',
         cases='54 项（A 外壳 / B 画布 / C 标签栏 / D 右键 / E 命令 / F 主题）', judge='54',
         sjs='S 53 · P 1 · N 0（98.1%）', sjs_track='S/P/N 三档',
         uni='S 31 · P 8 · N 15（57.4%）', uni_track='S/P/N 三档',
         extra='不设 Excel 基准列——问的是「这块 UI 能不能拆」，不是「像不像 Excel」。'
               'S＝公开配置一次生效；P＝入口受限或需重建实例；N＝无入口。'
               'Univer 列为配置项核实、未做界面量测，引用时须带这句，见该报告 §5。',
         verdict='SpreadJS 的界面是一棵可编辑的配置树（选项卡 → 按钮组 → 按钮 → 菜单项四级），'
                 'Univer 是一组整体开关。37.0 pp 的差来自「能不能拆到零件级」，不是「能不能关」。',
         gaps=['Univer：无按钮组级入口，Ribbon 只能整体开关；选项卡不可增删重排',
               'Univer：行列头、标签栏位置与占比、公式栏独立挂载均无对应配置',
               'SpreadJS：整包明暗切换无 setTheme 级入口，要同时换外壳 CSS、表体主题 CSS 并设 spread.options.backColor（默认写死 white，CSS 改不动），运行期还得 refresh()'],
         figs=[('uiconfig-figure.png', '拆掉界面后的实际画面：SJS 默认 / 无 Ribbon / 无侧栏与状态栏 / Univer 默认'),
               ('uiconfig-f02-resources.png', '资源包改词前后：首选项卡「开始」→「探针页」、加粗按钮提示同步改词'),
               ('uiconfig-d-group.png', '右键菜单：置灰（「剪切」转灰）与二级子菜单（悬停弹出子项 A/B）'),
               ('uiconfig-f07-theme.png', '整包明暗主题：默认 / 只换外壳 CSS（深壳白表）/ 三处都改（全深）')]),
]

CASE_JSON = {
    '02': 'print-cases.json', '03': 'worksheet-cases.json',
    '04': 'format-cases.json', '05': 'table-cases.json', '06': 'formula-cases.json',
    '07': 'drawing-cases.json', '08': 'pivot-cases.json', '09': 'formcontrol-cases.json',
    '12': 'clipboard-cases.json', '18': 'uiconfig-cases.json',
}

# 版本矩阵：数据来源与跑批日期（取自各 cases JSON 的 env / at）
VERSIONS = [
    ('01', 'out/data/charts-cases.json ＋ chart-type-verdict.json', '2026-11-07 / 11-09', 'Univer Pro 1.3.1'),
    ('02', 'out/data/print-cases.json', '2026-11-10', 'Univer Pro 1.3.1'),
    ('03', 'out/data/worksheet-cases.json', '2026-11-13', 'Univer Pro 1.3.1'),
    ('04', 'out/data/format-cases.json', '2026-11-16', 'Univer Pro 1.3.1'),
    ('05', 'out/data/table-cases.json', '2026-11-17', 'Univer Pro 1.5.0'),
    ('06', 'out/data/formula-cases.json', '2026-11-08', 'Univer Pro 1.3.1'),
    ('07', 'out/data/drawing-cases.json', '2026-11-07', 'Univer Pro 1.3.1'),
    ('08', 'out/data/pivot-cases.json', '2026-11-16', 'Univer Pro 1.3.1'),
    ('09', 'out/data/formcontrol-cases.json', '2026-11-07', 'Univer Pro 1.3.1'),
    ('10', 'out/data/ribbon-{excel,sjs,univer,matrix}.json', '2026-11', 'Univer Pro 1.3.1'),
    ('12', 'out/data/clipboard-cases.json', '2026-11-16', 'Univer Pro 1.3.1'),
    ('14', 'out/data/ui-observe-*.json ＋ ui-entry-points.json', '2026-11', 'Univer Pro 1.3.1'),
    ('15', 'out/data/s15-*.json（工具 gen_s15_v2.py 直出）', '2026-11-16', 'Univer Pro 1.5.0'),
    ('17', '报告附录 A 逐条（无 JSON）', '2026-11', '1.3.1 口径 / 实测 1.5.0'),
    ('18', 'out/data/uiconfig-cases.json', '2026-11-24', 'Univer Pro 1.3.1'),
]


def webp_data_uri(path):
    im = Image.open(path).convert('RGB')
    if im.width > MAX_W:
        im = im.resize((MAX_W, round(im.height * MAX_W / im.width)), Image.LANCZOS)
    buf = io.BytesIO()
    im.save(buf, 'WEBP', quality=QUALITY, method=4)
    return 'data:image/webp;base64,' + base64.b64encode(buf.getvalue()).decode(), buf.tell()


def tidy_note(s):
    """把抓取时被截断的 note 标注清楚，避免看起来像漏字。"""
    s = (s or '').replace('\n', ' ').strip()
    if s.endswith('…'):
        s += '（原文截断）'
    elif s.endswith('='):
        s += '（空）'
    return s


def collect_cases():
    rows = []
    # 01 图表：63 类型逐型判定（一致 / 降级 / 丢失），与 PASS/FAIL 不是同一把尺子，
    # 故不进 §3 的通过率条形图，只进总表与筛选表，值原样写入不映射。
    p = os.path.join(ROOT, 'out', 'data', 'chart-type-verdict.json')
    if os.path.exists(p):
        for c in json.load(open(p, encoding='utf-8')):
            note = 'Excel 原类型：%s；读回 SJS %s / Univer %s' % (
                c.get('excel', ''), c.get('sjs_read', ''), c.get('uni_read', ''))
            if c.get('sjs_why'):
                note += '；SJS ' + str(c['sjs_why'])
            if c.get('uni_why'):
                note += '；Univer ' + str(c['uni_why'])
            rows.append(dict(m='01', id='CH-%02d' % c['no'],
                             name='%s · %s' % (c.get('sheet', ''), c.get('title', '')),
                             sjs=c.get('sjs', ''), uni=c.get('uni', ''),
                             note=tidy_note(note)))
    for code, fn in CASE_JSON.items():
        p = os.path.join(ROOT, 'out', 'data', fn)
        d = json.load(open(p, encoding='utf-8'))
        for r in d['results']:
            note = r.get('note')
            if not note:
                parts = []
                if r.get('sjsNote'):
                    parts.append('SJS：' + str(r['sjsNote']))
                if r.get('uniNote'):
                    parts.append('Univer：' + str(r['uniNote']))
                note = '　｜　'.join(parts)
            rows.append(dict(m=code, id=r['id'], name=r.get('name', ''),
                             sjs=r.get('sjs', ''), uni=r.get('uni', ''),
                             note=tidy_note(note)))
    return rows


def esc(s):
    return (s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;'))


def md_inline(s):
    """转义后把 `xxx` 变成 <code>xxx</code>。"""
    return re.sub(r'`([^`]+)`', r'<code>\1</code>', esc(s))



# ---------------------------------------------------------------- 性能章节
PERF_JSON = os.path.join(ROOT, '..', '性能测试工程', 'out', 'data', 'perf-cases.json')


def _fmt_ms(v):
    if v is None:
        return '—'
    if v >= 1000:
        return '%.2f s' % (v / 1000.0)
    if v >= 10:
        return '%d ms' % round(v)
    return '%.1f ms' % v


def build_perf():
    """从性能工程的结果 JSON 现算，避免与报告手抄数字对不上。"""
    if not os.path.exists(PERF_JSON):
        return '<p>性能数据文件缺失：<code>性能测试工程/out/data/perf-cases.json</code></p>', {}
    d = json.load(open(PERF_JSON, encoding='utf-8'))
    S = dict((c['id'], c) for c in d['sides']['sjs']['cases'])
    U = dict((c['id'], c) for c in d['sides']['uni']['cases'])
    rows = []
    for cid in sorted(S):
        s, u = S[cid], U[cid]
        ratio = (u['median'] / s['median']) if s['median'] else None
        rows.append(dict(id=cid, cat=s['cat'], title=s['title'],
                         sjs=s['median'], uni=u['median'], ratio=ratio,
                         cv='%d%% / %d%%' % (round(s['cv']), round(u['cv'])),
                         decay_s=s.get('decayPct') or 0, decay_u=u.get('decayPct') or 0,
                         state=('OK' if s['state'] == 'OK' and u['state'] == 'OK' else
                                'SJS ' + s['state'] + ' / Uni ' + u['state']),
                         warn=(s.get('warn') or u.get('warn') or '')))
    normal = [r for r in rows if not r['warn'] and r['ratio']]
    slower_uni = sorted([r for r in normal if r['ratio'] > 1], key=lambda r: -r['ratio'])
    slower_sjs = sorted([r for r in normal if r['ratio'] < 1], key=lambda r: r['ratio'])
    warned = [r for r in rows if r['warn']]

    def ratio_txt(r):
        if not r['ratio']:
            return '—'
        if abs(r['ratio'] - 1) < 0.005:
            return '≈1.00×'
        return ('%.1f×' % r['ratio']) if r['ratio'] >= 10 else ('%.2f×' % r['ratio'])

    top_slow = ''.join(
        '<tr><td><code>%s</code></td><td>%s</td><td class="n">%s</td><td class="n">%s</td>'
        '<td class="n"><b class="r-uni">%s</b></td></tr>'
        % (r['id'], esc(r['title']), _fmt_ms(r['sjs']), _fmt_ms(r['uni']), ratio_txt(r))
        for r in slower_uni[:5])

    top_fast = ''.join(
        '<tr><td><code>%s</code></td><td>%s</td><td class="n">%s</td><td class="n">%s</td>'
        '<td class="n"><b class="r-sjs">%s</b></td></tr>'
        % (r['id'], esc(r['title']), _fmt_ms(r['sjs']), _fmt_ms(r['uni']), ratio_txt(r))
        for r in slower_sjs)

    warn_rows = ''.join(
        '<tr><td><code>%s</code></td><td>%s</td><td class="n">%s</td><td class="n">%s</td>'
        '<td class="n">%s</td><td>%s</td></tr>'
        % (r['id'], esc(r['title']), _fmt_ms(r['sjs']), _fmt_ms(r['uni']), ratio_txt(r), esc(r['warn']))
        for r in warned)

    decay = [r for r in rows if max(abs(r['decay_s']), abs(r['decay_u'])) >= 30]
    decay.sort(key=lambda r: -max(abs(r['decay_s']), abs(r['decay_u'])))
    decay_rows = ''.join(
        '<tr><td><code>%s</code></td><td>%s</td><td class="n">%+.0f%%</td><td class="n">%+.0f%%</td></tr>'
        % (r['id'], esc(r['title']), r['decay_s'], r['decay_u']) for r in decay)

    full_rows = ''.join(
        '<tr><td><code>%s</code></td><td>%s</td><td>%s</td><td class="n">%s</td><td class="n">%s</td>'
        '<td class="n">%s</td><td class="n">%s</td><td>%s</td></tr>'
        % (r['id'], esc(r['cat']), esc(r['title']), _fmt_ms(r['sjs']), _fmt_ms(r['uni']),
           ratio_txt(r), r['cv'], esc(r['state']))
        for r in rows)

    html = f'''
<p>与功能测试同一套样本与环境，只换度量：<b>30 条日常 Excel 高频动作</b>，两侧执行同一动作、同一数据、同一规模，
各跑 1 轮预热 + 3 轮正式，取中位数。判定顺序是「先看状态、再看中位数、最后看 CV」——CV &gt; 10% 的条目只作方向参考。</p>
<div class="stats">
  <div><b>{len(slower_uni)}</b><span>Univer 更慢</span></div>
  <div><b>{len(slower_sjs)}</b><span>SpreadJS 更慢</span></div>
  <div><b>{len(warned)}</b><span>功能校验有告警<br>不并入统计</span></div>
</div>
<p style="font-size:12.5px;color:var(--ink3)">统计面 = 两侧状态均 OK 且功能校验无告警的 {len(normal)} 条；另有 {len(warned)} 条单列。
裸引擎口径（无工具栏），视口 1600×900，每侧独立浏览器进程，每条用例新页面。</p>

<h3>5.1 Univer 更慢的头部 5 条</h3>
<table>
<colgroup><col style="width:58px"><col><col style="width:92px"><col style="width:92px"><col style="width:74px"></colgroup>
<thead><tr><th>ID</th><th>场景</th><th>SpreadJS</th><th>Univer Pro</th><th>倍数</th></tr></thead>
<tbody>{top_slow}</tbody>
</table>

<h3>5.2 SpreadJS 更慢的 {len(slower_sjs)} 条</h3>
<table>
<colgroup><col style="width:58px"><col><col style="width:92px"><col style="width:92px"><col style="width:74px"></colgroup>
<thead><tr><th>ID</th><th>场景</th><th>SpreadJS</th><th>Univer Pro</th><th>倍数</th></tr></thead>
<tbody>{top_fast}</tbody>
</table>

<h3>5.3 另列：功能校验有告警的 {len(warned)} 条</h3>
<p>这几条的耗时反映的是「建面 + 应用条件」的代价，但条件是否真的按语义命中未验证，所以不并入统计、也不进头条。</p>
<table>
<colgroup><col style="width:58px"><col><col style="width:92px"><col style="width:92px"><col style="width:70px"><col style="width:30%"></colgroup>
<thead><tr><th>ID</th><th>场景</th><th>SpreadJS</th><th>Univer Pro</th><th>倍数</th><th>告警</th></tr></thead>
<tbody>{warn_rows}</tbody>
</table>

<div class="callout"><b>中位数看不出的一类问题：同一页连续跑会越跑越慢。</b>
{len(decay)} 条的末轮相对首轮变化超过 30%，Univer 侧最明显（P16 删除 5,000 行 +579%、P24 跨表 VLOOKUP +140%、P17 排序 +80%），
堆增同时达到数百 MB。是否构成内存泄漏需单独立项（本轮未强制 GC，也可能只是待回收内存），但「连续操作明显变慢」可直接复现。</div>
<table>
<colgroup><col style="width:58px"><col><col style="width:110px"><col style="width:110px"></colgroup>
<thead><tr><th>ID</th><th>场景</th><th>SpreadJS 首轮→末轮</th><th>Univer 首轮→末轮</th></tr></thead>
<tbody>{decay_rows}</tbody>
</table>

<h3>5.4 这些数字为什么可信</h3>
<ul class="gaps">
<li><b>每条用例新建页面 + 每侧独立进程</b>：上一条的公式缓存、撤销栈、脏标记不会落到下一条；跨侧零残留。</li>
<li><b>每轮计时前强制 GC + 2×rAF + 120ms 静默</b>：GC 暂停不计入被测动作；每轮前跑一遍固定噪声标尺，偏离基线 &gt; 30% 判噪声轮并就地重测。</li>
<li><b>用例奇偶交替先后 + CV &gt; 10% 自动补测</b>：抵消「后跑的一方机器更热」的系统性偏置；单调劣化的条目不补轮，改单列首轮→末轮。</li>
<li>环境与机器指纹随结果留存（UA / DPR / 视口 / 核数 / 电源计划），详见 <code>性能测试/测试公平性措施.md</code>；每条用例的 API 调用轨迹见 <code>性能测试/API调用实录.md</code>。</li>
</ul>

<h3>5.5 全量 30 条</h3>
<div class="casewrap datafull"><table>
<colgroup><col style="width:54px"><col style="width:66px"><col><col style="width:88px"><col style="width:88px"><col style="width:62px"><col style="width:96px"><col style="width:78px"></colgroup>
<thead><tr><th>ID</th><th>分类</th><th>场景</th><th>SpreadJS</th><th>Univer</th><th>倍数</th><th>CV（SJS / Uni）</th><th>状态</th></tr></thead>
<tbody>{full_rows}</tbody>
</table></div>
<p style="font-size:12.5px;color:var(--ink3)">倍数 = Univer 中位数 ÷ SpreadJS 中位数；&gt; 1 表示 Univer 更慢。逐条明细与每轮原始值见 <code>性能测试/性能对比报告.md</code> 与 <code>data/perf-cases.json</code>。</p>
'''
    return html, dict(slow=len(slower_uni), fast=len(slower_sjs), warn=len(warned),
                      decay=len(decay), normal=len(normal))


# ---------------------------------------------------------------- 界面可配置性章节
UICFG_JSON = os.path.join(ROOT, 'out', 'data', 'uiconfig-cases.json')
UICFG_GRP = {'A': 'A 外壳与区域（工具栏 / 公式栏 / 状态栏 / 侧栏）',
             'B': 'B 画布与滚动（行列头 / 网格线 / 滚动条 / 缩放）',
             'C': 'C 工作表标签（位置 / 占比 / 增删 / 颜色）',
             'D': 'D 右键菜单（清空 / 增删 / 分组 / 文案）',
             'E': 'E 命令与快捷键（显隐 / 置灰 / 绑定 / 撤销列表）',
             'F': 'F 主题与文案（色板 / 字体 / 界面文字）'}


def build_uiconfig():
    """§8 的数全部现算，不手抄；S/P/N 三档不折算成通过率去和别处并列。"""
    if not os.path.exists(UICFG_JSON):
        return '<p>数据文件缺失：<code>out/data/uiconfig-cases.json</code></p>'
    rs = json.load(open(UICFG_JSON, encoding='utf-8'))['results']
    cnt = {}
    for r in rs:
        c = cnt.setdefault(r['grp'], dict(total=0, S=0, P=0, N=0, uS=0, uP=0, uN=0))
        c['total'] += 1
        c[r['sjs']] = c.get(r['sjs'], 0) + 1
        c['u' + r['uni']] = c.get('u' + r['uni'], 0) + 1
    tot = dict(total=0, S=0, P=0, N=0, uS=0, uP=0, uN=0)
    rows = []
    for g in 'ABCDEF':
        c = cnt.get(g)
        if not c:
            continue
        for k in tot:
            tot[k] += c[k]
        rows.append('<tr><td>%s</td><td class="n">%d</td>'
                    '<td class="n"><b>%d / %d / %d</b></td><td class="n">%.1f%%</td>'
                    '<td class="n"><b>%d / %d / %d</b></td><td class="n">%.1f%%</td></tr>'
                    % (esc(UICFG_GRP.get(g, g)), c['total'], c['S'], c['P'], c['N'],
                       c['S'] * 100.0 / c['total'], c['uS'], c['uP'], c['uN'],
                       c['uS'] * 100.0 / c['total']))
    rows.append('<tr><td><b>合计</b></td><td class="n"><b>%d</b></td>'
                '<td class="n"><b>%d / %d / %d</b></td><td class="n"><b>%.1f%%</b></td>'
                '<td class="n"><b>%d / %d / %d</b></td><td class="n"><b>%.1f%%</b></td></tr>'
                % (tot['total'], tot['S'], tot['P'], tot['N'],
                   tot['S'] * 100.0 / tot['total'], tot['uS'], tot['uP'], tot['uN'],
                   tot['uS'] * 100.0 / tot['total']))
    return f'''
<p>这一节和 §7 是两件事：§7 问「像不像 Excel、用户要不要重新学」，这一节问「宿主产品能不能把这块 UI 拆掉重排」。
两家都是开发控件，后者决定集成深度——客户的品牌、角色权限、业务入口都要挂在这层上。</p>
<p>判定不设 Excel 基准列，用 S / P / N 三档：<b>S</b>＝公开配置一次生效；<b>P</b>＝入口受限、需重建实例或只能靠 CSS；
<b>N</b>＝无入口。每条都在页面里造一份带目标配置的实例、渲染后量界面（高度 / 选项卡数 / 菜单项数 / 置灰数 / 真按键计数），
只认界面变了，不认「配置被接受」。</p>
<table>
<colgroup><col><col style="width:56px"><col style="width:118px"><col style="width:64px"><col style="width:118px"><col style="width:64px"></colgroup>
<thead><tr><th>组</th><th>条数</th><th>SpreadJS S/P/N</th><th>S 占比</th><th>Univer S/P/N</th><th>S 占比</th></tr></thead>
<tbody>{''.join(rows)}</tbody>
</table>
<h3>8.1 三条实质差异</h3>
<table>
<thead><tr><th>维度</th><th>SpreadJS Designer 19.2.2</th><th>Univer Pro 1.3.1</th></tr></thead>
<tbody>
<tr><td>能拆到哪一级</td><td><b>四级</b>：选项卡 → 按钮组 → 单个按钮 → 单个菜单项，增删、顺序、置灰、二级子菜单都可改</td><td><b>整块开关</b>：header / toolbar / footer / contextMenu 四组，加菜单项级的 <code>hidden$</code> / <code>disabled$</code></td></tr>
<tr><td>生效时机</td><td>运行期一次 <code>designer.setConfig(cfg)</code> 整树替换</td><td><b>构造期参数</b>，改开关要 dispose 后重建实例——换一套界面等于重挂一个工作簿</td></tr>
<tr><td>结构细节</td><td>标签栏四向位置与占比、行列头分别显隐、滚动条外观与三态、公式栏与状态栏显隐、31 个侧边面板可增删</td><td><code>scrollConfig</code> 15+ 字段、<code>footer</code> 拆成 sheetBar / statisticBar / menus / zoomSlider 四块，<code>addSheetButtonConfig</code> 可配</td></tr>
</tbody>
</table>
<p><b>不是一边倒，但这次也没有反超。</b>F 组（主题与文案）两家都是 7 项里 6 项过——SpreadJS 丢的是整包明暗切换，
Univer 丢的是「运行期改配置」（必须重建实例）；D 组（右键菜单）SpreadJS 9 项全通，Univer 7 项，
差在按对象区域显隐与显式排序。SpreadJS 唯一一项 P 是整包明暗切换：没有 setTheme 级入口，
构建期一次做全要三处同改——外壳 CSS、表体主题 CSS、<code>spread.options.backColor</code>
（单元格底色默认写死 white，任何 CSS 都改不动它），少一样就是「深色 Ribbon + 白色表格」；
运行期换完还要 <code>refresh()</code> 让 canvas 重绘。</p>
<div class="callout"><b>引用这组数时须带上前提：</b>SpreadJS 列全部是界面量测（造实例、渲染、量高度与条目数、真按 Ctrl+Alt+P）；
Univer 列是<b>配置项核实</b>，未做界面量测——Univer 的 DOM 全是 Tailwind 工具类，无语义锚点，临时宿主二次 <code>initUniverPro</code> 只出骨架（canvas 为 0）。
两列证据强度不对等，18 报告 §5 列了 7 条人工复核项。</div>
<p>拆掉界面后的实际画面见 §6 的 18 号卡片（SJS 默认 / 无 Ribbon / 无侧栏与状态栏 / Univer 默认，四格对照）。</p>
'''


def main():
    os.makedirs(OUTDIR, exist_ok=True)
    used = 0
    fig_html = []
    for m in MODULES:
        blocks = []
        for fn, cap in m['figs']:
            p = os.path.join(DOCS, 'assets', fn)
            if not os.path.exists(p):
                print('  缺图', fn)
                continue
            uri, size = webp_data_uri(p)
            used += size
            blocks.append(
                '<figure><img src="%s" alt="%s"><figcaption>%s'
                '<span class="src">assets/%s</span></figcaption></figure>'
                % (uri, esc(cap), esc(cap), fn))
        fig_html.append(''.join(blocks))
        m['_figs'] = ''.join(blocks)

    cases = collect_cases()
    perf_html, perf_stat = build_perf()
    uicfg_html = build_uiconfig()
    modname = dict((m['code'], m['short']) for m in MODULES)
    # CSV
    csv_path = os.path.join(OUTDIR, '用例总表.csv')
    with open(csv_path, 'w', encoding='utf-8-sig', newline='') as f:
        f.write('模块,模块名,用例ID,测试项,SpreadJS判定,Univer Pro判定,判定依据\n')
        for r in cases:
            note = r['note'].replace('"', '""')
            f.write('%s,%s,%s,"%s",%s,%s,"%s"\n' % (r['m'], modname.get(r['m'], ''), r['id'],
                                                    r['name'].replace('"', '""'),
                                                    r['sjs'], r['uni'], note))
    print('用例总表 %d 行 → %s' % (len(cases), csv_path))

    # 统计各模块报告规模
    doc_stat = []
    for m in MODULES:
        p = os.path.join(DOCS, m['doc'])
        t = open(p, encoding='utf-8').read()
        n_fig = len(re.findall(r'!\[[^\]]*\]\(assets/', t))
        n_line = t.count('\n') + 1
        doc_stat.append((m['code'], m['doc'], n_line, n_fig))

    bars = []
    rate = {'02': 100.0, '03': 97.7, '04': 94.8, '05': 98.7, '06': 98.02,
            '07': 92.9, '08': 88.7, '09': 100.0, '12': 88.2, '10': 57.1, '17': 98.0}
    rate_u = {'02': 54.3, '03': 72.7, '04': 77.3, '05': 51.3, '06': 97.42,
              '07': 87.1, '08': 74.6, '09': 0.0, '12': 52.7, '10': 26.8, '17': 74.0}
    for m in MODULES:
        if m['code'] not in rate:
            continue
        bars.append((m['short'], rate[m['code']], rate_u[m['code']]))

    def bar_rows():
        out = []
        for name, a, b in bars:
            out.append(
                '<div class="bar"><span class="bn">%s</span>'
                '<span class="bt"><i class="b1" style="width:%.1f%%"></i></span>'
                '<span class="bv">%.1f%%</span>'
                '<span class="bt"><i class="b2" style="width:%.1f%%"></i></span>'
                '<span class="bv">%.1f%%</span></div>' % (name, a, a, b, b))
        return ''.join(out)

    mod_cards = []
    for m in MODULES:
        gaps = ''.join('<li>%s</li>' % md_inline(g) for g in m['gaps'])
        mod_cards.append(f'''
<section class="mod" id="m{m['code']}">
  <h3><span class="code">{m['code']}</span>{m['short']}<span class="rate">{m['sjs']} ｜ {m['uni']}</span></h3>
  <p class="lede">{md_inline(m['verdict'])}</p>
  <table class="kv">
    <tr><th>用例</th><td>{m['cases']}　可判 {m['judge']}</td></tr>
    <tr><th>SpreadJS</th><td>{m['sjs']} <em>{m['sjs_track']}</em></td></tr>
    <tr><th>Univer Pro</th><td>{m['uni']} <em>{m['uni_track']}</em></td></tr>
    <tr><th>口径备注</th><td>{md_inline(m['extra'])}</td></tr>
    <tr><th>主要缺口</th><td><ul class="gaps">{gaps}</ul></td></tr>
    <tr><th>详版</th><td><code>docs/{m['doc']}</code></td></tr>
  </table>
  {m['_figs']}
</section>''')

    ver_rows = ''.join(
        '<tr><td>%s</td><td>%s</td><td><code>%s</code></td><td class="n">%s</td><td>%s</td></tr>'
        % (c, dict((x['code'], x['short']) for x in MODULES)[c], f, dt, v)
        for c, f, dt, v in VERSIONS)

    doc_rows = ''.join(
        '<tr><td>%s</td><td><code>docs/%s</code></td><td class="n">%d</td><td class="n">%d</td></tr>'
        % (c, d, ln, nf) for c, d, ln, nf in doc_stat)

    top_gaps = [
        ('Univer 缺整层表单控件', '0/43；导入 0/19，导出 `ctrlProps` 0 条',
         '客户模板里的按钮、复选框、单选组、下拉、列表框全部丢失，只能看不能点', '09'),
        ('Univer 打印不认模板的页面设置', '19/35；方向/缩放/页眉页脚回落默认',
         '客户模板「适应 1 页宽」失效，一张表被拆成两页；图表与迷你图打不出来', '02'),
        ('Univer 表的控制面缺失', '39/76；汇总行无开关、样式名哈希化',
         '汇总行只能随导入显示，不能勾选加行；导出后 Excel 认不出内置 Medium2', '05'),
        ('Univer 透视的计算字段与透视图', '计算字段 0/5；日期分组、标签筛选缺',
         '同一份透视表在两家各缺一角：Univer 不会算新增字段，SpreadJS 不会画透视图', '08'),
        ('Univer 筛选与验证只覆盖主干', '筛选 10/17；验证 10/17',
         '文本/日期组/Top N 筛选、时间与文本长度验证、拦截非法输入都缺', '05'),
        ('Univer Ribbon 只覆盖四分之一', '60/224（26.8%）；5 个 tab，无页面布局与审阅',
         '客户按 Excel 功能区的肌肉记忆找不到命令，培训与迁移成本落在用户侧', '10'),
        ('SpreadJS 右键复制不写系统剪贴板', 'J5 跨应用 9/10',
         '与 Word / 记事本 / 浏览器之间粘贴拿不到内容，用户感知明显', '12'),
        ('SpreadJS 工作表级自定义序列丢失', '工作表级 sortState 1 处，`customList` 丢',
         '自定义次序只留在已固化的单元格里，拿状态重排一次就翻成码点序', '05'),
    ]
    gap_rows = ''.join(
        '<tr><td>%d</td><td><b>%s</b></td><td>%s</td><td>%s</td><td><a href="#m%s">§%s</a></td></tr>'
        % (i + 1, md_inline(t), md_inline(k), md_inline(imp), code, code)
        for i, (t, k, imp, code) in enumerate(top_gaps))

    case_json = json.dumps([{'m': r['m'], 'id': r['id'], 'n': r['name'],
                             's': r['sjs'], 'u': r['uni'], 'note': r['note']} for r in cases],
                           ensure_ascii=False)
    mod_json = json.dumps(dict((m['code'], m['short']) for m in MODULES), ensure_ascii=False)

    html = TEMPLATE.format(
        total_cases=len(cases),
        mod_cards=''.join(mod_cards),
        perf_html=perf_html,
        uicfg_html=uicfg_html,
        ver_rows=ver_rows,
        doc_rows=doc_rows,
        gap_rows=gap_rows,
        bar_rows=bar_rows(),
        case_json=case_json,
        mod_json=mod_json,
        embed_mb='%.1f' % (used / 1048576),
        doc_total=len(doc_stat),
        fig_total=sum(x[3] for x in doc_stat),
    )

    out = os.path.join(OUTDIR, '最终报告-功能与性能.html')
    open(out, 'w', encoding='utf-8').write(html)
    print('写出 %s  %.1f KB（内嵌图 %.1f MB）' % (out, os.path.getsize(out) / 1024, used / 1048576))


TEMPLATE = '''<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>SpreadJS 19.2.2 vs Univer Pro · 功能与性能对比测试最终报告</title>
<style>
:root{{
  --ink:#1b2230; --ink2:#485468; --ink3:#78859a; --line:#e3e8f0; --bg:#fff;
  --sjs:#c0392b; --uni:#1a5fb4; --chip:#f4f7fb; --warn:#b45309; --ok:#15803d;
}}
*{{box-sizing:border-box}}
body{{margin:0;background:#f6f8fb;color:var(--ink);
  font:15px/1.75 -apple-system,"Segoe UI","Microsoft YaHei",sans-serif}}
.page{{max-width:1080px;margin:0 auto;background:var(--bg);padding:56px 64px 80px;
  box-shadow:0 0 0 1px var(--line)}}
header.cover{{border-bottom:3px solid var(--ink);padding-bottom:28px;margin-bottom:36px}}
h1{{font-size:31px;line-height:1.3;margin:0 0 12px;letter-spacing:.5px}}
.sub{{color:var(--ink2);font-size:15px}}
.meta{{margin-top:18px;display:flex;flex-wrap:wrap;gap:8px}}
.meta span{{background:var(--chip);border:1px solid var(--line);border-radius:4px;
  padding:3px 9px;font-size:12.5px;color:var(--ink2)}}
h2{{font-size:22px;margin:52px 0 14px;padding-bottom:8px;border-bottom:1px solid var(--line)}}
h2 .no{{color:var(--ink3);font-weight:400;margin-right:10px}}
h3{{font-size:18px;margin:0 0 10px;display:flex;align-items:baseline;gap:10px}}
p{{margin:10px 0}}
.lede{{color:var(--ink2)}}
table{{width:100%;border-collapse:collapse;margin:14px 0;font-size:13.5px}}
th,td{{border-bottom:1px solid var(--line);padding:9px 10px;text-align:left;vertical-align:top}}
thead th{{background:var(--chip);font-weight:600;border-bottom:1px solid #cfd8e6}}
td.n{{text-align:right;font-variant-numeric:tabular-nums}}
code{{background:var(--chip);padding:1px 5px;border-radius:3px;font-size:12.5px;
  font-family:"Cascadia Mono",Consolas,monospace}}
.kv th{{width:112px;color:var(--ink2);font-weight:600;background:#fbfcfe}}
th{{white-space:nowrap}}
#ct td code{{white-space:nowrap}}
ul.gaps{{margin:4px 0;padding-left:20px}}
ul.gaps li{{margin:3px 0}}
.mod{{border:1px solid var(--line);border-radius:8px;padding:22px 24px;margin:22px 0;background:#fff}}
.code{{display:inline-block;background:var(--ink);color:#fff;border-radius:4px;
  padding:1px 7px;font-size:13px;font-weight:600}}
.rate{{margin-left:auto;font-size:13px;color:var(--ink3);font-weight:400;font-variant-numeric:tabular-nums}}
figure{{margin:18px 0 8px}}
figure img{{width:100%;border:1px solid var(--line);border-radius:6px;display:block}}
figcaption{{font-size:12.5px;color:var(--ink2);margin-top:7px;display:flex;gap:10px}}
figcaption .src{{color:var(--ink3);font-family:Consolas,monospace;font-size:11.5px}}
.bar{{display:grid;grid-template-columns:150px 1fr 56px 1fr 56px;gap:8px;align-items:center;
  margin:7px 0;font-size:13px}}
.bar .bn{{color:var(--ink2);white-space:nowrap;font-size:12px}}
.bar .bt{{background:#eef2f8;height:16px;border-radius:3px;overflow:hidden}}
.bar i{{display:block;height:100%}}
.b1{{background:var(--sjs)}} .b2{{background:var(--uni)}}
.bar .bv{{text-align:right;font-variant-numeric:tabular-nums;color:var(--ink2);font-size:12.5px}}
.legend{{display:flex;gap:18px;font-size:12.5px;color:var(--ink2);margin:6px 0 2px}}
.legend i{{display:inline-block;width:10px;height:10px;border-radius:2px;margin-right:5px}}
.callout{{border-left:3px solid var(--warn);background:#fdf8ef;padding:12px 16px;margin:18px 0;
  font-size:13.8px;color:#6b4a12}}
.callout b{{color:var(--warn)}}
.stats{{display:grid;grid-template-columns:repeat(3,1fr);gap:12px;margin:16px 0}}
.stats div{{border:1px solid var(--line);border-radius:8px;padding:14px 16px;background:#fbfcfe}}
.stats b{{display:block;font-size:27px;line-height:1.15;color:var(--ink);font-variant-numeric:tabular-nums}}
.stats span{{font-size:12.5px;color:var(--ink2)}}
.r-uni{{color:var(--uni)}} .r-sjs{{color:var(--sjs)}}
.filters{{display:flex;gap:10px;margin:14px 0;flex-wrap:wrap}}
.filters input,.filters select{{padding:7px 10px;border:1px solid #cfd8e6;border-radius:5px;font-size:13.5px}}
.filters input{{flex:1;min-width:240px}}
.casewrap{{max-height:520px;overflow:auto;border:1px solid var(--line);border-radius:6px}}
.casewrap table{{margin:0;font-size:12.5px;table-layout:fixed;width:100%}}
.casewrap thead th{{position:sticky;top:0;z-index:1}}
.datafull{{max-height:none}}
.PASS{{color:var(--ok);font-weight:600}} .FAIL{{color:var(--sjs);font-weight:600}}
.NA{{color:var(--ink3)}}
.一致{{color:var(--ok);font-weight:600}} .降级{{color:var(--warn);font-weight:600}} .丢失{{color:var(--sjs);font-weight:600}}
.S{{color:var(--ok);font-weight:600}} .P{{color:var(--warn);font-weight:600}} .N{{color:var(--ink3);font-weight:600}}
footer{{margin-top:56px;padding-top:18px;border-top:1px solid var(--line);
  color:var(--ink3);font-size:12.5px}}
@media print{{body{{background:#fff}} .page{{box-shadow:none;padding:0}} .casewrap{{max-height:none}}}}
</style>
</head>
<body>
<div class="page">

<header class="cover">
  <h1>SpreadJS 19.2.2 vs Univer Pro<br>功能与性能对比测试最终报告</h1>
  <div class="sub">以 Excel 365 为基准 · 15 个功能模块 ＋ 30 条性能用例 · {total_cases} 条逐条可判用例 · 含三方对比截图</div>
  <div class="meta">
    <span>基准 Excel 365（16.0.20527）</span>
    <span>SpreadJS 19.2.2（Designer 全量包）</span>
    <span>Univer Pro 1.3.1 / 1.5.0（本地授权 bundle）</span>
    <span>判定口径 PASS / FAIL / NA，UI 降级记 FAIL</span>
    <span>本文件为单文件交付版，{embed_mb} MB 图片已内嵌</span>
  </div>
</header>

<div class="callout"><b>先读这一条。</b>本报告合并 15 份功能测试报告与 3 份性能测试文档，各模块的 Univer 版本不同：<b>05 表、15 缺口清单为 1.5.0</b>（05 含 <code>sheets-table-ui</code>），
16 是 1.3.1 → 1.5.0 的双版本对拍（支撑上面两条为什么能用 1.5.0），其余为 <b>1.3.1</b>；17 页首写 1.3.1，实测 bundle 已是 1.5.0，报告内已注明。每份报告的跑批环境、数据文件与生成日期写在该报告首行，§2 给了总表。跨模块横向比较请留意这一点。</div>

<h2><span class="no">1</span>一页结论</h2>
<p><b>SpreadJS 与 Excel 同构，功能面覆盖更完整；Univer Pro 的骨架已经具备，缺口几乎都在「控制面」——对象能读进来、能画出来，但没有入口去改、也没有入口去开关。</b>三家都不是「能用 / 不能用」的差别，而是同一件事做到第几层。</p>
<table>
<thead><tr><th>问题</th><th>结论</th><th>依据</th></tr></thead>
<tbody>
<tr><td>能不能打开客户的 xlsx 而不失真</td><td>两家都能。对象计数、列定义、样式观感、公式导出逐格一致，无明显丢失</td><td>03 / 04 / 05 / 06 的导入导出对账</td></tr>
<tr><td>能不能像 Excel 一样被用户操作</td><td>SpreadJS 可以；Univer 在表单控件、汇总行、透视计算字段、筛选与验证上缺入口</td><td>§4 Top 缺口 1、3、4、5</td></tr>
<tr><td>界面入口差多少</td><td>Excel 224 项 Ribbon 控件，SpreadJS 有 128 项（57.1%），Univer 60 项（26.8%）；两家都缺 94 项（42.0%）</td><td>10</td></tr>
<tr><td>图表打开后还是原来那张吗</td><td><b>Univer 更强</b>：63 种类型里与 Excel 同型同形态 48 种（76.2%），SpreadJS 37 种（58.7%）；但 SpreadJS 63 种全画得出来，Univer 有 4 种曲面图对象不存在</td><td>01</td></tr>
<tr><td>界面能不能按宿主产品改造</td><td><b>SpreadJS 更强</b>：选项卡 → 按钮组 → 按钮 → 菜单项四级可增删，54 项里 S 档 53（98.1%）；Univer 只有 header / toolbar / footer / contextMenu 整块开关，S 档 31（57.4%）</td><td>18</td></tr>
<tr><td>公式能不能替</td><td>能。支持度差 3 个函数、准确度差 1.28 pp，导出 100% 保真</td><td>06</td></tr>
<tr><td>迁移工作量差在哪</td><td>SpreadJS 骨架同构、入口多 0.1 击；Univer 默认视觉不同族、20 个高频功能缺 3 个入口</td><td>14</td></tr>
<tr><td>跑起来谁更快</td><td>30 条动作里 Univer 慢 19 条、快 8 条；差距最大的是插入行（20×）、连改 100 格（15×）、跨表 VLOOKUP（15×）；SpreadJS 慢的是序列填充、撤销重做、数据验证加选项</td><td>§5</td></tr>
</tbody>
</table>

<h3>1.1 对方强在哪（内部口径，销售也用得上）</h3>
<p>这份报告的主体是我方优势，但三处是 Univer 明确更强，客户一对比就会看到，主动讲比被问出来好：</p>
<table>
<colgroup><col style="width:22%"><col style="width:20%"><col></colgroup>
<thead><tr><th>维度</th><th>数字</th><th>应对口径</th></tr></thead>
<tbody>
<tr><td><b>图表类型保真</b></td><td>一致率 48/63（76.2%）对 37/63（58.7%）</td><td>差距全在三维：SpreadJS 19 种三维类型按平面渲染。客户若要三维图，先问「是不是必须三维」；能接受平面，再谈样式细节（网格线、轴标题、数据标签位置）——那一层 SpreadJS 更准。</td></tr>
<tr><td><b>界面配置的声明方式</b></td><td>D 组两家 7 S / 2 P 打平；F 组两家 6/7 打平</td><td>但两家的「改一处」成本不同：Univer 是<b>一个 config 对象把整棵 UI 说清</b>，构造即定型，逻辑上干净；SpreadJS 运行期 <code>setConfig</code> 会<b>叠加而不卸载</b>旧 Ribbon 节点（实测分组容器 8→15、按钮 30→43），要换一套形态必须重建实例。客户若要做「运行期切两套界面模式」，SpreadJS 这条得先说清楚，别让 POC 演示翻车。</td></tr>
<tr><td><b>个别操作速度</b></td><td>序列填充、撤销重做、数据验证加选项三项 Univer 更快</td><td>这三项都在「连续小操作」上，单次差距是毫秒级；客户更常感知的是导入导出、批量改格、跨表查询，那几项差距是 15–20 倍。</td></tr>
</tbody>
</table>

<h2><span class="no">2</span>版本与数据来源</h2>
<p>每份报告首行都标了跑批数据文件与生成日期，通过率、附录逐条判定均取自该文件（12 的 76 项中有 28 项来自 Windows 剪贴板原始抓取，见该报告首行说明）。</p>
<table>
<thead><tr><th>模块</th><th>能力</th><th>数据文件</th><th>跑批日期</th><th>Univer 版本</th></tr></thead>
<tbody>{ver_rows}</tbody>
</table>

<h2><span class="no">3</span>通过率总表</h2>
<div class="legend"><span><i class="b1"></i>SpreadJS 19.2.2</span><span><i class="b2"></i>Univer Pro</span></div>
{bar_rows}
<p style="font-size:12.5px;color:var(--ink3)">
口径：06 为函数支持度（494/504 与 491/504）；09 为控件层 43 项；10 为 Ribbon 224 项覆盖；17 为机制层 50 项；其余按各报告「可判」分母计算。
14（无通过率）、15（缺口清单，分母是 269 条核查而非通过率）、01 与 18（尺子不同，见下表）不在图内。</p>

<h3>3.1 另外两把尺子：图表保真度与界面可配置性</h3>
<p>这两个模块不能折算成「通过率」并入上图，否则会把不同的问题混成一个数。</p>
<table>
<colgroup><col style="width:15%"><col style="width:20%"><col style="width:19%"><col style="width:19%"><col></colgroup>
<thead><tr><th>模块</th><th>尺子</th><th>SpreadJS 19.2.2</th><th>Univer Pro 1.3.1</th><th>怎么读</th></tr></thead>
<tbody>
<tr><td><b>01 图表</b></td><td>一致 / 降级 / 丢失（三档）</td><td>37 一致 · 26 降级 · 0 丢失<br><b>可用 63/63</b></td><td><b>48 一致</b> · 11 降级 · 4 丢失<br>可用 59/63（93.7%）</td><td>「一致」是打开后还是原来那张图；「可用」是至少画得出来。客户问法不同，答案不同——Univer 赢严格一致率，SpreadJS 赢可用率。</td></tr>
<tr><td><b>18 界面可配置性</b></td><td>S / P / N（三档）</td><td><b>S 53 · P 1 · N 0</b><br>S 档占比 98.1%</td><td>S 31 · P 8 · N 15<br>S 档占比 57.4%</td><td>S 是「公开配置一次生效」，不等于 PASS；这一列问的是「能不能拆」，不设 Excel 基准。见 §8。</td></tr>
</tbody>
</table>

<h2><span class="no">4</span>Top 8 缺口（按业务影响排序）</h2>
<table class="gap">
<colgroup><col style="width:34px"><col style="width:27%"><col style="width:24%"><col><col style="width:52px"></colgroup>
<thead><tr><th>#</th><th>缺口</th><th>实测</th><th>对客户的意义</th><th>详版</th></tr></thead>
<tbody>{gap_rows}</tbody>
</table>

<div class="callout"><b>第 8 条需单独说明：值对不等于状态对。</b>
界面上看不出来——重开文件，<code>E41:E46</code> 仍是「高,高,中,中,低,低」，因为 Excel 已把排序结果固化在单元格里。
丢的是「按自定义序列排」这条状态：SpreadJS 导入后 <code>getSortState()</code> 只剩
<code>{{row:40, col:3, rowCount:6, colCount:2, byRow:true, sortConditions:[{{index:4, ascending:true}}]}}</code>，
<code>customList</code> 已不在内存里。用这条状态「按上次条件再排一次」，同一段值就变成
<code>中,中,低,低,高,高</code>（码点序，中 U+4E2D &lt; 低 U+4F4E &lt; 高 U+9AD8），与原来相反。
<br>分叉的三条路径：<b>模板复用</b>——改数后重排，次序翻转；<b>审计追溯</b>——读不到「当时按什么排的」；
<b>与 Excel 混用</b>——谁最后保存决定上次条件，SpreadJS 存过之后原序列不可恢复。Univer 更彻底：整段 <code>sortState</code> 都不存在。
<br>这也是为什么 76 项的 98.7% 不能读成「等价」：那个分母只判值与结果，不判状态语义。同类写法改动还有表内排序状态，
<code>ref="A83:B89"</code> 被改成 <code>B82:B89</code>（列缩成单列、行号 −1），同样值不动、只在 XML 里现形。</div>

<h2><span class="no">5</span>性能：同样 30 个动作，谁更快</h2>
{perf_html}

<h2><span class="no">6</span>分模块摘要与对比截图</h2>
<p>每模块给 5 行结论 + 2 张代表图，完整截图（共 {fig_total} 张）与逐条用例在各分模块报告里。</p>
{mod_cards}

<h2><span class="no">7</span>迁移成本（摘要）</h2>
<table>
<thead><tr><th>维度</th><th>SpreadJS 19.2.2</th><th>Univer Pro 1.3.1</th></tr></thead>
<tbody>
<tr><td>骨架</td><td>与 Excel 同构：网格 540px / 首屏 27 行 / 底部 50px（Excel 501 / 26 / 53.4）</td><td>不同族：网格 640px（占视口 80.0%）/ 首屏 32 行</td></tr>
<tr><td>20 个高频功能入口</td><td>入口齐备，平均多 0.1 击；页眉页脚等深一层</td><td><b>缺 3 个入口</b>，右键菜单分组逻辑与 Excel 不同</td></tr>
<tr><td>改造点</td><td>补 `allowDynamicArray`、表名重名需自查、复制走内部缓存</td><td>补控件层 / 打印页面设置回填 / 透视计算字段 / 筛选与验证主干</td></tr>
</tbody>
</table>

<h2><span class="no">8</span>界面可配置性（二次开发面）</h2>
{uicfg_html}

<h2><span class="no">9</span>复核须知</h2>
<table>
<thead><tr><th>要做的事</th><th>命令 / 位置</th></tr></thead>
<tbody>
<tr><td>起对照台（必须 HTTPS）</td><td><code>node tools/serve.js 8124</code> → <code>https://127.0.0.1:8124/对比工程/index.html</code></td></tr>
<tr><td>复跑某个模块</td><td><code>node tools/run_cases.js &lt;module&gt;</code>（charts / print / worksheet / format / table / formula / drawing / pivot / formcontrol / clipboard）</td></tr>
<tr><td>复跑界面可配置性</td><td><code>NODE_PATH=../poc-compare/node_modules node tools/run_uiconfig.js 0 54</code>（每条造临时 Designer，Ribbon 全树重建吃内存，脚本每 8 条换页）</td></tr>
<tr><td>单条用例结果</td><td><code>out/data/&lt;module&gt;-cases.json</code> → <code>results[]</code>，字段 <code>id / name / sjs / uni / note</code></td></tr>
<tr><td>样本</td><td>功能：<code>功能测试/样本/</code>（35 份 xlsx，全部由 Excel 365 本体生成）；性能：<code>node tools/gen_perf_samples.js</code> 现生成（大簿不入包）</td></tr>
<tr><td>复跑性能</td><td>在 <code>性能测试工程/</code> 下：<code>node tools/run_perf_cases.js both 3 all</code>（3 轮 + 1 轮预热）</td></tr>
<tr><td>截图</td><td><code>docs/assets/</code>；正文图注末尾给了文件名，图号与用例 ID 在各报告附录里对应</td></tr>
<tr><td>判定口径</td><td><code>docs/00-方法论与工程.md</code> §4（PASS / FAIL / NA、UI 降级 = FAIL、举证五问）</td></tr>
</tbody>
</table>
<div class="callout">授权文件 <code>js/license.js</code> 与 <code>vendor/</code> 下的 Pro bundle 属受控内容，<b>不要随报告外发</b>；复核请在本机工程内跑。</div>

<h2><span class="no">10</span>附录 A　用例总表（可筛选）</h2>
<p>共 {total_cases} 条，来自 11 份机读判定（9 份 <code>*-cases.json</code> ＋ 图表的 <code>chart-type-verdict.json</code> ＋ 可配置性的 <code>uiconfig-cases.json</code>）；
10（覆盖矩阵）、14（界面观测）、15（缺口清单）、17（机制层逐条在报告附录 A）四份没有同格式 JSON，其逐条表在各自报告里。
01 的判定值是「一致 / 降级 / 丢失」，18 是「S / P / N」，都原样写入、不映射成 PASS/FAIL。
同一份内容另出 <code>用例总表.csv</code>（UTF-8 BOM，可直接用 Excel 打开筛选）。</p>
<table class="gap">
<colgroup><col style="width:96px"><col style="width:150px"><col><col style="width:130px"></colgroup>
<thead><tr><th>模块</th><th>总表行数</th><th>与报告分母的差异</th><th>报告分母</th></tr></thead>
<tbody>
<tr><td>01 图表</td><td>63</td><td>逐型判定取 <code>chart-type-verdict.json</code>（63 类）；<code>charts-cases.json</code> 的 103 条是 API 单元口径，不进本表</td><td>63 类型 / 103 API</td></tr>
<tr><td>03 工作表</td><td>141</td><td>13 项是 Excel 本身不具备的能力，单列不计分母</td><td>128</td></tr>
<tr><td>04 格式</td><td>174</td><td>K/L 共 16 条按归属判在 03 / 12；A~J 中 4 条无 Excel 基准，不计入分母</td><td>154</td></tr>
<tr><td>06 公式</td><td>500</td><td>另 4 个特殊函数（<code>SHEET</code>/<code>SHEETS</code>/<code>GETPIVOTDATA</code>/<code>IMAGE</code>）单列在 06 报告 §3.5</td><td>504</td></tr>
<tr><td>07 绘图对象</td><td>89</td><td>89 条为抓取原始输出；07 报告附录 A 人工复核后 85 条（缺 C10 / C11 / F9 / G9，另有 33 条判定差异），<b>以 07 报告附录 A 为准</b></td><td>85</td></tr>
<tr><td>12 剪贴板</td><td>48</td><td>另 28 项靠 Windows 剪贴板原始抓取逐项比对，无单条 PASS/FAIL 字段</td><td>76</td></tr>
<tr><td>18 界面可配置性</td><td>54</td><td>无 PASS/FAIL，判 S / P / N 三档；54 条即分母，无 NA</td><td>54</td></tr>
</tbody>
</table>
<p class="small">其余 4 个模块（02 / 05 / 08 / 09）的总表行数与报告分母一致；每份报告首行都写了自己的数据文件与分母口径。</p>
<div class="filters">
  <select id="fm"><option value="">全部模块</option></select>
  <input id="fq" placeholder="搜索用例 ID / 测试项 / 判定依据…">
</div>
<div class="casewrap"><table id="ct">
<colgroup><col style="width:52px"><col style="width:82px"><col style="width:27%"><col style="width:62px"><col style="width:66px"><col></colgroup>
<thead><tr><th>模块</th><th>ID</th><th>测试项</th><th>SJS</th><th>Univer</th><th>判定依据</th></tr></thead>
<tbody></tbody>
</table></div>

<h2><span class="no">11</span>附录 B　分模块报告索引</h2>
<table>
<thead><tr><th>模块</th><th>文件</th><th>行数</th><th>图数</th></tr></thead>
<tbody>{doc_rows}</tbody>
</table>

<h2><span class="no">12</span>销售与售前总结</h2>
<p>两份成品放在 <code>销售与售前总结/</code>，正文是表格化对照，可直接发客户或做内部培训；这里只列用途与边界，不重复正文。</p>
<table>
<colgroup><col style="width:26%"><col style="width:16%"><col><col style="width:26%"></colgroup>
<thead><tr><th>文件</th><th>对象</th><th>怎么用</th><th>边界</th></tr></thead>
<tbody>
<tr><td><b>01-销售总结-修订版.docx</b></td><td>销售 / 售前，对客户</td>
<td>「客户痛点 → SpreadJS 支持什么 → Univer 对应缺口」四列表。开场先问「有没有正在用的复杂 Excel 模板要持续填报」，有就从模板走一遍，没有就别硬推</td>
<td>只讲已测差异，不承诺未覆盖场景；文中能力对应本轮受测版本</td></tr>
<tr><td><b>02-内部售前总结.docx</b></td><td>内部售前 / 方案</td>
<td>功能支持对照表（界面与开发集成 / 填报 / 公式 / 打印 / 性能…），用于需求确认、演示准备、标书应答</td>
<td><b>内部材料，不外发</b>——含竞品缺口判断与话术</td></tr>
</tbody>
</table>
<div class="callout"><b>三条对外口径，全篇保持一致：</b>
① 不谈「函数数量」和笼统的「全面兼容 Excel」——支持度只差 3 个函数，谈这个容易被反打；
② 主战场是模板报表、复杂填报、业务测算、正式输出——这几项的证据在 02 / 03 / 09 / 12；
③ 图表保真与界面换皮两项 Univer 更强，遇到就按 §1.1 的口径正面谈，绕开反而失分。</div>

<footer>
单文件交付版 · 图片已内嵌（WebP，{embed_mb} MB）· 生成脚本 <code>tools/build_delivery_all.py</code><br>
功能测试方法论见 <code>功能测试/00-方法论与工程.md</code>；性能测试口径见 <code>性能测试/测试公平性措施.md</code>。
</footer>
</div>

<script>
const CASES = {case_json};
const MODNAME = {mod_json};
const mods = [...new Set(CASES.map(c=>c.m))].sort();
const fm = document.getElementById('fm');
mods.forEach(m=>{{const o=document.createElement('option');o.value=m;o.textContent=m+' '+(MODNAME[m]||'');fm.appendChild(o)}});
const tb = document.querySelector('#ct tbody');
const fq = document.getElementById('fq');
function render(){{
  const kw = fq.value.trim().toLowerCase(), m = fm.value;
  const rows = CASES.filter(c => (!m || c.m===m) &&
     (!kw || (c.id+' '+c.n+' '+c.note).toLowerCase().includes(kw))).slice(0, 400);
  tb.innerHTML = rows.map(c=>`<tr><td title="${{MODNAME[c.m]||''}}">${{c.m}}</td><td><code>${{c.id}}</code></td><td>${{esc(c.n)}}</td>
    <td class="${{c.s}}">${{c.s}}</td><td class="${{c.u}}">${{c.u}}</td>
    <td style="color:#5a677c;font-size:12px">${{esc((c.note||'').slice(0,180))}}</td></tr>`).join('');
  if(!rows.length) tb.innerHTML='<tr><td colspan="6" style="padding:16px;color:#8894a6">无匹配</td></tr>';
}}
function esc(s){{return (s||'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;')}}
fm.onchange = render; fq.oninput = render; render();
</script>
</body>
</html>
'''


if __name__ == '__main__':
    main()
