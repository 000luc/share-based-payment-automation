# -*- coding: utf-8 -*-
"""
股份支付成本费用计提自动化工具 — GUI界面
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import threading
import os
import sys
from datetime import datetime

# 更新日志（从新到旧）
更新日志 = """
【v2.2】2026-06-28
- 新增“复核后重新生成”，从已复核大明细表重建月度Sheet和三类EAS导入模板
- 生成前逐人逐月核对“分摊明细累计”与“上账记录”，不一致时列出姓名、月份和差额
- 月度S/T列显示“新归属期计提公式+特殊调整”，调整来源可在“复核调整”Sheet追溯
- 三类EAS模板生成后按分公司复核，全部一致后才输出文件

【v2.1】2026-06-27
- 月费用改为按各期归属日控制，归属后停止对应期计提
- 归属前最后一个月自动补齐日费率四舍五入尾差
- Python计算、EAS金额、分摊明细累计Q/R公式和一致性校验使用同一规则

【v2.0】2026-06-25
- 架构拆分：4200行core.py拆分为core_pkg模块包（config_loader/reader/calculator/generator），core.py保持兼容
- 配置外置：全部业务参数（授予日/行权比例/科目映射/公司编码等）移到config.json，修改参数不再需要改代码
- 性能优化：薪酬表读取合并，每份文件load_workbook从2次减少为1次
- 函数拆分：运行季度计提()的数据读取阶段提取为独立的_读取全部输入()函数
- 单元测试：添加核心计算函数测试9项（总费用/月费用/日费率的正常值和边界条件）
- 清理调试残留：更新CLAUDE.md中已修复bug状态，金额阈值添加计算说明

【v1.6】2026-04-01
- 修复月度sheet SUMIFS列：正确检查S/T列(本期期权/限制性)，用参考行动态替换，不再误判Q/R列
- 新离职人员在最后月自动写入SUMIFS冲销公式（从上账记录拉负数）
- EAS核对去掉新离职排除条件，修复差异误报
- 自检报告生成失败时捕获错误并保留提示，确保文件正常保存
- 预匹配窗口每个字段独立搜索框，支持列头点击排序

【v1.5】2026-04-01
- 修复月度明细表复制时旧离职人员Q/R列公式（SUMIFS→正常天数公式）
- 新增公司自动纳入EAS（改用黑名单排除，不再硬编码EAS公司列表）
- 修复跨月成本中心匹配（部门对照表按月读取，解决组织架构变动导致编码错误）
- 新增EAS凭证vs核算映射的分公司×月份双向核对（自检报告第5项）
- 预匹配窗口增加筛选（公司/月份/来源）和"仅显示跨月变动"功能
- 分公司累计标黄验证公式自动填充完整
- 分性质累计新增本季度汇总列
- 分对象累计新增年度汇总、季度汇总和标黄验证公式

【v1.4】2026-04-01
- 修复分摊明细累计：历史离职人员I列正确标记为"否"，新增行I列用纯值
- 修复上账记录格式：日期mm-dd-yy、辅助列用公式、金额会计格式、成本中心/部门名称补全
- 清除所有sheet的自动筛选和隐藏行（避免SUBTOTAL合计因筛选漏算）
- 修复递延所得税sheet：收盘价/累计月数/SUMIF公式/归属期引用自动更新
- 去掉行权价和授予价输入框（固定值14.56和8.68）
- 默认路径留空，年份季度自动定位当前季度
- 优化运行日志和自检报告
- 运行耗时显示在日志末尾和完成弹窗中

【v1.3】2026-03-31
- 修复递延所得税sheet：收盘价、累计计提月数、累计期权/限制性SUMIF公式、归属期/上账公司引用自动更新
- 修复大明细表合并单元格写入报错（分公司累计/分性质累计/分对象累计的汇总核对列区域）
- 去掉行权价和授予价输入框（固定值14.56和8.68，无需每次输入）
- 默认输入输出路径留空，由用户自行选择
- 年份和季度自动定位到当前季度

【v1.2】2026-03-30
- 新增预匹配成本中心功能（第一步复核）
- 支持双击修改匹配结果
- 从上账记录回补未匹配人员

【v1.1】2026-03-29
- 完成核心计算引擎：加速法月费用、正常计提EAS凭证、离职冲销、母公司长投、递延所得税
- 输出季度工作簿和增量更新大明细表
- 自检校验功能

【v1.0】2026-03-28
- 初始版本：GUI界面 + PyInstaller打包
""".strip()


def _当前季度():
    """根据当前日期返回(年份, 季度)"""
    now = datetime.now()
    季度 = (now.month - 1) // 3 + 1
    return now.year, 季度


class 复核窗口(tk.Toplevel):
    """成本中心匹配结果复核窗口"""

    def __init__(self, parent, 匹配结果, 未匹配, 确认回调,
                 部门编码变动=None, 各月原始部门对照=None, 月份名列表=None):
        super().__init__(parent)
        self.title('成本中心匹配复核')
        self.geometry('1200x850')
        self.确认回调 = 确认回调
        self.匹配结果 = 匹配结果
        self.未匹配 = 未匹配
        self.修改记录 = {}
        self.部门对照修改记录 = {}  # {(部门名称, 月份名): (费用性质, 核算项目列表)}
        self.所有items = []  # 保存所有item的id
        self.已分离items = []  # 被筛选隐藏的items
        self.部门编码变动 = 部门编码变动 or []
        self.各月原始部门对照 = 各月原始部门对照 or {}
        self.月份名列表 = 月份名列表 or []

        # 找出跨月变动人员（同一人在不同月份公司或成本中心不同）
        self.变动人员 = set()
        人月数据 = {}  # {姓名: {月份: (公司, 成本中心)}}
        for m in 匹配结果:
            人月数据.setdefault(m['姓名'], {})[m['月份']] = (m['公司简称'], m['成本中心'])
        for 姓名, 月数据 in 人月数据.items():
            值集 = set(月数据.values())
            if len(值集) > 1:
                self.变动人员.add(姓名)

        self._排序列 = None
        self._排序升序 = True

        self._创建提示区(len(匹配结果), len(未匹配))
        if self.部门编码变动:
            self._创建编码变动区()
        self._创建筛选区(匹配结果, 未匹配)
        self._创建表格区(匹配结果, 未匹配)
        self._创建底部按钮()
        self.grab_set()

    def _创建提示区(self, 匹配数, 未匹配数):
        框 = ttk.Frame(self, padding=(10, 10, 10, 0))
        框.pack(fill='x')
        ttk.Label(框, text=f'已匹配 {匹配数} 条，未匹配 {未匹配数} 条。'
                  + (f' 跨月变动 {len(self.变动人员)} 人。' if self.变动人员 else ''),
                  font=('微软雅黑', 11)).pack(side='left')
        ttk.Label(框, text='双击可修改公司/成本中心/部门。红=未匹配 绿=跨月变动。',
                  foreground='gray').pack(side='left', padx=10)

    def _创建编码变动区(self):
        """在筛选区上方展示部门成本中心编码变动，支持多选+批量操作"""
        框 = ttk.LabelFrame(self, text=f'成本中心编码变动（检测到 {len(self.部门编码变动)} 个部门，'
                            '默认使用最新月编码）',
                            padding=(6, 4))
        框.pack(fill='x', padx=10, pady=(5, 2))

        # 构建列：部门名称 + 每月编码
        列 = ['部门名称'] + self.月份名列表
        树框 = ttk.Frame(框)
        树框.pack(fill='x', expand=True)

        self.变动树 = ttk.Treeview(树框, columns=列, show='headings',
                                   height=min(len(self.部门编码变动), 5),
                                   selectmode='extended')  # 支持多选

        self.变动树.column('部门名称', width=250, minwidth=100)
        self.变动树.heading('部门名称', text='部门名称')
        for 月 in self.月份名列表:
            self.变动树.column(月, width=180, minwidth=80)
            后缀 = '(默认)' if 月 == self.月份名列表[-1] else ''
            self.变动树.heading(月, text=f'{月} {后缀}')

        self.变动树.tag_configure('已改回', background='#FFE4B5')

        # 构建部门名→变动信息的索引（方便后续查找）
        self._变动索引 = {变动['部门名称']: 变动 for 变动 in self.部门编码变动}

        # 插入数据
        for 变动 in self.部门编码变动:
            值 = [变动['部门名称']]
            最新编码 = 变动['最新编码']
            for 月 in self.月份名列表:
                月编码信息 = 变动['各月编码'].get(月)
                if 月编码信息:
                    编码 = 月编码信息[0]
                    if 编码 != 最新编码 and 月 != self.月份名列表[-1]:
                        值.append(f'{最新编码} (原:{编码})')
                    else:
                        值.append(编码 or '')
                else:
                    值.append('(无)')
            self.变动树.insert('', 'end', values=值)

        滚动 = ttk.Scrollbar(树框, orient='vertical', command=self.变动树.yview)
        self.变动树.configure(yscrollcommand=滚动.set)
        self.变动树.pack(side='left', fill='x', expand=True)
        滚动.pack(side='right', fill='y')

        # 操作按钮区：Ctrl+A全选 + 每个非默认月一个"改回原始编码"按钮 + 恢复默认
        按钮框 = ttk.Frame(框)
        按钮框.pack(fill='x', pady=(4, 0))

        ttk.Label(按钮框, text='操作：先选中行（Ctrl+A全选），再点按钮批量修改',
                  foreground='gray').pack(side='left')

        # 恢复默认按钮（放最右边）
        ttk.Button(按钮框, text='选中行恢复默认(最新月)',
                   command=self._批量恢复默认).pack(side='right', padx=3)

        # 每个非默认月一个按钮
        for 月 in self.月份名列表[:-1]:  # 排除最后一个月（它就是默认）
            ttk.Button(按钮框, text=f'选中行{月}改回原始编码',
                       command=lambda m=月: self._批量用原始编码(m)).pack(side='right', padx=3)

        # 全选快捷键
        self.变动树.bind('<Control-a>', lambda e: self.变动树.selection_set(
            self.变动树.get_children()))

    def _应用编码覆盖(self, 部门名称, 月份名, 新编码):
        """将指定部门+月份的成本中心编码覆盖为新编码，并记录到部门对照修改记录"""
        变动信息 = self._变动索引.get(部门名称)
        if not 变动信息:
            return
        最新编码 = 变动信息['最新编码'] or ''
        if 新编码 == 最新编码:
            # 恢复默认，移除覆盖
            self.部门对照修改记录.pop((部门名称, 月份名), None)
        else:
            # 从原始部门对照获取完整数据，替换成本中心编码
            原始对照 = self.各月原始部门对照.get(月份名, {}).get(部门名称)
            if not 原始对照:
                原始对照 = self.各月原始部门对照.get(self.月份名列表[-1], {}).get(部门名称)
            if 原始对照:
                费用性质, 核算项目 = 原始对照
                新核算项目 = []
                for 项 in 核算项目:
                    if 项[0] == '成本中心':
                        新核算项目.append(('成本中心', 新编码, 项[2]))
                    else:
                        新核算项目.append(项)
                self.部门对照修改记录[(部门名称, 月份名)] = (费用性质, 新核算项目)

    def _批量用原始编码(self, 目标月份):
        """将选中行的指定月份改回该月的原始编码"""
        选中 = self.变动树.selection()
        if not 选中:
            return
        月列索引 = self.月份名列表.index(目标月份) + 1  # +1因为第0列是部门名称
        修改数 = 0
        for item in 选中:
            当前值 = list(self.变动树.item(item, 'values'))
            部门名称 = 当前值[0]
            变动信息 = self._变动索引.get(部门名称)
            if not 变动信息:
                continue
            原始月编码 = 变动信息['各月编码'].get(目标月份)
            if not 原始月编码:
                continue
            原始编码 = 原始月编码[0]
            最新编码 = 变动信息['最新编码'] or ''
            if 原始编码 == 最新编码:
                continue  # 该月编码和最新月一样，无需改
            # 更新显示
            当前值[月列索引] = f'{原始编码} (已改回)'
            self.变动树.item(item, values=当前值, tags=('已改回',))
            # 记录覆盖
            self._应用编码覆盖(部门名称, 目标月份, 原始编码)
            修改数 += 1

    def _批量恢复默认(self):
        """将选中行的所有非默认月恢复为最新月编码（撤销之前的修改）"""
        选中 = self.变动树.selection()
        if not 选中:
            return
        for item in 选中:
            当前值 = list(self.变动树.item(item, 'values'))
            部门名称 = 当前值[0]
            变动信息 = self._变动索引.get(部门名称)
            if not 变动信息:
                continue
            最新编码 = 变动信息['最新编码'] or ''
            for i, 月 in enumerate(self.月份名列表[:-1]):
                月列索引 = i + 1
                原始月编码 = 变动信息['各月编码'].get(月)
                原始编码 = 原始月编码[0] if 原始月编码 else ''
                if 原始编码 and 原始编码 != 最新编码:
                    当前值[月列索引] = f'{最新编码} (原:{原始编码})'
                else:
                    当前值[月列索引] = 最新编码
                # 移除覆盖
                self.部门对照修改记录.pop((部门名称, 月), None)
            self.变动树.item(item, values=当前值, tags=())

    def _创建筛选区(self, 匹配结果, 未匹配):
        框 = ttk.LabelFrame(self, text='筛选（每列均可输入关键词，实时过滤）', padding=(6, 4))
        框.pack(fill='x', padx=10, pady=5)

        # 列名 → (变量名, 宽度, 是否用下拉框, 下拉选项)
        列配置 = [
            ('姓名',   '搜索变量',      10, False, None),
            ('月份',   '搜索月份',       7, False, None),
            ('公司',   '搜索公司',      10, False, None),
            ('成本中心','搜索成本中心', 16, False, None),
            ('部门',   '搜索部门',      16, False, None),
            ('来源',   '搜索来源',       8, False, None),
            ('期权',   '搜索期权',       8, False, None),
            ('限制性', '搜索限制性',     8, False, None),
        ]

        for col_idx, (标签, 变量名, 宽度, _, __) in enumerate(列配置):
            ttk.Label(框, text=f'{标签}:').grid(row=0, column=col_idx * 2, sticky='w', padx=(4, 0))
            var = tk.StringVar()
            setattr(self, 变量名, var)
            var.trace_add('write', self._执行筛选)
            ttk.Entry(框, textvariable=var, width=宽度).grid(row=0, column=col_idx * 2 + 1, padx=(2, 6))

        # 仅显示跨月变动（放在最后）
        self.仅变动 = tk.BooleanVar(value=False)
        ttk.Checkbutton(框, text='仅跨月变动', variable=self.仅变动,
                        command=self._执行筛选).grid(row=0, column=len(列配置) * 2, padx=(6, 0))

        # 清空所有筛选按钮
        def _清空筛选():
            for _, 变量名, _, _, __ in 列配置:
                getattr(self, 变量名).set('')
            self.仅变动.set(False)
        ttk.Button(框, text='清空', command=_清空筛选).grid(row=0, column=len(列配置) * 2 + 1, padx=4)

    def _创建表格区(self, 匹配结果, 未匹配):
        框 = ttk.Frame(self, padding=(10, 0, 10, 0))
        框.pack(fill='both', expand=True)

        列 = ('序号', '姓名', '月份', '公司', '成本中心', '部门', '来源', '期权', '限制性')
        self.树 = ttk.Treeview(框, columns=列, show='headings', height=22)

        列宽 = {'序号': 45, '姓名': 70, '月份': 65, '公司': 90, '成本中心': 160,
                '部门': 200, '来源': 65, '期权': 80, '限制性': 80}
        for c in 列:
            self.树.heading(c, text=c, command=lambda col=c: self._点击列头(col))
            self.树.column(c, width=列宽.get(c, 80), minwidth=40)

        滚动Y = ttk.Scrollbar(框, orient='vertical', command=self.树.yview)
        滚动X = ttk.Scrollbar(框, orient='horizontal', command=self.树.xview)
        self.树.configure(yscrollcommand=滚动Y.set, xscrollcommand=滚动X.set)

        self.树.grid(row=0, column=0, sticky='nsew')
        滚动Y.grid(row=0, column=1, sticky='ns')
        滚动X.grid(row=1, column=0, sticky='ew')
        框.grid_rowconfigure(0, weight=1)
        框.grid_columnconfigure(0, weight=1)

        # 颜色标记
        self.树.tag_configure('未匹配', background='#FFE0E0')
        self.树.tag_configure('补充', background='#E0F0FF')
        self.树.tag_configure('上账回补', background='#FFF3D0')
        self.树.tag_configure('变动', background='#D5F5D5')

        # 按姓名+月份排序插入数据
        排序后 = sorted(匹配结果, key=lambda m: (m['姓名'], m['月份']))
        序号 = 0
        for m in 排序后:
            序号 += 1
            if m['姓名'] in self.变动人员:
                tag = '变动'
            elif m['来源'] == '固定补充':
                tag = '补充'
            elif m['来源'] == '上账回补':
                tag = '上账回补'
            else:
                tag = ''
            item = self.树.insert('', 'end', values=(
                序号, m['姓名'], m['月份'], m['公司简称'], m['成本中心'],
                m['部门名称'], m['来源'], f'{m["期权"]:.2f}', f'{m["限制性"]:.2f}'
            ), tags=(tag,) if tag else ())
            self.所有items.append(item)

        for u in 未匹配:
            序号 += 1
            item = self.树.insert('', 'end', values=(
                序号, u['姓名'], u['月份'], '', '', '', '未匹配',
                f'{u["期权"]:.2f}', f'{u["限制性"]:.2f}'
            ), tags=('未匹配',))
            self.所有items.append(item)

        self.树.bind('<Double-1>', self._双击编辑)

    _列名顺序 = ('序号', '姓名', '月份', '公司', '成本中心', '部门', '来源', '期权', '限制性')

    def _点击列头(self, 列名):
        """点击列头时按该列排序（升降切换），并在列头显示▲▼箭头"""
        if self._排序列 == 列名:
            self._排序升序 = not self._排序升序
        else:
            self._排序列 = 列名
            self._排序升序 = True

        列索引 = self._列名顺序.index(列名)

        def 取排序键(item):
            try:
                vals = self.树.item(item, 'values')
            except Exception:
                return (1, '')
            val = vals[列索引] if vals else ''
            try:
                return (0, float(str(val).replace(',', '')))
            except (ValueError, TypeError):
                return (1, str(val))

        self.所有items.sort(key=取排序键, reverse=not self._排序升序)

        # 先全部 reattach 再重新筛选
        self.已分离items.clear()
        for item in self.所有items:
            try:
                self.树.reattach(item, '', 'end')
            except Exception:
                pass
        self._执行筛选()

        # 更新列头箭头
        for c in self._列名顺序:
            箭头 = (' ▲' if self._排序升序 else ' ▼') if c == 列名 else ''
            self.树.heading(c, text=c + 箭头)

    def _执行筛选(self, *args):
        # 列索引对应：0序号 1姓名 2月份 3公司 4成本中心 5部门 6来源 7期权 8限制性
        筛选条件 = [
            (self.搜索变量.get().strip(),    1),
            (self.搜索月份.get().strip(),    2),
            (self.搜索公司.get().strip(),    3),
            (self.搜索成本中心.get().strip(),4),
            (self.搜索部门.get().strip(),    5),
            (self.搜索来源.get().strip(),    6),
            (self.搜索期权.get().strip(),    7),
            (self.搜索限制性.get().strip(),  8),
        ]
        仅变动 = self.仅变动.get()

        # 先恢复所有已分离的
        for item in self.已分离items:
            try:
                self.树.reattach(item, '', 'end')
            except tk.TclError:
                pass
        self.已分离items.clear()

        for item in self.所有items:
            try:
                vals = self.树.item(item, 'values')
            except tk.TclError:
                continue
            显示 = True
            for 关键词, 列idx in 筛选条件:
                if 关键词 and 关键词 not in str(vals[列idx]):
                    显示 = False
                    break
            if 仅变动 and str(vals[1]) not in self.变动人员:
                显示 = False

            if not 显示:
                self.树.detach(item)
                self.已分离items.append(item)

    def _双击编辑(self, event):
        item = self.树.identify_row(event.y)
        col = self.树.identify_column(event.x)
        if not item or not col:
            return
        col_idx = int(col.replace('#', '')) - 1
        if col_idx not in (3, 4, 5):
            return

        列名 = ['序号', '姓名', '月份', '公司', '成本中心', '部门', '来源', '期权', '限制性']
        当前值 = self.树.item(item, 'values')

        编辑窗 = tk.Toplevel(self)
        编辑窗.title(f'修改 {当前值[1]} {当前值[2]} 的{列名[col_idx]}')
        编辑窗.geometry('400x100')
        编辑窗.grab_set()

        ttk.Label(编辑窗, text=f'{列名[col_idx]}:', padding=10).pack(anchor='w')
        输入 = ttk.Entry(编辑窗, width=50)
        输入.insert(0, 当前值[col_idx])
        输入.pack(padx=10)
        输入.focus()

        def 确认(e=None):
            新值 = list(当前值)
            新值[col_idx] = 输入.get()
            新值[6] = '手动修改'
            self.树.item(item, values=新值)
            self.树.item(item, tags=())
            key = (新值[1], 新值[2])
            self.修改记录[key] = (新值[3], 新值[4], 新值[5])
            编辑窗.destroy()

        输入.bind('<Return>', 确认)
        ttk.Button(编辑窗, text='确定', command=确认).pack(pady=5)

    def _创建底部按钮(self):
        框 = ttk.Frame(self, padding=10)
        框.pack(fill='x')
        ttk.Button(框, text='确认并生成EAS', command=self._确认).pack(side='right')
        ttk.Button(框, text='导出跨月变动明细', command=self._导出变动明细).pack(side='right', padx=10)
        ttk.Button(框, text='取消', command=self.destroy).pack(side='right', padx=10)

    def _导出变动明细(self):
        """将跨月变动人员的数据导出为Excel文件"""
        from movement_exporter import 导出跨月变动

        文件路径 = filedialog.asksaveasfilename(
            title='保存跨月变动明细',
            defaultextension='.xlsx',
            filetypes=[('Excel文件', '*.xlsx')],
        )
        if not 文件路径:
            return

        try:
            导出跨月变动(文件路径, self.匹配结果, self.变动人员)
        except ValueError as e:
            messagebox.showinfo('提示', '没有跨月变动人员数据')
            return
        messagebox.showinfo('完成', f'跨月变动明细已保存到\n{文件路径}')

    def _确认(self):
        self.确认回调(self.修改记录, self.部门对照修改记录)
        self.destroy()


class 主界面(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title('股份支付成本费用计提自动化工具')
        self.geometry('700x760')
        self.resizable(False, False)
        self._预匹配数据 = None

        # 创建界面
        self._创建输入区()
        self._创建参数区()
        self._创建复核重生成区()
        self._创建按钮区()
        self._创建日志区()

    def _创建输入区(self):
        """文件夹选择区域"""
        框架 = ttk.LabelFrame(self, text='文件路径', padding=10)
        框架.pack(fill='x', padx=15, pady=(15, 5))

        ttk.Label(框架, text='输入文件夹:').grid(row=0, column=0, sticky='w', pady=3)
        self.输入路径 = tk.StringVar(value='')
        ttk.Entry(框架, textvariable=self.输入路径, width=55).grid(row=0, column=1, padx=5)
        ttk.Button(框架, text='选择...', command=lambda: self._选择文件夹(self.输入路径)).grid(row=0, column=2)

        ttk.Label(框架, text='输出文件夹:').grid(row=1, column=0, sticky='w', pady=3)
        self.输出路径 = tk.StringVar(value='')
        ttk.Entry(框架, textvariable=self.输出路径, width=55).grid(row=1, column=1, padx=5)
        ttk.Button(框架, text='选择...', command=lambda: self._选择文件夹(self.输出路径)).grid(row=1, column=2)

    def _创建参数区(self):
        """季度参数区域"""
        框架 = ttk.LabelFrame(self, text='季度参数', padding=10)
        框架.pack(fill='x', padx=15, pady=5)

        当前年, 当前季 = _当前季度()

        ttk.Label(框架, text='年份:').grid(row=0, column=0, sticky='w', pady=3)
        self.年份 = tk.IntVar(value=当前年)
        ttk.Spinbox(框架, textvariable=self.年份, from_=2024, to=2030, width=8).grid(row=0, column=1, sticky='w', padx=5)

        ttk.Label(框架, text='季度:').grid(row=0, column=2, sticky='w', padx=(20, 0))
        self.季度 = tk.IntVar(value=当前季)
        季度框 = ttk.Combobox(框架, textvariable=self.季度, values=[1, 2, 3, 4], width=5, state='readonly')
        季度框.grid(row=0, column=3, sticky='w', padx=5)

        ttk.Label(框架, text='季末收盘价:').grid(row=1, column=0, sticky='w', pady=3)
        self.收盘价 = tk.DoubleVar(value=0.0)
        ttk.Entry(框架, textvariable=self.收盘价, width=10).grid(row=1, column=1, sticky='w', padx=5)

    def _创建按钮区(self):
        """运行按钮和进度条"""
        框架 = ttk.Frame(self, padding=(15, 5))
        框架.pack(fill='x')

        self.预匹配按钮 = ttk.Button(框架, text='第一步：预匹配成本中心', command=self._开始预匹配)
        self.预匹配按钮.pack(side='left')

        self.运行按钮 = ttk.Button(框架, text='直接运行（跳过复核）', command=self._开始运行)
        self.运行按钮.pack(side='left', padx=10)

        self.打开输出按钮 = ttk.Button(框架, text='打开输出文件夹', command=self._打开输出文件夹, state='disabled')
        self.打开输出按钮.pack(side='left', padx=5)

        # 更新日志按钮
        self.日志按钮 = ttk.Button(框架, text='更新日志', command=self._显示更新日志)
        self.日志按钮.pack(side='right')

        self.进度标签 = ttk.Label(框架, text='就绪')
        self.进度标签.pack(side='right', padx=10)

        self.进度条 = ttk.Progressbar(self, length=670, mode='determinate')
        self.进度条.pack(padx=15, pady=5)

    def _创建复核重生成区(self):
        """复核后重新生成入口。"""
        框架 = ttk.LabelFrame(self, text='复核后重新生成', padding=10)
        框架.pack(fill='x', padx=15, pady=5)
        ttk.Label(框架, text='复核文件:').grid(row=0, column=0, sticky='w')
        self.复核文件路径 = tk.StringVar(value='')
        ttk.Entry(框架, textvariable=self.复核文件路径, width=50).grid(row=0, column=1, padx=5)
        ttk.Button(框架, text='选择文件...', command=self._选择复核文件).grid(row=0, column=2)
        self.复核重生成按钮 = ttk.Button(
            框架, text='检查并重新生成', command=self._开始复核重生成)
        self.复核重生成按钮.grid(row=1, column=1, sticky='w', padx=5, pady=(8, 0))

    def _创建日志区(self):
        """日志输出区域"""
        框架 = ttk.LabelFrame(self, text='运行日志', padding=5)
        框架.pack(fill='both', expand=True, padx=15, pady=(5, 15))

        self.日志框 = tk.Text(框架, height=14, wrap='word', state='disabled',
                           font=('Consolas', 9))
        滚动条 = ttk.Scrollbar(框架, command=self.日志框.yview)
        self.日志框.configure(yscrollcommand=滚动条.set)
        self.日志框.pack(side='left', fill='both', expand=True)
        滚动条.pack(side='right', fill='y')

    def _选择文件夹(self, 变量):
        初始目录 = 变量.get() if 变量.get() and os.path.isdir(变量.get()) else None
        路径 = filedialog.askdirectory(initialdir=初始目录)
        if 路径:
            变量.set(路径)

    def _选择复核文件(self):
        路径 = filedialog.askopenfilename(
            title='选择复核后的股份支付费用分摊文件',
            filetypes=[('Excel工作簿', '*.xlsx')])
        if 路径:
            self.复核文件路径.set(路径)

    def _开始复核重生成(self):
        if not os.path.isfile(self.复核文件路径.get()):
            messagebox.showerror('错误', '请选择复核后的股份支付费用分摊文件')
            return
        if not self.输出路径.get():
            messagebox.showerror('错误', '请选择输出文件夹')
            return
        os.makedirs(self.输出路径.get(), exist_ok=True)
        self._清空日志()
        self._禁用按钮()
        self._写日志('开始检查复核文件...')
        threading.Thread(target=self._执行复核重生成, daemon=True).start()

    def _执行复核重生成(self):
        try:
            from review_regenerator import 从复核文件重生成
            结果 = 从复核文件重生成(
                self.复核文件路径.get(), self.输出路径.get(),
                self.年份.get(), self.季度.get(), self._进度回调)
            self.after(0, self._显示复核重生成结果, 结果)
        except Exception as e:
            import traceback
            traceback.print_exc()
            self.after(0, self._显示错误, str(e))

    def _显示复核重生成结果(self, 结果):
        from review_regenerator import 格式化复核问题
        if not 结果['成功']:
            self._写日志('检查未通过，未生成任何文件：')
            for 问题 in 结果.get('问题', []):
                self._写日志('  ' + 格式化复核问题(问题))
            self._启用按钮()
            self.进度标签.config(text='检查未通过')
            messagebox.showwarning('检查未通过', '分摊明细累计与上账记录不一致，未生成文件。')
            return

        self._写日志('逐人逐月检查通过')
        self._写日志('三类导入模板分公司复核通过')
        self._写日志('输出文件：')
        for 路径 in 结果['输出文件'].values():
            self._写日志(f'  {os.path.basename(路径)}')
        self._启用按钮()
        self.打开输出按钮.configure(state='normal')
        messagebox.showinfo('完成', '复核后重新生成完成。')

    def _写日志(self, 文本):
        self.日志框.configure(state='normal')
        self.日志框.insert('end', 文本 + '\n')
        self.日志框.see('end')
        self.日志框.configure(state='disabled')

    def _更新进度(self, 描述, 百分比):
        self.进度条['value'] = 百分比
        self.进度标签.config(text=描述)
        self._写日志(f'[{百分比:3d}%] {描述}')

    def _进度回调(self, 描述, 百分比):
        self.after(0, self._更新进度, 描述, 百分比)

    def _清空日志(self):
        self.日志框.configure(state='normal')
        self.日志框.delete('1.0', 'end')
        self.日志框.configure(state='disabled')

    def _禁用按钮(self):
        self.预匹配按钮.configure(state='disabled')
        self.运行按钮.configure(state='disabled')
        self.复核重生成按钮.configure(state='disabled')
        self.打开输出按钮.configure(state='disabled')
        self.进度条['value'] = 0

    def _启用按钮(self):
        self.预匹配按钮.configure(state='normal')
        self.运行按钮.configure(state='normal')
        self.复核重生成按钮.configure(state='normal')

    def _显示更新日志(self):
        """弹出更新日志窗口"""
        窗口 = tk.Toplevel(self)
        窗口.title('更新日志')
        窗口.geometry('500x400')
        文本框 = tk.Text(窗口, wrap='word', font=('微软雅黑', 10), padx=10, pady=10)
        文本框.pack(fill='both', expand=True)
        文本框.insert('1.0', 更新日志)
        文本框.configure(state='disabled')

    def _验证输入(self):
        """验证输入路径和收盘价"""
        if not self.输入路径.get() or not os.path.isdir(self.输入路径.get()):
            messagebox.showerror('错误', '请选择有效的输入文件夹')
            return False
        if not self.输出路径.get():
            messagebox.showerror('错误', '请选择输出文件夹')
            return False
        if self.收盘价.get() <= 0:
            messagebox.showerror('错误', '请输入有效的季末收盘价（必须大于0）')
            return False
        return True

    # ---- 预匹配流程 ----

    def _开始预匹配(self):
        if not self._验证输入():
            return
        os.makedirs(self.输出路径.get(), exist_ok=True)
        self._清空日志()
        self._禁用按钮()
        self._写日志('正在预匹配成本中心...')
        threading.Thread(target=self._执行预匹配, daemon=True).start()

    def _执行预匹配(self):
        try:
            from core import 预匹配成本中心
            结果 = 预匹配成本中心(self.输入路径.get(), self.年份.get(), self.季度.get())
            self._预匹配数据 = 结果
            self.after(0, self._显示预匹配结果, 结果)
        except Exception as e:
            self.after(0, self._显示错误, str(e))

    def _显示预匹配结果(self, 结果):
        匹配 = 结果['匹配结果']
        未匹配 = 结果['未匹配']
        内部数据 = 结果['内部数据']
        self._写日志(f'预匹配完成：{len(匹配)}条已匹配，{len(未匹配)}条未匹配')
        部门编码变动 = 内部数据.get('部门编码变动', [])
        if 部门编码变动:
            self._写日志(f'检测到 {len(部门编码变动)} 个部门的成本中心编码在季度内发生变化')
        self._写日志('打开复核窗口...')
        self._启用按钮()

        # 弹出复核窗口（传入部门编码变动数据）
        复核窗口(self, 匹配, 未匹配, self._复核确认回调,
                部门编码变动=部门编码变动,
                各月原始部门对照=内部数据.get('各月原始部门对照', {}),
                月份名列表=内部数据.get('季参', {}).get('月份名列表', []))

    def _复核确认回调(self, 修改记录, 部门对照修改记录=None):
        """用户在复核窗口点击确认后的回调"""
        if 修改记录:
            self._写日志(f'用户修改了 {len(修改记录)} 条匹配记录')
            for (姓名, 月份), (公司, 成本中心, 部门) in 修改记录.items():
                self._写日志(f'  {姓名} {月份} → {公司}/{成本中心}/{部门}')
        else:
            self._写日志('无修改，使用原始匹配结果')

        if 部门对照修改记录:
            self._写日志(f'用户修改了 {len(部门对照修改记录)} 条部门编码覆盖')
            for (部门名, 月份), _ in 部门对照修改记录.items():
                self._写日志(f'  {部门名} {月份} → 使用自定义编码')

        # 保存修改记录，供后续计算使用
        self._薪酬覆盖 = 修改记录 if 修改记录 else None
        self._部门对照覆盖 = 部门对照修改记录 if 部门对照修改记录 else None

        # 自动开始生成
        self._写日志('')
        self._写日志('开始生成EAS凭证...')
        self._禁用按钮()
        threading.Thread(target=self._执行计算, daemon=True).start()

    # ---- 直接运行流程 ----

    def _开始运行(self):
        if not self._验证输入():
            return
        os.makedirs(self.输出路径.get(), exist_ok=True)
        self._清空日志()
        self._禁用按钮()
        self._预匹配数据 = None
        threading.Thread(target=self._执行计算, daemon=True).start()

    def _执行计算(self):
        try:
            import time

            开始时间 = time.time()

            if self._预匹配数据:
                # 有预匹配数据时，复用已加载的数据（更快，且支持用户修改）
                from core import 运行季度计提_从预匹配
                结果 = 运行季度计提_从预匹配(
                    输出文件夹=self.输出路径.get(),
                    年份=self.年份.get(),
                    季度=self.季度.get(),
                    收盘价=self.收盘价.get(),
                    行权价=14.56,
                    授予价=8.68,
                    内部数据=self._预匹配数据['内部数据'],
                    薪酬覆盖=getattr(self, '_薪酬覆盖', None),
                    部门对照覆盖=getattr(self, '_部门对照覆盖', None),
                    进度回调=self._进度回调,
                )
            else:
                # 直接运行（跳过复核），从文件重新读取
                from core import 运行季度计提
                结果 = 运行季度计提(
                    输入文件夹=self.输入路径.get(),
                    输出文件夹=self.输出路径.get(),
                    年份=self.年份.get(),
                    季度=self.季度.get(),
                    收盘价=self.收盘价.get(),
                    行权价=14.56,
                    授予价=8.68,
                    进度回调=self._进度回调,
                )

            结果['耗时'] = time.time() - 开始时间
            self.after(0, self._显示结果, 结果)
        except Exception as e:
            import traceback
            traceback.print_exc()
            self.after(0, self._显示错误, str(e))

    def _显示结果(self, 结果):
        耗时 = 结果.get('耗时', 0)
        耗时文本 = f'{int(耗时//60)}分{耗时%60:.0f}秒' if 耗时 >= 60 else f'{耗时:.1f}秒'

        self._写日志('')
        self._写日志('=' * 50)
        self._写日志('运行完成！')
        self._写日志(f'  激励对象: {结果["人员数"]}人（研发{结果["研发人员数"]}人）')
        self._写日志(f'  正常计提EAS: {结果["正常EAS行数"]}行')
        self._写日志(f'  新离职冲销: {结果["新离职人数"]}人，{结果["冲销EAS行数"]}行')
        self._写日志(f'  母公司长投: {结果["母公司EAS行数"]}行')
        self._写日志(f'  递延所得税: {结果["递延所得税人数"]}人')
        self._写日志('')
        self._写日志('输出文件:')
        for 名称, 路径 in 结果['输出文件'].items():
            self._写日志(f'  {os.path.basename(路径)}')

        # 显示自检报告
        if '自检' in 结果:
            self._写日志('')
            全部通过 = True
            for 项 in 结果['自检']:
                if 项['通过']:
                    self._写日志(f'  ✓ {项["名称"]}: {项["详情"].split(chr(10))[0]}')
                else:
                    全部通过 = False
                    self._写日志(f'  ✗ {项["名称"]}:')
                    for 行 in 项['详情'].split('\n'):
                        self._写日志(f'      {行}')
            if not 全部通过:
                self._写日志('')
                self._写日志('  ⚠ 有异常项，请检查上方标记 ✗ 的内容')

        self._写日志('')
        self._写日志(f'耗时: {耗时文本}')
        self._写日志('=' * 50)

        self._启用按钮()
        self.打开输出按钮.configure(state='normal')
        messagebox.showinfo('完成', f'季度计提已完成！耗时{耗时文本}\n\n请检查输出文件夹中的文件。')

    def _显示错误(self, 错误信息):
        self._写日志(f'\n错误: {错误信息}')
        self._启用按钮()
        self.进度标签.config(text='运行出错')
        messagebox.showerror('运行出错', f'运行过程中出错:\n\n{错误信息}\n\n请检查输入文件是否正确。')

    def _打开输出文件夹(self):
        路径 = self.输出路径.get()
        if os.path.isdir(路径):
            os.startfile(路径)


if __name__ == '__main__':
    app = 主界面()
    app.mainloop()
