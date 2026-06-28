# -*- coding: utf-8 -*-
"""股份支付季度计提兼容入口和工作簿更新编排。"""

import calendar
import os
from collections import defaultdict
from datetime import date, timedelta

import openpyxl
from openpyxl.utils import get_column_letter

from core_pkg import *
from input_validator import 校验基础参数, 校验季度输入结构
from atomic_output import 在临时目录生成并发布


def _打印大明细验证结果(问题):
    """使用Windows常见终端编码可输出的字符记录验证结果。"""
    if 问题:
        print('  [警告] 验证发现问题:')
        for 内容 in 问题:
            print(f'    {内容}')
    else:
        print('  [通过] 验证通过：上账记录、分摊明细累计、月度sheet合计一致')


def 增量更新大明细表(源文件路径, 输出路径, 人员列表, 月费用表, 人员核算映射,
                   月份名列表, 三个月, 新离职人员, 冲销数据, 公司简称到编码,
                   上账记录行列表, 离职日期映射=None, 年份=None, 季度=None,
                   收盘价=None):
    """
    复制原始大明细表，增量追加本季度数据：
    1. 用 copy_worksheet 创建新月度sheet（完整保留格式/公式/合并单元格）
    2. 逐笔逐月追加上账记录（含逐笔冲销）
    3. 追加分摊明细累计行（离职人员标记"否"并填入离职日期）
    4. 在分公司累计、分对象累计、分性质累计追加新月份列
    """
    import shutil
    import calendar as _cal
    from datetime import datetime
    from copy import copy as _copy
    from openpyxl.utils import get_column_letter as _col_letter
    from openpyxl.worksheet.formula import ArrayFormula

    if 离职日期映射 is None:
        离职日期映射 = {}

    # 1. 复制源文件
    shutil.copy2(源文件路径, 输出路径)

    # 2. 打开副本（保留公式，不用data_only）
    wb = openpyxl.load_workbook(输出路径)

    # ---- 辅助函数：复制单元格格式 ----
    def 复制格式(源cell, 目标cell):
        """从源cell复制字体/填充/边框/对齐/数字格式到目标cell"""
        if 源cell.has_style:
            目标cell.font = _copy(源cell.font)
            目标cell.fill = _copy(源cell.fill)
            目标cell.border = _copy(源cell.border)
            目标cell.alignment = _copy(源cell.alignment)
            目标cell.number_format = 源cell.number_format
            目标cell.protection = _copy(源cell.protection)

    # ---- 先重命名Sheet（确保后续公式引用正确的sheet名） ----
    季末月份 = 月份名列表[-1]  # 如"202512"
    for s in list(wb.sheetnames):
        if s.startswith('递延所得税') and s != f'递延所得税{季末月份}':
            新名 = f'递延所得税{季末月份}'
            if 新名 not in wb.sheetnames:
                wb[s].title = 新名
                print(f'  Sheet重命名: {s} → {新名}')
    if '股权激励-离职人员' in wb.sheetnames and '离职人员' not in wb.sheetnames:
        wb['股权激励-离职人员'].title = '离职人员'
        print(f'  Sheet重命名: 股权激励-离职人员 → 离职人员')
    if '公司映射' in wb.sheetnames and '映射' not in wb.sheetnames:
        wb['公司映射'].title = '映射'
        print(f'  Sheet重命名: 公司映射 → 映射')

    # ---- 确定哪些月份需要追加 ----
    ws_上账 = wb['上账记录']
    已有月份 = set()
    for row in ws_上账.iter_rows(min_row=3, values_only=True):
        if row[0] and hasattr(row[0], 'strftime'):
            已有月份.add(row[0].strftime('%Y%m'))

    需要追加的月份 = [m for m in 月份名列表 if m not in 已有月份]
    print(f'  上账记录已有月份: {sorted(已有月份)}')
    print(f'  需要追加的月份: {需要追加的月份}')

    if not 需要追加的月份:
        print('  所有月份已存在，跳过追加')
        wb.close()
        return

    # ========================================================
    # 一、创建本季度月度sheet（用 copy_worksheet 完整复制格式）
    # ========================================================
    # 找到最近的月度sheet作为模板
    月度sheet名列表 = sorted([s for s in wb.sheetnames if len(s) == 6 and s.isdigit()])
    模板sheet名 = 月度sheet名列表[-1] if 月度sheet名列表 else None

    离职姓名集 = set(新离职人员) if 新离职人员 else set()

    # 冻结已有月度sheet的L列(col12 是否在职)：VLOOKUP公式→纯值
    # 防止更新离职人员表后历史月度数据被篡改
    人员状态映射 = {人['姓名']: 人['是否在职'] for 人 in 人员列表}
    冻结月度数 = 0
    for s名 in 月度sheet名列表:
        ws_旧月 = wb[s名]
        已冻结 = False
        for r in range(4, ws_旧月.max_row + 1):
            cell_l = ws_旧月.cell(row=r, column=12)
            val = cell_l.value
            if val is None:
                break
            if isinstance(val, str) and val.startswith('='):
                姓名_cell = ws_旧月.cell(row=r, column=2).value
                if 姓名_cell:
                    状态 = 人员状态映射.get(str(姓名_cell).strip(), '是')
                    try:
                        cell_l.value = 状态
                        已冻结 = True
                    except AttributeError:
                        pass
        if 已冻结:
            冻结月度数 += 1
    if 冻结月度数 > 0:
        print(f'  冻结了{冻结月度数}个旧月度sheet的是否在职公式')

    for 月份名 in 月份名列表:
        if 月份名 in wb.sheetnames:
            print(f'  月度sheet {月份名} 已存在，跳过创建')
            continue
        if not 模板sheet名:
            print(f'  警告：找不到可用的月度sheet模板，无法创建 {月份名}')
            continue

        print(f'  创建月度sheet: {月份名}（从 {模板sheet名} 复制）')
        ws_模板 = wb[模板sheet名]
        ws_新 = wb.copy_worksheet(ws_模板)
        ws_新.title = 月份名

        # 修复 copy_worksheet 的已知问题：
        # openpyxl 复制sheet时，公式里未指定sheet名的单元格引用会被加上源sheet名前缀，
        # 例如 COLUMN(J5) → COLUMN('202512'!J5)。
        # 用正则把这类多余的前缀去掉，还原为正确的本地引用。
        import re as _re_col
        _源sheet转义 = _re_col.escape(模板sheet名)
        _col_fix_pattern = _re_col.compile(
            r"COLUMN\('" + _源sheet转义 + r"'!([A-Za-z]+\d*)\)", _re_col.IGNORECASE)
        for _row in ws_新.iter_rows():
            for _cell in _row:
                if isinstance(_cell.value, str) and _cell.value.startswith('='):
                    _fixed = _col_fix_pattern.sub(r'COLUMN(\1)', _cell.value)
                    if _fixed != _cell.value:
                        try:
                            _cell.value = _fixed
                        except AttributeError:
                            pass  # 跳过合并单元格

        # 更新S3（col 19）的日期为新月份的月末日期
        年 = int(月份名[:4])
        月 = int(月份名[4:])
        日 = _cal.monthrange(年, 月)[1]
        try:
            ws_新.cell(row=3, column=19, value=datetime(年, 月, 日))
        except AttributeError:
            pass  # 跳过合并单元格

        # 取消所有隐藏行（模板可能有筛选/隐藏行）
        for row_idx in range(1, ws_新.max_row + 1):
            rd = ws_新.row_dimensions.get(row_idx)
            if rd and rd.hidden:
                rd.hidden = False
        # 清除自动筛选（如果有）
        ws_新.auto_filter.ref = None

        # 离职人员的L列（col 12，是否在职）改为"否"
        if 离职姓名集:
            for r in range(4, ws_新.max_row + 1):
                姓名val = ws_新.cell(row=r, column=2).value
                if 姓名val is None:
                    break
                if str(姓名val).strip() in 离职姓名集:
                    try:
                        ws_新.cell(row=r, column=12, value='否')
                    except AttributeError:
                        pass  # 跳过合并单元格

        # 修复S/T列(本期期权/本期限制性)的SUMIFS公式：
        # 模板sheet来自上季度，离职人员的S/T列是SUMIFS（取历史上账记录负数用于冲销）
        # 新季度里这些SUMIFS均需换成正常公式：
        #   - 旧离职人员：正常公式结果因N列IF条件自动为0
        #   - 新离职人员：冲销由分摊明细累计的单独冲销行处理，月度sheet不需要SUMIFS
        # 策略：找一个正常在职行作为参考，复制其S/T公式并调整行号
        import re as _re_sumifs

        def _调整公式行号(公式, 旧行, 新行):
            """将公式中所有相对行引用的旧行号替换为新行号（不改固定引用如$AK$2）"""
            def _repl(m):
                if m.group(2) == '$':  # 绝对行引用，不替换
                    return m.group(0)
                return m.group(1) + str(新行)
            return _re_sumifs.sub(r'(\$?[A-Za-z]+)(\$?)' + str(旧行) + r'(?!\d)', _repl, 公式)

        # 找参考行：S/T列不含SUMIFS的正常在职行
        参考行 = None
        参考S公式 = None
        参考T公式 = None
        for r in range(4, ws_新.max_row + 1):
            if ws_新.cell(row=r, column=2).value is None:
                break
            s_val = ws_新.cell(row=r, column=19).value
            t_val = ws_新.cell(row=r, column=20).value
            if (isinstance(s_val, str) and s_val.startswith('=') and 'SUMIF' not in s_val.upper() and
                    isinstance(t_val, str) and t_val.startswith('=') and 'SUMIF' not in t_val.upper()):
                参考行 = r
                参考S公式 = s_val
                参考T公式 = t_val
                break

        if 参考行:
            for r in range(4, ws_新.max_row + 1):
                if ws_新.cell(row=r, column=2).value is None:
                    break
                s_val = ws_新.cell(row=r, column=19).value
                if isinstance(s_val, str) and 'SUMIF' in s_val.upper():
                    try:
                        ws_新.cell(row=r, column=19, value=_调整公式行号(参考S公式, 参考行, r))
                        ws_新.cell(row=r, column=20, value=_调整公式行号(参考T公式, 参考行, r))
                    except AttributeError:
                        pass  # 跳过合并单元格
        else:
            print(f'  警告: {月份名} sheet找不到参考行，S/T列SUMIFS公式未修复')

        # 所有普通行统一使用最新归属期计提公式，不再继承模板中的旧按天公式
        更新月度sheet标准公式(ws_新)

        # 新离职人员在最后月：写入SUMIFS公式（从上账记录拉冲销负数）
        # 上账记录里的冲销条目全部用季末日期，所以只需要在最后月的sheet里写SUMIFS
        if 月份名 == 月份名列表[-1] and 离职姓名集:
            冲销sumifs_数 = 0
            for r in range(4, ws_新.max_row + 1):
                姓名val = ws_新.cell(row=r, column=2).value
                if 姓名val is None:
                    break
                if str(姓名val).strip() in 离职姓名集:
                    try:
                        ws_新.cell(row=r, column=19,
                            value=f'=SUMIFS(上账记录!I:I,上账记录!G:G,B{r},上账记录!A:A,$S$3)')
                        ws_新.cell(row=r, column=20,
                            value=f'=SUMIFS(上账记录!J:J,上账记录!G:G,B{r},上账记录!A:A,$S$3)')
                        冲销sumifs_数 += 1
                    except AttributeError:
                        pass
            if 冲销sumifs_数 > 0:
                print(f'  {月份名} sheet：写入{冲销sumifs_数}个新离职人员的冲销SUMIFS')

        # 更新模板名，使后续月份从最新的sheet复制
        模板sheet名 = 月份名

    # ========================================================
    # 二、追加上账记录（正常计提 + 逐笔逐月冲销）
    # ========================================================
    # 上账记录列: A期间/B辅助列/C公司/D成本中心/E部门/F工号/G姓名/H离职日期/I期权/J限制性/K费用性质/L-W核算1-4
    追加行数 = 0

    # 从已有行获取格式模板（取最后一条数据行）
    格式模板行_上账 = ws_上账.max_row
    日期格式 = 'mm-dd-yy'
    金额格式 = '_ * #,##0.00_ ;_ * \\-#,##0.00_ ;_ * "-"??_ ;_ @_ '

    def _写上账行(ws, 期间, 公司简称, 成本中心, 部门, 工号, 姓名, 离职日期, 期权, 限制性, 费用性质, 核算展开):
        """写入一行上账记录并应用格式"""
        ws.append([None] * 23)  # 先占位
        r = ws.max_row
        # 逐格写入并设格式
        ws.cell(row=r, column=1, value=期间).number_format = 日期格式
        # B列辅助列用公式
        ws.cell(row=r, column=2, value=f'=A{r}&G{r}')
        ws.cell(row=r, column=3, value=公司简称)
        ws.cell(row=r, column=4, value=成本中心)
        ws.cell(row=r, column=5, value=部门)
        ws.cell(row=r, column=6, value=工号)
        ws.cell(row=r, column=7, value=姓名)
        if 离职日期:
            ws.cell(row=r, column=8, value=离职日期).number_format = 日期格式
        ws.cell(row=r, column=9, value=期权).number_format = 金额格式
        ws.cell(row=r, column=10, value=限制性).number_format = 金额格式
        ws.cell(row=r, column=11, value=费用性质)
        for i, v in enumerate(核算展开):
            ws.cell(row=r, column=12 + i, value=v if v is not None else 0)
        # 复制字体和对齐（从模板行）
        for c in range(1, 24):
            src = ws.cell(row=格式模板行_上账, column=c)
            dst = ws.cell(row=r, column=c)
            try:
                if src.has_style:
                    dst.font = _copy(src.font)
                    dst.alignment = _copy(src.alignment)
                    dst.border = _copy(src.border)
            except AttributeError:
                pass

    # 2a. 追加正常计提行（跳过离职人员，离职人员只有冲销记录）
    for 人 in 人员列表:
        if 人['是否在职'] == '否' or 人['姓名'] in 离职姓名集:
            continue
        for 月份名 in 需要追加的月份:
            费用 = 月费用表.get((人['姓名'], 月份名))
            if 费用:
                期权, 限制性 = 费用[0], 费用[1]
            else:
                期权, 限制性 = 0, 0

            核算 = 人员核算映射.get((人['姓名'], 月份名), {})
            公司简称 = 核算.get('公司简称', '')
            成本中心 = 核算.get('成本中心', '')
            部门名称 = 核算.get('部门名称', '')
            费用性质 = 核算.get('费用性质', '')
            核算项目 = 核算.get('核算项目', [])

            # 月末日期
            年 = int(月份名[:4])
            月 = int(月份名[4:])
            日 = _cal.monthrange(年, 月)[1]
            期间 = datetime(年, 月, 日)

            核算展开 = 展开核算项目(核算项目, 填充值=0)

            _写上账行(ws_上账, 期间, 公司简称, 成本中心, 部门名称,
                     人['工号'], 人['姓名'], None,
                     round(期权, 2), round(限制性, 2), 费用性质, 核算展开)
            追加行数 += 1

    # 2b. 追加冲销记录：逐笔逐月取负（从历史上账记录中找离职人员的每条正数记录）
    季末月 = 需要追加的月份[-1]
    年 = int(季末月[:4])
    月 = int(季末月[4:])
    日 = _cal.monthrange(年, 月)[1]
    季末期间 = datetime(年, 月, 日)

    if 离职姓名集:
        冲销行数 = 0
        # 遍历历史上账记录，找每个离职人员的正数记录逐条取负
        for r in 上账记录行列表[2:]:  # 从第3行开始是数据
            姓名 = str(r[6]).strip() if r[6] else ''
            if 姓名 not in 离职姓名集:
                continue

            期权 = r[8] if r[8] else 0
            限制性 = r[9] if r[9] else 0
            if 期权 <= 0 and 限制性 <= 0:
                continue  # 只冲销历史正数记录

            # 保留原始的公司、成本中心、部门、工号、费用性质、核算项目
            公司简称 = str(r[2]).strip() if r[2] else ''
            成本中心 = str(r[3]).strip() if r[3] else ''
            部门 = str(r[4]).strip() if r[4] else ''
            工号 = str(r[5]).strip() if r[5] else ''
            费用性质 = str(r[10]).strip() if r[10] else ''

            # 离职日期
            离职日期 = 离职日期映射.get(姓名)

            # 核算项目（上账记录的L-W列，索引11-22）
            核算展开 = []
            for k in range(4):
                idx = 11 + k * 3
                for offset in range(3):
                    if idx + offset < len(r) and r[idx + offset] is not None:
                        核算展开.append(r[idx + offset])
                    else:
                        核算展开.append(None)
            while len(核算展开) < 12:
                核算展开.append(None)

            # 核算展开中None替换为0
            核算展开 = [(v if v is not None else 0) for v in 核算展开[:12]]
            while len(核算展开) < 12:
                核算展开.append(0)

            _写上账行(ws_上账, 季末期间, 公司简称, 成本中心, 部门,
                     工号, 姓名, 离职日期,
                     round(-期权, 2), round(-限制性, 2), 费用性质, 核算展开)
            追加行数 += 1
            冲销行数 += 1

        print(f'  冲销记录追加了 {冲销行数} 行（逐笔逐月）')

        # 补填已有正数记录的离职日期，确保筛"离职日期"列时正负合计为零
        补填数 = 补填历史离职日期(
            ws_上账, 格式模板行_上账, 离职姓名集, 离职日期映射)
        if 补填数 > 0:
            print(f'  已补填{补填数}条历史正数记录的离职日期')

    print(f'  上账记录共追加 {追加行数} 行')

    # ========================================================
    # 三、追加分摊明细累计
    # ========================================================
    # 计算每个离职人员的历史期权/限制性总额（冲销月用负数覆盖公式）
    离职人员历史汇总 = {}  # {姓名: {'期权': total, '限制性': total}}
    if 离职姓名集:
        for r in 上账记录行列表[2:]:
            姓名 = str(r[6]).strip() if r[6] else ''
            if 姓名 not in 离职姓名集:
                continue
            期权 = r[8] if r[8] else 0
            限制性 = r[9] if r[9] else 0
            if 期权 <= 0 and 限制性 <= 0:
                continue
            if 姓名 not in 离职人员历史汇总:
                离职人员历史汇总[姓名] = {'期权': 0.0, '限制性': 0.0}
            离职人员历史汇总[姓名]['期权'] += 期权
            离职人员历史汇总[姓名]['限制性'] += 限制性
    冲销月 = 需要追加的月份[-1] if 需要追加的月份 else None

    # 检测映射sheet名称（Q3用"公司映射"，Q4用"映射"）
    映射sheet名 = '映射' if '映射' in wb.sheetnames else '公司映射'

    ws_明细 = wb['分摊明细累计']
    当前行数 = ws_明细.max_row

    # 冻结旧行的I列（是否在职）：将VLOOKUP公式转为纯值，防止更新离职人员表后历史数据被改
    冻结数 = 0
    # 建立姓名→是否在职映射（上季度末状态，不含本季度新离职）
    人员状态映射 = {人['姓名']: 人['是否在职'] for 人 in 人员列表}
    for r in range(4, 当前行数 + 1):
        cell_i = ws_明细.cell(row=r, column=9)
        val = cell_i.value
        if val and isinstance(val, str) and val.startswith('='):
            姓名_cell = ws_明细.cell(row=r, column=2).value
            if 姓名_cell:
                状态 = 人员状态映射.get(str(姓名_cell).strip(), '是')
                try:
                    cell_i.value = 状态
                    冻结数 += 1
                except AttributeError:
                    pass
    if 冻结数 > 0:
        print(f'  分摊明细累计：冻结了{冻结数}行的是否在职公式为纯值')

    # 检查已有月份
    明细已有月份 = set()
    for row in ws_明细.iter_rows(min_row=3, values_only=True):
        if row[19] and hasattr(row[19], 'strftime'):
            明细已有月份.add(row[19].strftime('%Y%m'))

    明细需追加 = [m for m in 月份名列表 if m not in 明细已有月份]
    print(f'  分摊明细累计需追加月份: {明细需追加}')

    if 明细需追加:
        # 从已有数据行复制格式（取第3行作为格式模板）
        格式模板行 = 3
        追加明细行数 = 0

        for 月份名 in 明细需追加:
            年 = int(月份名[:4])
            月 = int(月份名[4:])
            日 = _cal.monthrange(年, 月)[1]
            归属期 = datetime(年, 月, 日)

            for 人 in 人员列表:
                当前行数 += 1
                r = 当前行数
                姓名 = 人['姓名']
                是新离职 = 姓名 in 离职姓名集       # 仅本季度新离职（需要冲销）
                是否离职 = (人['是否在职'] == '否') or 是新离职  # 历史+新离职都标"否"

                # 复制格式（从模板行）
                for c in range(1, 36):
                    复制格式(ws_明细.cell(row=格式模板行, column=c), ws_明细.cell(row=r, column=c))

                # A-M列：人员参数（纯值）
                ws_明细.cell(row=r, column=1, value=人['序号'])
                ws_明细.cell(row=r, column=2, value=姓名)
                ws_明细.cell(row=r, column=3, value=人['工号'])
                ws_明细.cell(row=r, column=4, value=人['授予日归属公司'])
                ws_明细.cell(row=r, column=5, value=人['期权数量'])
                ws_明细.cell(row=r, column=6, value=人['限制性数量'])
                ws_明细.cell(row=r, column=7, value=人['期权公允价值'])
                ws_明细.cell(row=r, column=8, value=人['限制性公允价值'])

                # I列(9)：是否在职（纯值）
                ws_明细.cell(row=r, column=9, value='否' if 是否离职 else '是')


                ws_明细.cell(row=r, column=10, value=人['离职率'])
                ws_明细.cell(row=r, column=11, value=人['系数2024'])
                ws_明细.cell(row=r, column=12, value=人['系数2025'])
                ws_明细.cell(row=r, column=13, value=人['系数2026'])

                # N列(14)：期权总费用（公式）
                ws_明细.cell(row=r, column=14, value=
                    f'=IF(I{r}="否",0,ROUND(E{r}*K{r}*(1-J{r})*G{r}*33%,2)+ROUND(E{r}*L{r}*(1-J{r})*G{r}*33%,2)+ROUND(E{r}*M{r}*(1-J{r})*G{r}*34%,2))')
                # O列(15)：限制性总费用（公式）
                ws_明细.cell(row=r, column=15, value=
                    f'=IF(I{r}="否",0,ROUND(F{r}*K{r}*(1-J{r})*H{r}*33%,2)+ROUND(F{r}*L{r}*(1-J{r})*H{r}*33%,2)+ROUND(F{r}*M{r}*(1-J{r})*H{r}*34%,2))')
                # P列(16)：合计
                ws_明细.cell(row=r, column=16, value=f'=Q{r}+R{r}')
                # Q列(17)：本期期权 / R列(18)：本期限制性
                if 是新离职 and 月份名 == 冲销月:
                    # 用SUMIF从上账记录取该人在冲销月的合计（负数）
                    ws_明细.cell(row=r, column=17, value=
                        f'=SUMIFS(上账记录!I:I,上账记录!G:G,B{r},上账记录!A:A,T{r})')
                    ws_明细.cell(row=r, column=18, value=
                        f'=SUMIFS(上账记录!J:J,上账记录!G:G,B{r},上账记录!A:A,T{r})')
                else:
                    ws_明细.cell(row=r, column=17, value=构建分摊明细月费用公式('N', r))
                    ws_明细.cell(row=r, column=18, value=构建分摊明细月费用公式('O', r))
                # S列(19)：离职日期
                if 是新离职 and 姓名 in 离职日期映射:
                    ws_明细.cell(row=r, column=19, value=离职日期映射[姓名])
                else:
                    ws_明细.cell(row=r, column=19, value=None)
                # T列(20)：归属期
                ws_明细.cell(row=r, column=20, value=归属期)
                # U列(21)：等待期归属公司（公式）
                ws_明细.cell(row=r, column=21, value=
                    f'=VLOOKUP(VLOOKUP(AI{r},上账记录!B:W,2,0),{映射sheet名}!A:D,4,0)')
                # V列(22)：费用性质（公式）
                ws_明细.cell(row=r, column=22, value=
                    f'=VLOOKUP($AI{r},上账记录!$B:$W,COLUMN(J{r}),0)')
                # W-AH列(23-34)：核算项目1-4（公式）
                for k in range(12):
                    col_idx = 23 + k
                    ref_col_letter = _col_letter(11 + k)
                    ws_明细.cell(row=r, column=col_idx, value=
                        f'=VLOOKUP($AI{r},上账记录!$B:$W,COLUMN({ref_col_letter}{r}),0)')
                # AI列(35)：辅助列（公式）
                ws_明细.cell(row=r, column=35, value=f'=T{r}&B{r}')

                追加明细行数 += 1

        print(f'  分摊明细累计追加了 {追加明细行数} 行')

    # ========================================================
    # 四、分公司累计：追加新月份列
    # ========================================================
    _追加累计sheet月份列(wb, '分公司累计', 需要追加的月份,
                         数据起始行=4, 数据结束行=32,
                         sheet类型='分公司')

    # ========================================================
    # 五、分对象累计：追加新月份列
    # ========================================================
    _追加累计sheet月份列(wb, '分对象累计', 需要追加的月份,
                         数据起始行=4, 数据结束行=561,
                         sheet类型='分对象')

    # ========================================================
    # 六、分性质累计：追加新月份列
    # ========================================================
    _追加累计sheet月份列(wb, '分性质累计', 需要追加的月份,
                         数据起始行=4, 数据结束行=7,
                         sheet类型='分性质')

    # ========================================================
    # 七、追加年度汇总和账表核对列
    # ========================================================
    if 年份 and 季度:
        _追加分公司汇总核对列(wb, 年份, 季度, 月份名列表)
        _追加分性质汇总核对列(wb, 年份, 季度, 月份名列表)
        _追加分对象汇总核对列(wb, 年份, 季度, 月份名列表)

    # ========================================================
    # 八、更新递延所得税sheet
    # ========================================================
    递延sheet名 = f'递延所得税{季末月份}'
    if 递延sheet名 in wb.sheetnames:
        ws_递延 = wb[递延sheet名]
        print(f'  更新递延所得税sheet: {递延sheet名}')

        # 8a. 更新收盘价（col17，从第4行开始只更新第一个人的，其余用公式引用）
        if 收盘价 is not None:
            try:
                ws_递延.cell(row=4, column=17, value=收盘价)
                print(f'    收盘价 → {收盘价}')
            except AttributeError:
                pass

        # 8b. 更新累计计提月数（col19）：旧值 + 追加的月数
        新增月数 = len(需要追加的月份)
        if 新增月数 > 0:
            for r in range(4, ws_递延.max_row + 1):
                姓名 = ws_递延.cell(row=r, column=2).value
                if 姓名 is None:
                    break
                旧月数 = ws_递延.cell(row=r, column=19).value
                if isinstance(旧月数, (int, float)):
                    try:
                        ws_递延.cell(row=r, column=19, value=int(旧月数) + 新增月数)
                    except AttributeError:
                        pass
            print(f'    累计计提月数 +{新增月数}')

        # 8c. 更新累计期权/限制性SUMIF公式（col38-39）的sheet名引用
        for r in range(4, ws_递延.max_row + 1):
            姓名 = ws_递延.cell(row=r, column=2).value
            if 姓名 is None:
                break
            # col38: 累计期权
            try:
                ws_递延.cell(row=r, column=38, value=
                    f"=ROUND(SUMIF(分摊明细累计!B:B,'{递延sheet名}'!B{r},分摊明细累计!Q:Q),2)")
            except AttributeError:
                pass
            # col39: 累计限制性
            try:
                ws_递延.cell(row=r, column=39, value=
                    f"=ROUND(SUMIF(分摊明细累计!B:B,'{递延sheet名}'!B{r},分摊明细累计!R:R),2)")
            except AttributeError:
                pass
        print(f'    累计期权/限制性 SUMIF公式已更新')

        # 8d. 更新归属期（col41）和上账公司（col42）
        # 在分摊明细累计中，最后一个月的数据从 max_row - len(人员列表) + 1 开始
        ws_明细_ref = wb['分摊明细累计']
        明细总行数 = ws_明细_ref.max_row
        人数 = len(人员列表)
        最后月首行 = 明细总行数 - 人数 + 1  # 最后一个月第一个人的行号

        for r in range(4, ws_递延.max_row + 1):
            姓名 = ws_递延.cell(row=r, column=2).value
            if 姓名 is None:
                break
            人员索引 = r - 4  # 0-indexed
            目标行 = 最后月首行 + 人员索引
            try:
                ws_递延.cell(row=r, column=41, value=f'=分摊明细累计!T{目标行}')
            except AttributeError:
                pass
            try:
                ws_递延.cell(row=r, column=42, value=f'=分摊明细累计!U{目标行}')
            except AttributeError:
                pass
        print(f'    归属期/上账公司引用已更新（分摊明细累计行{最后月首行}-{最后月首行+人数-1}）')
    else:
        print(f'  警告：找不到递延所得税sheet（{递延sheet名}），跳过更新')

    # ========================================================
    # 九、更新离职人员sheet（填入本季度新离职人员的离职日期）
    # ========================================================
    离职sheet名 = '离职人员'
    if 离职sheet名 in wb.sheetnames and 离职日期映射:
        ws_离职 = wb[离职sheet名]
        更新数 = 0
        for r in range(2, ws_离职.max_row + 1):
            姓名 = ws_离职.cell(row=r, column=2).value
            if 姓名 and str(姓名).strip() in 离职日期映射:
                现有日期 = ws_离职.cell(row=r, column=5).value
                if not 现有日期:  # 只填空的，不覆盖已有的
                    try:
                        ws_离职.cell(row=r, column=5, value=离职日期映射[str(姓名).strip()])
                        更新数 += 1
                    except AttributeError:
                        pass
        if 更新数 > 0:
            print(f'  离职人员sheet：更新了{更新数}人的离职日期')

    # ========================================================
    # 十、清除所有sheet的自动筛选和隐藏行
    # ========================================================
    清除数 = 0
    for ws_name in wb.sheetnames:
        ws_clean = wb[ws_name]
        已清除 = False
        # 清除自动筛选
        if ws_clean.auto_filter and ws_clean.auto_filter.ref:
            ws_clean.auto_filter.ref = None
            已清除 = True
        # 取消隐藏行
        for row_idx in list(ws_clean.row_dimensions.keys()):
            rd = ws_clean.row_dimensions[row_idx]
            if rd.hidden:
                rd.hidden = False
                已清除 = True
        if 已清除:
            清除数 += 1
    if 清除数 > 0:
        print(f'  已清除{清除数}个sheet的筛选/隐藏行')

    wb.save(输出路径)
    wb.close()
    print(f'  大明细表已保存到: {输出路径}')

    # ========================================================
    # 十一、保存后验证：重新打开文件检查各表一致性
    # ========================================================
    验证问题 = _验证大明细表一致性(输出路径, 月份名列表, 人员列表, 月费用表, 离职姓名集)
    _打印大明细验证结果(验证问题)


def _验证大明细表一致性(文件路径, 月份名列表, 人员列表, 月费用表, 离职姓名集):
    """保存后重新打开文件，验证各表合计一致性"""
    import calendar as _cal
    问题 = []

    wb = openpyxl.load_workbook(文件路径)
    ws_上账 = wb['上账记录']
    ws_明细 = wb['分摊明细累计']

    # ---- 1. 上账记录各月合计（纯值，所有月份） ----
    from collections import defaultdict
    上账月合计 = defaultdict(lambda: [0.0, 0.0, 0])
    for r in range(3, ws_上账.max_row + 1):
        v = ws_上账.cell(row=r, column=1).value
        if not v or not hasattr(v, 'strftime'):
            continue
        m = v.strftime('%Y%m')
        v9 = ws_上账.cell(row=r, column=9).value
        v10 = ws_上账.cell(row=r, column=10).value
        上账月合计[m][0] += v9 if isinstance(v9, (int, float)) else 0
        上账月合计[m][1] += v10 if isinstance(v10, (int, float)) else 0
        上账月合计[m][2] += 1

    上账期权总计 = sum(v[0] for v in 上账月合计.values())
    上账限制性总计 = sum(v[1] for v in 上账月合计.values())

    # ---- 2. 分摊明细累计新月合计（模拟公式） ----
    for m in 月份名列表:
        明细期权 = 0.0
        明细限制性 = 0.0
        明细行数 = 0
        for r in range(4, ws_明细.max_row + 1):
            归属期 = ws_明细.cell(row=r, column=20).value
            if not 归属期 or not hasattr(归属期, 'strftime'):
                continue
            if 归属期.strftime('%Y%m') != m:
                continue
            明细行数 += 1
            是否在职 = ws_明细.cell(row=r, column=9).value
            q = ws_明细.cell(row=r, column=17).value
            r18 = ws_明细.cell(row=r, column=18).value

            if isinstance(q, (int, float)):
                明细期权 += q
                明细限制性 += (r18 if isinstance(r18, (int, float)) else 0)
            elif str(是否在职) == '否':
                pass
            elif isinstance(q, str) and 'SUMIF' in q:
                pass  # SUMIFS公式（冲销行），Python无法求值，跳过
            else:
                E = ws_明细.cell(row=r, column=5).value or 0
                F = ws_明细.cell(row=r, column=6).value or 0
                G = ws_明细.cell(row=r, column=7).value or 0
                H = ws_明细.cell(row=r, column=8).value or 0
                J = ws_明细.cell(row=r, column=10).value or 0
                K = ws_明细.cell(row=r, column=11).value or 0
                Lv = ws_明细.cell(row=r, column=12).value or 0
                Mv = ws_明细.cell(row=r, column=13).value or 0
                if not all(isinstance(x, (int, float)) for x in [E,F,G,H,J,K,Lv,Mv]):
                    continue
                N = 计算总费用(E, G, J, K, Lv, Mv, '是')
                O = 计算总费用(F, H, J, K, Lv, Mv, '是')
                明细期权 += 计算指定月份费用(N, 归属期.year, 归属期.month)
                明细限制性 += 计算指定月份费用(O, 归属期.year, 归属期.month)

        上账 = 上账月合计.get(m, [0,0,0])

        if m != 月份名列表[-1]:
            # 非冲销月：精确匹配
            期权差 = round(上账[0] - 明细期权, 2)
            限制性差 = round(上账[1] - 明细限制性, 2)
            if abs(期权差) > 0.01 or abs(限制性差) > 0.01:
                问题.append(f'{m} 上账vs明细不一致: 期权差{期权差}, 限制性差{限制性差}')

        if 明细行数 != len(人员列表):
            问题.append(f'{m} 分摊明细行数{明细行数} ≠ 人员数{len(人员列表)}')

    # ---- 3. 月度sheet离职人数一致性 ----
    for m in 月份名列表:
        if m not in wb.sheetnames:
            问题.append(f'月度sheet {m} 不存在')
            continue
        ws_月 = wb[m]
        月度否数 = 0
        for r in range(4, ws_月.max_row + 1):
            if ws_月.cell(row=r, column=2).value is None:
                break
            if str(ws_月.cell(row=r, column=12).value) == '否':
                月度否数 += 1

        明细否数 = 0
        for r in range(4, ws_明细.max_row + 1):
            归属期 = ws_明细.cell(row=r, column=20).value
            if 归属期 and hasattr(归属期, 'strftime') and 归属期.strftime('%Y%m') == m:
                if str(ws_明细.cell(row=r, column=9).value) == '否':
                    明细否数 += 1

        if 月度否数 != 明细否数:
            问题.append(f'{m} 月度sheet离职{月度否数}人 ≠ 分摊明细{明细否数}人')

    # ---- 4. 分公司累计/分性质累计/分对象累计 新月份列数检查 ----
    for sheet名 in ['分公司累计', '分性质累计', '分对象累计']:
        if sheet名 not in wb.sheetnames:
            问题.append(f'{sheet名} sheet不存在')
            continue
        ws = wb[sheet名]
        已有月份 = set()
        for c in range(1, ws.max_column + 1):
            v = ws.cell(row=3, column=c).value
            if v:
                s = str(int(v)) if isinstance(v, (int, float)) else str(v)
                if len(s) == 6 and s.isdigit():
                    已有月份.add(s)
        for m in 月份名列表:
            if m not in 已有月份:
                问题.append(f'{sheet名} 缺少{m}月份列')

    # ---- 5. 输出上账记录期望合计（供Excel核对） ----
    print(f'  验证-上账记录合计: 期权{上账期权总计:.2f} + 限制性{上账限制性总计:.2f} = {上账期权总计+上账限制性总计:.2f}')

    wb.close()
    return 问题


def _追加累计sheet月份列(wb, sheet名, 需要追加的月份, 数据起始行, 数据结束行, sheet类型):
    """
    在分公司累计/分对象累计/分性质累计sheet中追加新月份列。
    每个月份两列（期权/限制性），从最后一个有月份名的列之后追加。
    复制相邻列的格式和公式模式。
    """
    from copy import copy as _copy
    from openpyxl.utils import get_column_letter as _col_letter
    from openpyxl.worksheet.formula import ArrayFormula

    ws = wb[sheet名]

    # 找到行3最后一个有月份名（6位数字如"202512"）的列位置
    最后月份列 = None
    for c in range(ws.max_column, 0, -1):
        v = ws.cell(row=3, column=c).value
        if v and isinstance(v, str) and len(v) == 6 and v.isdigit():
            最后月份列 = c
            break
        elif v and isinstance(v, (int, float)):
            s = str(int(v))
            if len(s) == 6:
                最后月份列 = c
                break

    if 最后月份列 is None:
        print(f'  警告：{sheet名} 找不到月份列，跳过')
        return

    # 确定已有月份，避免重复追加
    已有月份 = set()
    for c in range(1, ws.max_column + 1):
        v = ws.cell(row=3, column=c).value
        if v:
            s = str(int(v)) if isinstance(v, (int, float)) else str(v)
            if len(s) == 6 and s.isdigit():
                已有月份.add(s)

    实际需追加 = [m for m in 需要追加的月份 if m not in 已有月份]
    if not 实际需追加:
        print(f'  {sheet名}：所有月份列已存在')
        return

    # 参考列：最后两列（期权/限制性）
    参考期权列 = 最后月份列 - 1  # 期权列
    参考限制性列 = 最后月份列      # 限制性列

    新列起始 = 最后月份列 + 1

    # 解除目标列区域的合并单元格（上一季度残留的汇总/核对列可能有合并表头）
    合并区域副本 = list(ws.merged_cells.ranges)
    for mg in 合并区域副本:
        if mg.min_col > 最后月份列:
            ws.unmerge_cells(str(mg))

    for 月idx, 月份名 in enumerate(实际需追加):
        期权列 = 新列起始 + 月idx * 2
        限制性列 = 期权列 + 1

        期权列字母 = _col_letter(期权列)
        限制性列字母 = _col_letter(限制性列)
        参考期权列字母 = _col_letter(参考期权列)
        参考限制性列字母 = _col_letter(参考限制性列)

        # 复制列宽
        参考期权dim = ws.column_dimensions.get(_col_letter(参考期权列))
        参考限制性dim = ws.column_dimensions.get(_col_letter(参考限制性列))
        if 参考期权dim and 参考期权dim.width:
            ws.column_dimensions[期权列字母].width = 参考期权dim.width
        if 参考限制性dim and 参考限制性dim.width:
            ws.column_dimensions[限制性列字母].width = 参考限制性dim.width

        # 行1：SUM公式
        if sheet类型 == '分公司':
            ws.cell(row=1, column=期权列, value=f'=SUM({期权列字母}{数据起始行}:{期权列字母}{数据结束行})')
            ws.cell(row=1, column=限制性列, value=f'=SUM({限制性列字母}{数据起始行}:{限制性列字母}{数据结束行})')
        elif sheet类型 == '分对象':
            ws.cell(row=1, column=期权列, value=f'=SUM({期权列字母}${数据起始行}:{期权列字母}${数据结束行})')
            ws.cell(row=1, column=限制性列, value=f'=SUM({限制性列字母}${数据起始行}:{限制性列字母}${数据结束行})')
        elif sheet类型 == '分性质':
            ws.cell(row=1, column=期权列, value=f'=SUM({期权列字母}{数据起始行}:{期权列字母}{数据结束行})')
            ws.cell(row=1, column=限制性列, value=f'=SUM({限制性列字母}{数据起始行}:{限制性列字母}{数据结束行})')

        # 复制行1格式
        for src_c, dst_c in [(参考期权列, 期权列), (参考限制性列, 限制性列)]:
            src = ws.cell(row=1, column=src_c)
            dst = ws.cell(row=1, column=dst_c)
            if src.has_style:
                dst.font = _copy(src.font)
                dst.fill = _copy(src.fill)
                dst.border = _copy(src.border)
                dst.alignment = _copy(src.alignment)
                dst.number_format = src.number_format

        # 行2：期权 / 限制性股票
        ws.cell(row=2, column=期权列, value='期权')
        ws.cell(row=2, column=限制性列, value='限制性股票')
        for src_c, dst_c in [(参考期权列, 期权列), (参考限制性列, 限制性列)]:
            src = ws.cell(row=2, column=src_c)
            dst = ws.cell(row=2, column=dst_c)
            if src.has_style:
                dst.font = _copy(src.font)
                dst.fill = _copy(src.fill)
                dst.border = _copy(src.border)
                dst.alignment = _copy(src.alignment)
                dst.number_format = src.number_format

        # 行3：月份名
        ws.cell(row=3, column=期权列, value=月份名)
        ws.cell(row=3, column=限制性列, value=月份名)
        for src_c, dst_c in [(参考期权列, 期权列), (参考限制性列, 限制性列)]:
            src = ws.cell(row=3, column=src_c)
            dst = ws.cell(row=3, column=dst_c)
            if src.has_style:
                dst.font = _copy(src.font)
                dst.fill = _copy(src.fill)
                dst.border = _copy(src.border)
                dst.alignment = _copy(src.alignment)
                dst.number_format = src.number_format

        # 数据行：按sheet类型生成公式
        for r in range(数据起始行, 数据结束行 + 1):
            # 复制格式
            for src_c, dst_c in [(参考期权列, 期权列), (参考限制性列, 限制性列)]:
                src = ws.cell(row=r, column=src_c)
                dst = ws.cell(row=r, column=dst_c)
                if src.has_style:
                    dst.font = _copy(src.font)
                    dst.fill = _copy(src.fill)
                    dst.border = _copy(src.border)
                    dst.alignment = _copy(src.alignment)
                    dst.number_format = src.number_format

            if sheet类型 == '分公司':
                # 分公司累计：=SUMIF(INDIRECT(列$3&"!W:W"),$B行,INDIRECT(列$3&"!S:S"))
                ws.cell(row=r, column=期权列, value=
                    f'=SUMIF(INDIRECT({期权列字母}$3&"!W:W"),$B{r},INDIRECT({期权列字母}$3&"!S:S"))')
                ws.cell(row=r, column=限制性列, value=
                    f'=SUMIF(INDIRECT({限制性列字母}$3&"!W:W"),$B{r},INDIRECT({限制性列字母}$3&"!T:T"))')

            elif sheet类型 == '分对象':
                # 分对象累计：用ArrayFormula =INDIRECT(列$3&"!S"&ROW(某列行))
                # 期权用!S列，限制性用!T列
                # ROW参考列随行号变化（原始用了不同列但ROW结果一样，关键是ROW(当前行)）
                期权公式 = f'=INDIRECT({期权列字母}$3&"!S"&ROW(B{r}))'
                限制性公式 = f'=INDIRECT({限制性列字母}$3&"!T"&ROW(C{r}))'
                ws.cell(row=r, column=期权列, value=ArrayFormula(
                    ref=f'{期权列字母}{r}', text=期权公式))
                ws.cell(row=r, column=限制性列, value=ArrayFormula(
                    ref=f'{限制性列字母}{r}', text=限制性公式))

            elif sheet类型 == '分性质':
                # 分性质累计：=ROUND(SUMIF(INDIRECT(列$3&"!X:X"),$A行,INDIRECT(列$3&"!S:S")),2)
                ws.cell(row=r, column=期权列, value=
                    f'=ROUND(SUMIF(INDIRECT({期权列字母}$3&"!X:X"),$A{r},INDIRECT({期权列字母}$3&"!S:S")),2)')
                ws.cell(row=r, column=限制性列, value=
                    f'=ROUND(SUMIF(INDIRECT({限制性列字母}$3&"!X:X"),$A{r},INDIRECT({限制性列字母}$3&"!T:T")),2)')

        # 更新参考列为刚追加的列（方便下个月份追加时复制格式）
        参考期权列 = 期权列
        参考限制性列 = 限制性列

    print(f'  {sheet名}：追加了 {len(实际需追加)} 个月份（{", ".join(实际需追加)}）')


def _追加分公司汇总核对列(wb, 年份, 季度, 月份名列表):
    """
    在分公司累计sheet中追加年度汇总（2024年/2025年）、本季度汇总和账表核对列。
    需在 _追加累计sheet月份列 之后调用。
    """
    from copy import copy as _copy
    from openpyxl.utils import get_column_letter as _col_letter

    ws = wb['分公司累计']
    数据起始行 = 4
    数据结束行 = 32

    # 扫描row3，找出各年度月份列范围和本季度月份的期权列位置
    年度范围 = {}       # {'2024': (first_col, last_col), ...}
    季度期权列 = []     # 本季度各月的期权列号

    for c in range(1, ws.max_column + 1):
        v = ws.cell(row=3, column=c).value
        if not v:
            continue
        s = str(int(v)) if isinstance(v, (int, float)) else str(v)
        if len(s) == 6 and s.isdigit():
            年 = s[:4]
            if 年 not in 年度范围:
                年度范围[年] = [c, c]
            else:
                年度范围[年][1] = c
            # 本季度月份的期权列（每对的第一列）
            if s in 月份名列表:
                r2 = str(ws.cell(row=2, column=c).value or '')
                if '期权' in r2 and '限制' not in r2:
                    季度期权列.append(c)

    所有年度 = sorted(年度范围.keys())
    最后月份列 = max(年度范围[y][1] for y in 所有年度)
    参考列 = 最后月份列 - 1  # 最后一对的期权列

    # 清除旧的汇总/核对列（最后月份列之后的所有内容）
    # 先解除合并单元格
    合并区域副本 = list(ws.merged_cells.ranges)
    for mg in 合并区域副本:
        if mg.min_col > 最后月份列:
            ws.unmerge_cells(str(mg))
    for c in range(最后月份列 + 1, ws.max_column + 10):
        for r in range(1, 数据结束行 + 2):
            try:
                ws.cell(row=r, column=c).value = None
            except AttributeError:
                pass  # MergedCell残留，跳过

    def _复制格式(src_col, dst_col, row):
        try:
            src = ws.cell(row=row, column=src_col)
            dst = ws.cell(row=row, column=dst_col)
            if src.has_style:
                dst.font = _copy(src.font)
                dst.fill = _copy(src.fill)
                dst.border = _copy(src.border)
                dst.alignment = _copy(src.alignment)
                dst.number_format = src.number_format
        except AttributeError:
            pass  # 跳过合并单元格

    当前列 = 最后月份列 + 1

    # ---- 各年度汇总列 ----
    for 年 in 所有年度:
        first, last = 年度范围[年]
        fl = _col_letter(first)
        ll = _col_letter(last)

        期权col = 当前列
        限制col = 当前列 + 1
        eL = _col_letter(期权col)
        rL = _col_letter(限制col)

        # 行1：SUM
        ws.cell(row=1, column=期权col, value=f'=SUM({eL}{数据起始行}:{eL}{数据结束行})')
        ws.cell(row=1, column=限制col, value=f'=SUM({rL}{数据起始行}:{rL}{数据结束行})')
        # 行2：标题
        ws.cell(row=2, column=期权col, value=f'期权\n{年}年')
        ws.cell(row=2, column=限制col, value=f'限制性股票\n{年}年')
        # 行3：空
        ws.cell(row=3, column=期权col, value=None)
        ws.cell(row=3, column=限制col, value=None)
        # 格式 + 数据
        for r in range(1, 数据结束行 + 1):
            _复制格式(参考列, 期权col, r)
            _复制格式(参考列 + 1, 限制col, r)
        for r in range(数据起始行, 数据结束行 + 1):
            ws.cell(row=r, column=期权col,
                    value=f'=SUMIF(${fl}$2:${ll}$2,"期权",${fl}{r}:${ll}{r})')
            ws.cell(row=r, column=限制col,
                    value=f'=SUMIF(${fl}$2:${ll}$2,"限制性股票",${fl}{r}:${ll}{r})')
        当前列 += 2

    # ---- 本季度汇总列 ----
    if 季度期权列:
        期权col = 当前列
        限制col = 当前列 + 1
        eL = _col_letter(期权col)
        rL = _col_letter(限制col)
        季度中文 = "一二三四"[季度 - 1]

        ws.cell(row=1, column=期权col, value=f'=SUM({eL}{数据起始行}:{eL}{数据结束行})')
        ws.cell(row=1, column=限制col, value=f'=SUM({rL}{数据起始行}:{rL}{数据结束行})')
        ws.cell(row=2, column=期权col, value=f'期权\n{年份}年{季度中文}季度')
        ws.cell(row=2, column=限制col, value=f'限制性股票\n{年份}年{季度中文}季度')
        ws.cell(row=3, column=期权col, value=None)
        ws.cell(row=3, column=限制col, value=None)
        for r in range(1, 数据结束行 + 1):
            _复制格式(参考列, 期权col, r)
            _复制格式(参考列 + 1, 限制col, r)
        for r in range(数据起始行, 数据结束行 + 1):
            期权公式 = '+'.join([f'{_col_letter(c)}{r}' for c in 季度期权列])
            限制公式 = '+'.join([f'{_col_letter(c + 1)}{r}' for c in 季度期权列])
            ws.cell(row=r, column=期权col, value=f'={期权公式}')
            ws.cell(row=r, column=限制col, value=f'={限制公式}')
        当前列 += 2

    # 记录汇总列（年度+季度）写完后的右边界，用于确定标黄验证的填充范围
    验证右边界 = 当前列 - 1

    # ---- 借方账表核对 ----
    借方sheet = next((n for n in ['借方成本费用', '账面累计借方'] if n in wb.sheetnames), None)
    借方起始 = None
    if 借方sheet:
        借方起始 = 当前列
        for i in range(2):
            c = 当前列 + i
            ws.cell(row=2, column=c, value='借方账表核对')
            ws.cell(row=3, column=c, value='累计')
            for rr in range(1, 数据结束行 + 1):
                _复制格式(参考列 + (i % 2), c, rr)
        for r in range(数据起始行, 数据结束行 + 1):
            ws.cell(row=r, column=当前列, value=
                f'=ROUND(SUMIFS({借方sheet}!$H:$H,{借方sheet}!$C:$C,分公司累计!B{r},{借方sheet}!$B:$B,"股票期权")-D{r},2)')
            ws.cell(row=r, column=当前列 + 1, value=
                f'=ROUND(SUMIFS({借方sheet}!$H:$H,{借方sheet}!$C:$C,分公司累计!B{r},{借方sheet}!$B:$B,"限制性股票")-E{r},2)')
        当前列 += 2

    # ---- 贷方账表核对 ----
    贷方sheet = next((n for n in ['贷方资本公积', '账面累计贷方'] if n in wb.sheetnames), None)
    贷方起始 = None
    if 贷方sheet:
        贷方起始 = 当前列
        for i in range(2):
            c = 当前列 + i
            ws.cell(row=2, column=c, value='贷方账表核对')
            ws.cell(row=3, column=c, value='累计')
            for rr in range(1, 数据结束行 + 1):
                _复制格式(参考列 + (i % 2), c, rr)
        for r in range(数据起始行, 数据结束行 + 1):
            ws.cell(row=r, column=当前列, value=
                f'=ROUND(SUMIFS({贷方sheet}!M:M,{贷方sheet}!C:C,分公司累计!B{r},{贷方sheet}!A:A,"4002.99.01.02.01")-SUM(D{r+1}:D{数据结束行})-D{r},2)')
            ws.cell(row=r, column=当前列 + 1, value=
                f'=ROUND(SUMIFS({贷方sheet}!M:M,{贷方sheet}!C:C,分公司累计!B{r},{贷方sheet}!A:A,"4002.99.01.01.01")-SUM(E{r+1}:E{数据结束行})-E{r},2)')
        当前列 += 2

    # ---- 核对结果 ----
    if 借方起始 and 贷方起始:
        c = 当前列
        ws.cell(row=2, column=c, value='核对结果')
        _复制格式(参考列, c, 2)
        sl = _col_letter(借方起始)
        el = _col_letter(贷方起始 + 1)
        for r in range(数据起始行, 数据结束行 + 1):
            ws.cell(row=r, column=c, value=f'=IF(SUM({sl}{r}:{el}{r})<>0,"手动核对","OK")')
        当前列 += 1

    # ---- 更新累计列公式（cols 3-5）为SUMIF ----
    第一月份列 = min(年度范围[y][0] for y in 所有年度)
    fl = _col_letter(第一月份列)
    ll = _col_letter(最后月份列)
    for r in range(数据起始行, 数据结束行 + 1):
        try:
            ws.cell(row=r, column=4, value=f'=SUMIF(${fl}$2:${ll}$2,"期权",${fl}{r}:${ll}{r})')
        except AttributeError:
            pass
        try:
            ws.cell(row=r, column=5, value=f'=SUMIF(${fl}$2:${ll}$2,"限制性股票",${fl}{r}:${ll}{r})')
        except AttributeError:
            pass
        try:
            ws.cell(row=r, column=3, value=f'=D{r}+E{r}')
        except AttributeError:
            pass
    # 行1的SUM
    try:
        ws.cell(row=1, column=3, value=f'=SUM(C{数据起始行}:C{数据结束行})')
    except AttributeError:
        pass
    try:
        ws.cell(row=1, column=4, value=f'=SUM(D{数据起始行}:D{数据结束行})')
    except AttributeError:
        pass
    try:
        ws.cell(row=1, column=5, value=f'=SUM(E{数据起始行}:E{数据结束行})')
    except AttributeError:
        pass

    # ---- 标黄验证行（数据结束行+2，即行34）：三表交叉验证 ----
    # 公式模式: =ROUND(X1 - 分对象累计!{X+对象偏移}1 + 分对象累计!{X+对象偏移}1 - 分性质累计!{X+性质偏移}1, 2)
    # 偏移量是分公司累计和分对象累计/分性质累计的月份数据列起始位置之差
    验证行 = 数据结束行 + 2  # 行34
    黄色填充 = None

    # 检测偏移量：找到row3第一个月份名的列号在各sheet中的位置
    ws_对象 = wb.get('分对象累计') if isinstance(wb, dict) else (wb['分对象累计'] if '分对象累计' in wb.sheetnames else None)
    ws_性质 = wb.get('分性质累计') if isinstance(wb, dict) else (wb['分性质累计'] if '分性质累计' in wb.sheetnames else None)

    if ws_对象 and ws_性质:
        # 找第一个月份名（如202407）在各sheet的列号
        第一月份名 = None
        分公司首月列 = None
        for c in range(1, ws.max_column + 1):
            v = ws.cell(row=3, column=c).value
            if v:
                s = str(int(v)) if isinstance(v, (int, float)) else str(v)
                if len(s) == 6 and s.isdigit():
                    第一月份名 = s
                    分公司首月列 = c
                    break

        if 第一月份名 and 分公司首月列:
            对象首月列 = None
            for c in range(1, ws_对象.max_column + 1):
                v = ws_对象.cell(row=3, column=c).value
                if v:
                    s = str(int(v)) if isinstance(v, (int, float)) else str(v)
                    if s == 第一月份名:
                        对象首月列 = c
                        break
            性质首月列 = None
            for c in range(1, ws_性质.max_column + 1):
                v = ws_性质.cell(row=3, column=c).value
                if v:
                    s = str(int(v)) if isinstance(v, (int, float)) else str(v)
                    if s == 第一月份名:
                        性质首月列 = c
                        break

            if 对象首月列 and 性质首月列:
                对象偏移 = 对象首月列 - 分公司首月列
                性质偏移 = 性质首月列 - 分公司首月列

                # 获取黄色填充格式（从已有的验证行单元格复制）
                for c in range(分公司首月列, 最后月份列 + 1):
                    existing = ws.cell(row=验证行, column=c)
                    if existing.fill and existing.fill.start_color:
                        try:
                            if existing.fill.start_color.rgb == 'FFFFFF00':
                                黄色填充 = _copy(existing.fill)
                                break
                        except (TypeError, ValueError):
                            pass
                if not 黄色填充:
                    from openpyxl.styles import PatternFill
                    黄色填充 = PatternFill(start_color='FFFFFF00', end_color='FFFFFF00', fill_type='solid')

                # 为所有月份列+年度汇总列+季度汇总列写验证公式
                for c in range(分公司首月列, 验证右边界 + 1):
                    对象列 = c + 对象偏移
                    性质列 = c + 性质偏移
                    cl = _col_letter(c)
                    ol = _col_letter(对象列)
                    nl = _col_letter(性质列)
                    try:
                        ws.cell(row=验证行, column=c, value=
                            f'=ROUND({cl}1-分对象累计!{ol}1+分对象累计!{ol}1-分性质累计!{nl}1,2)')
                        ws.cell(row=验证行, column=c).fill = 黄色填充
                    except AttributeError:
                        pass

                # 借方/贷方核对列的SUM也放到验证行
                if 借方起始:
                    for i in range(2):
                        try:
                            c = 借方起始 + i
                            ws.cell(row=验证行, column=c, value=
                                f'=SUM({_col_letter(c)}{数据起始行}:{_col_letter(c)}{数据结束行})')
                        except AttributeError:
                            pass
                if 贷方起始:
                    for i in range(2):
                        try:
                            c = 贷方起始 + i
                            ws.cell(row=验证行, column=c, value=
                                f'=SUM({_col_letter(c)}{数据起始行}:{_col_letter(c)}{数据结束行})')
                        except AttributeError:
                            pass

                print(f'  分公司累计：标黄验证行已更新（行{验证行}，列{分公司首月列}-{最后月份列}）')

    print(f'  分公司累计：追加了年度汇总和核对列，最终列数={当前列 - 1}')


def _追加分性质汇总核对列(wb, 年份, 季度, 月份名列表):
    """
    在分性质累计sheet中追加年度汇总和借方核对列。
    需在 _追加累计sheet月份列 之后调用。
    """
    from copy import copy as _copy
    from openpyxl.utils import get_column_letter as _col_letter

    ws = wb['分性质累计']
    数据起始行 = 4
    数据结束行 = 7

    # 扫描row3找年度范围
    年度范围 = {}
    for c in range(1, ws.max_column + 1):
        v = ws.cell(row=3, column=c).value
        if not v:
            continue
        s = str(int(v)) if isinstance(v, (int, float)) else str(v)
        if len(s) == 6 and s.isdigit():
            年 = s[:4]
            if 年 not in 年度范围:
                年度范围[年] = [c, c]
            else:
                年度范围[年][1] = c

    if not 年度范围:
        return

    所有年度 = sorted(年度范围.keys())
    最后月份列 = max(年度范围[y][1] for y in 所有年度)
    参考列 = 最后月份列 - 1

    # 清除旧内容（先解除合并单元格）
    合并区域副本 = list(ws.merged_cells.ranges)
    for mg in 合并区域副本:
        if mg.min_col > 最后月份列:
            ws.unmerge_cells(str(mg))
    for c in range(最后月份列 + 1, ws.max_column + 10):
        for r in range(1, 数据结束行 + 2):
            try:
                ws.cell(row=r, column=c).value = None
            except AttributeError:
                pass

    def _复制格式(src_col, dst_col, row):
        try:
            src = ws.cell(row=row, column=src_col)
            dst = ws.cell(row=row, column=dst_col)
            if src.has_style:
                dst.font = _copy(src.font)
                dst.fill = _copy(src.fill)
                dst.border = _copy(src.border)
                dst.alignment = _copy(src.alignment)
                dst.number_format = src.number_format
        except AttributeError:
            pass  # 跳过合并单元格

    当前列 = 最后月份列 + 1

    # 找本季度各月的期权列（用于生成季度汇总公式）
    季度期权列 = []
    for c in range(1, 最后月份列 + 1):
        v = ws.cell(row=3, column=c).value
        if v:
            s = str(int(v)) if isinstance(v, (int, float)) else str(v)
            if s in 月份名列表:
                r2 = str(ws.cell(row=2, column=c).value or '')
                if '期权' in r2 and '限制' not in r2:
                    季度期权列.append(c)

    # ---- 各年度汇总列 ----
    for 年 in 所有年度:
        first, last = 年度范围[年]
        fl = _col_letter(first)
        ll = _col_letter(last)

        期权col = 当前列
        限制col = 当前列 + 1

        ws.cell(row=2, column=期权col, value=f'期权\n{年}年')
        ws.cell(row=2, column=限制col, value=f'限制性股票\n{年}年')
        ws.cell(row=3, column=期权col, value=None)
        ws.cell(row=3, column=限制col, value=None)
        for r in range(1, 数据结束行 + 1):
            _复制格式(参考列, 期权col, r)
            _复制格式(参考列 + 1, 限制col, r)
        for r in range(数据起始行, 数据结束行 + 1):
            ws.cell(row=r, column=期权col,
                    value=f'=SUMIF(${fl}$2:${ll}$2,"期权",${fl}{r}:${ll}{r})')
            ws.cell(row=r, column=限制col,
                    value=f'=SUMIF(${fl}$2:${ll}$2,"限制性股票",${fl}{r}:${ll}{r})')
        # 行1：SUM
        eL = _col_letter(期权col)
        rL = _col_letter(限制col)
        ws.cell(row=1, column=期权col, value=f'=SUM({eL}{数据起始行}:{eL}{数据结束行})')
        ws.cell(row=1, column=限制col, value=f'=SUM({rL}{数据起始行}:{rL}{数据结束行})')
        当前列 += 2

    # ---- 本季度汇总列 ----
    if 季度期权列:
        期权col = 当前列
        限制col = 当前列 + 1
        eL = _col_letter(期权col)
        rL = _col_letter(限制col)
        季度中文 = "一二三四"[季度 - 1]

        ws.cell(row=1, column=期权col, value=f'=SUM({eL}{数据起始行}:{eL}{数据结束行})')
        ws.cell(row=1, column=限制col, value=f'=SUM({rL}{数据起始行}:{rL}{数据结束行})')
        ws.cell(row=2, column=期权col, value=f'期权\n{年份}年{季度中文}季度')
        ws.cell(row=2, column=限制col, value=f'限制性股票\n{年份}年{季度中文}季度')
        ws.cell(row=3, column=期权col, value=None)
        ws.cell(row=3, column=限制col, value=None)
        for r in range(1, 数据结束行 + 1):
            _复制格式(参考列, 期权col, r)
            _复制格式(参考列 + 1, 限制col, r)
        for r in range(数据起始行, 数据结束行 + 1):
            期权公式 = '+'.join([f'{_col_letter(c)}{r}' for c in 季度期权列])
            限制公式 = '+'.join([f'{_col_letter(c + 1)}{r}' for c in 季度期权列])
            ws.cell(row=r, column=期权col, value=f'={期权公式}')
            ws.cell(row=r, column=限制col, value=f'={限制公式}')
        当前列 += 2

    # 记录汇总列（年度+季度）写完后的右边界，用于标黄验证的填充范围
    性质验证右边界 = 当前列 - 1

    # ---- 借方账表核对 ----
    借方sheet = next((n for n in ['借方成本费用', '账面累计借方'] if n in wb.sheetnames), None)
    if 借方sheet:
        for i in range(2):
            c = 当前列 + i
            ws.cell(row=2, column=c, value='借方账表核对')
            ws.cell(row=3, column=c, value='累计')
            for rr in range(1, 数据结束行 + 1):
                _复制格式(参考列 + (i % 2), c, rr)
        # 分性质的核对公式（用通配符匹配科目）
        科目通配 = {
            '主营业务成本': '*5201*',
            '管理费用': '*6602*',
            '销售费用': '*6601*',
            '研发费用': '*5301*',
        }
        for r in range(数据起始行, 数据结束行 + 1):
            费用名 = ws.cell(row=r, column=1).value
            通配 = 科目通配.get(str(费用名).strip(), f'*{费用名}*') if 费用名 else '*'
            ws.cell(row=r, column=当前列, value=
                f'=SUMIFS({借方sheet}!H:H,{借方sheet}!A:A,"{通配}",{借方sheet}!B:B,"股票期权")-C{r}')
            ws.cell(row=r, column=当前列 + 1, value=
                f'=SUMIFS({借方sheet}!H:H,{借方sheet}!A:A,"{通配}",{借方sheet}!B:B,"限制性股票")-D{r}')
        当前列 += 2

    # 更新累计列
    第一月份列 = min(年度范围[y][0] for y in 所有年度)
    fl = _col_letter(第一月份列)
    ll = _col_letter(最后月份列)
    for r in range(数据起始行, 数据结束行 + 1):
        try:
            ws.cell(row=r, column=3, value=f'=SUMIF(${fl}$2:${ll}$2,"期权",${fl}{r}:${ll}{r})')
        except AttributeError:
            pass
        try:
            ws.cell(row=r, column=4, value=f'=SUMIF(${fl}$2:${ll}$2,"限制性股票",${fl}{r}:${ll}{r})')
        except AttributeError:
            pass
        try:
            ws.cell(row=r, column=2, value=f'=C{r}+D{r}')
        except AttributeError:
            pass

    # ---- 标黄验证行（数据结束行+2）：与分公司累计交叉核对 ----
    验证行 = 数据结束行 + 2  # 行9
    from openpyxl.styles import PatternFill
    黄色填充 = PatternFill(start_color='FFFFFF00', end_color='FFFFFF00', fill_type='solid')

    ws_公司 = wb['分公司累计'] if '分公司累计' in wb.sheetnames else None
    if ws_公司:
        # 通过第一个月份列计算偏移（分公司列 = 分性质列 + 公司偏移）
        性质首月列_val = None
        公司首月列_val = None
        for c in range(1, ws.max_column + 1):
            v = ws.cell(row=3, column=c).value
            if v:
                s = str(int(v)) if isinstance(v, (int, float)) else str(v)
                if len(s) == 6 and s.isdigit():
                    性质首月列_val = c
                    for cc in range(1, ws_公司.max_column + 1):
                        vv = ws_公司.cell(row=3, column=cc).value
                        if vv:
                            ss = str(int(vv)) if isinstance(vv, (int, float)) else str(vv)
                            if ss == s:
                                公司首月列_val = cc
                                break
                    break

        if 性质首月列_val and 公司首月列_val:
            公司偏移 = 公司首月列_val - 性质首月列_val
            for c in range(第一月份列, 性质验证右边界 + 1):
                r2 = str(ws.cell(row=2, column=c).value or '')
                cl = _col_letter(c)
                公司cl = _col_letter(c + 公司偏移)
                if '期权' in r2 or '限制' in r2:
                    try:
                        ws.cell(row=验证行, column=c, value=f'=ROUND({cl}1-分公司累计!{公司cl}1,2)')
                        ws.cell(row=验证行, column=c).fill = 黄色填充
                    except AttributeError:
                        pass

    print(f'  分性质累计：追加了年度汇总、季度汇总和标黄验证行，最终列数={当前列 - 1}')


def _追加分对象汇总核对列(wb, 年份, 季度, 月份名列表):
    """
    在分对象累计sheet中追加年度汇总、本季度汇总和标黄验证行。
    需在 _追加累计sheet月份列 之后调用。
    """
    from copy import copy as _copy
    from openpyxl.utils import get_column_letter as _col_letter
    from openpyxl.styles import PatternFill

    ws = wb['分对象累计']
    数据起始行 = 4
    数据结束行 = 561

    # 扫描row3找年度范围
    年度范围 = {}
    季度期权列 = []
    for c in range(1, ws.max_column + 1):
        v = ws.cell(row=3, column=c).value
        if not v:
            continue
        s = str(int(v)) if isinstance(v, (int, float)) else str(v)
        if len(s) == 6 and s.isdigit():
            年 = s[:4]
            if 年 not in 年度范围:
                年度范围[年] = [c, c]
            else:
                年度范围[年][1] = c
            if s in 月份名列表:
                r2 = str(ws.cell(row=2, column=c).value or '')
                if '期权' in r2 and '限制' not in r2:
                    季度期权列.append(c)

    if not 年度范围:
        return

    所有年度 = sorted(年度范围.keys())
    最后月份列 = max(年度范围[y][1] for y in 所有年度)
    参考列 = 最后月份列 - 1

    # 清除旧汇总列
    合并区域副本 = list(ws.merged_cells.ranges)
    for mg in 合并区域副本:
        if mg.min_col > 最后月份列:
            ws.unmerge_cells(str(mg))
    for c in range(最后月份列 + 1, ws.max_column + 10):
        for r in range(1, 数据结束行 + 4):
            try:
                ws.cell(row=r, column=c).value = None
            except AttributeError:
                pass

    def _复制格式(src_col, dst_col, row):
        try:
            src = ws.cell(row=row, column=src_col)
            dst = ws.cell(row=row, column=dst_col)
            if src.has_style:
                dst.font = _copy(src.font)
                dst.fill = _copy(src.fill)
                dst.border = _copy(src.border)
                dst.alignment = _copy(src.alignment)
                dst.number_format = src.number_format
        except AttributeError:
            pass

    当前列 = 最后月份列 + 1

    # ---- 各年度汇总列 ----
    第一月份列 = min(年度范围[y][0] for y in 所有年度)
    for 年 in 所有年度:
        first, last = 年度范围[年]
        fl = _col_letter(first)
        ll = _col_letter(last)

        期权col = 当前列
        限制col = 当前列 + 1
        eL = _col_letter(期权col)
        rL = _col_letter(限制col)

        ws.cell(row=1, column=期权col, value=f'=SUM({eL}${数据起始行}:{eL}${数据结束行})')
        ws.cell(row=1, column=限制col, value=f'=SUM({rL}${数据起始行}:{rL}${数据结束行})')
        ws.cell(row=2, column=期权col, value=f'期权\n{年}年')
        ws.cell(row=2, column=限制col, value=f'限制性股票\n{年}年')
        ws.cell(row=3, column=期权col, value=None)
        ws.cell(row=3, column=限制col, value=None)
        for r in range(1, min(数据结束行 + 1, 数据起始行 + 5)):
            _复制格式(参考列, 期权col, r)
            _复制格式(参考列 + 1, 限制col, r)
        for r in range(数据起始行, 数据结束行 + 1):
            ws.cell(row=r, column=期权col,
                    value=f'=SUMIF(${fl}$2:${ll}$2,"期权",${fl}{r}:${ll}{r})')
            ws.cell(row=r, column=限制col,
                    value=f'=SUMIF(${fl}$2:${ll}$2,"限制性股票",${fl}{r}:${ll}{r})')
        当前列 += 2

    # ---- 本季度汇总列 ----
    if 季度期权列:
        期权col = 当前列
        限制col = 当前列 + 1
        eL = _col_letter(期权col)
        rL = _col_letter(限制col)
        季度中文 = "一二三四"[季度 - 1]

        ws.cell(row=1, column=期权col, value=f'=SUM({eL}${数据起始行}:{eL}${数据结束行})')
        ws.cell(row=1, column=限制col, value=f'=SUM({rL}${数据起始行}:{rL}${数据结束行})')
        ws.cell(row=2, column=期权col, value=f'期权\n{年份}年{季度中文}季度')
        ws.cell(row=2, column=限制col, value=f'限制性股票\n{年份}年{季度中文}季度')
        ws.cell(row=3, column=期权col, value=None)
        ws.cell(row=3, column=限制col, value=None)
        for r in range(1, min(数据结束行 + 1, 数据起始行 + 5)):
            _复制格式(参考列, 期权col, r)
            _复制格式(参考列 + 1, 限制col, r)
        for r in range(数据起始行, 数据结束行 + 1):
            期权公式 = '+'.join([f'{_col_letter(c)}{r}' for c in 季度期权列])
            限制公式 = '+'.join([f'{_col_letter(c + 1)}{r}' for c in 季度期权列])
            ws.cell(row=r, column=期权col, value=f'={期权公式}')
            ws.cell(row=r, column=限制col, value=f'={限制公式}')
        当前列 += 2

    # 记录汇总列（年度+季度）写完后的右边界，用于确定标黄验证的填充范围
    对象验证右边界 = 当前列 - 1

    # ---- 标黄验证行：与分公司累计总合计交叉核对 ----
    验证行 = 数据结束行 + 2  # 行563
    黄色填充 = PatternFill(start_color='FFFFFF00', end_color='FFFFFF00', fill_type='solid')

    ws_公司 = wb['分公司累计'] if '分公司累计' in wb.sheetnames else None
    if ws_公司:
        # 通过第一个月份列的位置计算偏移量（分公司列 = 分对象列 + 公司偏移）
        对象首月列_val = None
        公司首月列_val = None
        for c in range(1, ws.max_column + 1):
            v = ws.cell(row=3, column=c).value
            if v:
                s = str(int(v)) if isinstance(v, (int, float)) else str(v)
                if len(s) == 6 and s.isdigit():
                    对象首月列_val = c
                    # 在分公司累计找同一个月份
                    for cc in range(1, ws_公司.max_column + 1):
                        vv = ws_公司.cell(row=3, column=cc).value
                        if vv:
                            ss = str(int(vv)) if isinstance(vv, (int, float)) else str(vv)
                            if ss == s:
                                公司首月列_val = cc
                                break
                    break

        if 对象首月列_val and 公司首月列_val:
            公司偏移 = 公司首月列_val - 对象首月列_val

            # 为所有月份列+年度汇总列+季度汇总列写验证公式
            for c in range(第一月份列, 对象验证右边界 + 1):
                r2 = str(ws.cell(row=2, column=c).value or '')
                cl = _col_letter(c)
                公司列 = c + 公司偏移
                公司cl = _col_letter(公司列)
                if '期权' in r2 and '限制' not in r2:
                    try:
                        ws.cell(row=验证行, column=c, value=f'=ROUND({cl}1-分公司累计!{公司cl}1,2)')
                        ws.cell(row=验证行, column=c).fill = 黄色填充
                    except AttributeError:
                        pass
                elif '限制' in r2:
                    try:
                        ws.cell(row=验证行, column=c, value=f'=ROUND({cl}1-分公司累计!{公司cl}1,2)')
                        ws.cell(row=验证行, column=c).fill = 黄色填充
                    except AttributeError:
                        pass

    # 更新累计列公式（cols 6-8）
    fl = _col_letter(第一月份列)
    ll = _col_letter(最后月份列)
    for r in range(数据起始行, 数据结束行 + 1):
        try:
            ws.cell(row=r, column=7, value=f'=SUMIF(${fl}$2:${ll}$2,"期权",${fl}{r}:${ll}{r})')
        except AttributeError:
            pass
        try:
            ws.cell(row=r, column=8, value=f'=SUMIF(${fl}$2:${ll}$2,"限制性股票",${fl}{r}:${ll}{r})')
        except AttributeError:
            pass
        try:
            ws.cell(row=r, column=6, value=f'=G{r}+H{r}')
        except AttributeError:
            pass

    print(f'  分对象累计：追加了年度汇总和核对列，最终列数={当前列 - 1}')


# ============================================================
# 十五、主函数
# ============================================================

def _读取全部输入(输入文件夹, 季参, 月份名列表, 三个月):
    """
    读取所有输入文件的数据，返回一个字典包含后续计算所需的全部数据。
    将原来 main 函数中读取阶段（Step 1）的逻辑封装为独立函数。
    """
    大明细表路径 = os.path.join(输入文件夹, 季参['大明细表文件名'])

    # 研发人员来源
    if not 季参['研发人员文件名']:
        raise FileNotFoundError('找不到研发人员文件，请在输入文件夹中放入包含"研发人员"字样的.xlsm文件')
    研发来源路径 = os.path.join(输入文件夹, 季参['研发人员文件名'])

    人员列表 = 读取人员参数(大明细表路径, 月份名列表[0])
    公司简称到编码, 公司全称到简称, 公司全称到编码, 公司编码到全称, 公司全称到税率 = 读取映射表(大明细表路径)

    # 读取每月薪酬数据（合并函数，每份薪酬表只打开一次）
    月度薪酬数据 = {}
    月度薪酬数据_简单 = {}
    各月原始部门对照 = {}
    for 月份名 in 月份名列表:
        薪酬路径 = os.path.join(输入文件夹, 季参['薪酬文件名映射'][月份名])
        完整信息 = 读取薪酬表完整信息(薪酬路径)
        薪酬数据 = 完整信息['薪酬数据']
        公司简称到编码.update(完整信息['公司映射'])
        月度薪酬数据[月份名] = 薪酬数据
        月度薪酬数据_简单[月份名] = {姓名: 信息[0] for 姓名, 信息 in 薪酬数据.items()}
        各月原始部门对照[月份名] = 完整信息['部门对照']

    # 补充固定人员
    固定补充人员 = {
        '丁永红': ('广州公司', '可靠性与环境工程事业部', '可靠性与环境军工技术部'),
        '张军4':  ('广州公司', '可靠性与环境工程事业部', '可靠性与环境军工技术部'),
    }
    for 月份名 in 月份名列表:
        for 姓名, 信息 in 固定补充人员.items():
            if 姓名 not in 月度薪酬数据[月份名]:
                月度薪酬数据[月份名][姓名] = 信息
                月度薪酬数据_简单[月份名][姓名] = 信息[0]

    # 从上账记录回补未匹配人员
    上账记录行列表 = 读取上账记录(大明细表路径)
    上账最新 = {}
    上账费用性质 = {}
    for r in 上账记录行列表[2:]:
        姓名 = str(r[6]).strip() if r[6] else ''
        期权 = r[8] if r[8] else 0
        限制性 = r[9] if r[9] else 0
        if not 姓名 or (期权 <= 0 and 限制性 <= 0):
            continue
        公司 = str(r[2]).strip() if r[2] else ''
        成本中心 = str(r[3]).strip() if r[3] else ''
        部门 = str(r[4]).strip() if r[4] else ''
        费用性质 = str(r[10]).strip() if r[10] and str(r[10]).strip() != 'None' else ''
        if 公司:
            上账最新[姓名] = (公司, 成本中心, 部门 if 部门 and 部门 != 'None' else 成本中心)
            if 费用性质:
                上账费用性质[姓名] = 费用性质简称映射.get(费用性质, 费用性质)

    激励对象姓名 = {人['姓名'] for 人 in 人员列表 if 人['是否在职'] == '是'}
    回补数量 = 0
    for 月份名 in 月份名列表:
        for 姓名 in 激励对象姓名:
            if 姓名 not in 月度薪酬数据[月份名] and 姓名 in 上账最新:
                月度薪酬数据[月份名][姓名] = 上账最新[姓名]
                月度薪酬数据_简单[月份名][姓名] = 上账最新[姓名][0]
                回补数量 += 1
    if 回补数量 > 0:
        print(f'  从上账记录回补了 {回补数量} 条（{回补数量 // len(月份名列表)} 人 × {len(月份名列表)} 月）')

    # 读取部门对照表和研发人员
    部门编码变动 = 检测部门对照变动(各月原始部门对照, 月份名列表)
    if 部门编码变动:
        print(f'  检测到 {len(部门编码变动)} 个部门的成本中心编码在季度内发生变化：')
        for 变动 in 部门编码变动:
            print(f'    {变动["部门名称"]}: ' + ', '.join(
                f'{月}={值[0] if 值 else "无"}' for 月, 值 in 变动['各月编码'].items()))
    月度部门对照 = 合并部门对照_用最新月(各月原始部门对照, 月份名列表)
    研发人员映射 = 读取研发人员映射(研发来源路径)

    return {
        '大明细表路径': 大明细表路径,
        '人员列表': 人员列表,
        '研发人员数': len(研发人员映射),
        '公司简称到编码': 公司简称到编码,
        '公司全称到简称': 公司全称到简称, '公司全称到编码': 公司全称到编码,
        '公司编码到全称': 公司编码到全称, '公司全称到税率': 公司全称到税率,
        '月度薪酬数据': 月度薪酬数据, '月度薪酬数据_简单': 月度薪酬数据_简单,
        '上账费用性质': 上账费用性质, '上账记录行列表': 上账记录行列表,
        '月度部门对照': 月度部门对照, '研发人员映射': 研发人员映射,
        '部门编码变动': 部门编码变动, '研发来源路径': 研发来源路径,
    }

def 运行季度计提(输入文件夹, 输出文件夹, 年份, 季度, 收盘价, 行权价, 授予价,
               进度回调=None):
    """在临时目录完成季度计提，全部成功后发布正式文件。"""
    return 在临时目录生成并发布(
        输出文件夹,
        lambda 临时目录: _运行季度计提直接输出(
            输入文件夹, str(临时目录), 年份, 季度, 收盘价, 行权价, 授予价,
            进度回调=进度回调),
    )


def _运行季度计提直接输出(输入文件夹, 输出文件夹, 年份, 季度, 收盘价, 行权价, 授予价,
                       进度回调=None):
    """
    一步到位执行季度计提全流程，生成EAS模板和季度工作簿。

    参数:
        输入文件夹: 包含薪酬表、大明细表、上账模版等文件的文件夹
        输出文件夹: 输出文件的目标文件夹
        年份: 如2025
        季度: 1-4
        收盘价: 季末收盘价（递延所得税用）
        行权价: 期权行权价（递延所得税用，用原始价格14.56）
        授予价: 限制性股票授予价格（递延所得税用）
        进度回调: 可选的回调函数，接收(步骤描述, 百分比)

    返回: 结果字典，包含各步骤的统计信息
    """
    基础参数 = 校验基础参数(输入文件夹, 输出文件夹, 年份, 季度, 收盘价)
    输入文件夹 = str(基础参数['输入文件夹'])
    输出文件夹 = str(基础参数['输出文件夹'])
    年份 = 基础参数['年份']
    季度 = 基础参数['季度']
    收盘价 = 基础参数['收盘价']
    校验季度输入结构(输入文件夹, 年份, 季度)

    def 报告进度(描述, 百分比):
        if 进度回调:
            进度回调(描述, 百分比)
        print(f'[{百分比:3d}%] {描述}')

    # 确保输出文件夹存在
    os.makedirs(输出文件夹, exist_ok=True)

    结果 = {}

    # ---- 推导季度参数 ----
    报告进度('推导季度参数...', 0)
    季参 = 推导季度参数(年份, 季度, 输入文件夹)
    三个月 = 季参['三个月']
    月份名列表 = 季参['月份名列表']
    季末日 = 季参['季末日']
    会计期间 = 三个月[-1][1]  # 最后一个月的月份号

    # 打印匹配到的文件名
    print(f'  大明细表: {季参["大明细表文件名"]}')
    print(f'  上账模版: {季参["上账模版文件名"]}')
    print(f'  研发人员: {季参["研发人员文件名"]}')
    print(f'  离职名单: {季参["离职名单文件名"]}')
    for 月, 文件 in 季参['薪酬文件名映射'].items():
        print(f'  薪酬表({月}): {文件}')

    # ---- Step 1: 读取全部输入（提取为独立函数）----
    报告进度('读取输入文件...', 5)
    输入数据 = _读取全部输入(输入文件夹, 季参, 月份名列表, 三个月)
    人员列表 = 输入数据['人员列表']
    公司简称到编码 = 输入数据['公司简称到编码']
    公司全称到编码 = 输入数据['公司全称到编码']
    公司编码到全称 = 输入数据['公司编码到全称']
    公司全称到税率 = 输入数据['公司全称到税率']
    月度薪酬数据 = 输入数据['月度薪酬数据']
    月度薪酬数据_简单 = 输入数据['月度薪酬数据_简单']
    上账费用性质 = 输入数据['上账费用性质']
    上账记录行列表_预读 = 输入数据['上账记录行列表']
    月度部门对照 = 输入数据['月度部门对照']
    研发人员映射 = 输入数据['研发人员映射']
    大明细表路径 = 输入数据['大明细表路径']
    研发来源路径 = 输入数据['研发来源路径']
    结果['人员数'] = len(人员列表)
    结果['研发人员数'] = 输入数据['研发人员数']

    # ---- Step 2: 加速法费用计算 ----
    报告进度('计算加速法月费用...', 25)
    月费用表 = 计算全部人员月费用(人员列表, 三个月)

    # ---- 提前确定新离职人员（必须在生成EAS前执行）----
    # 规则：新离职人员当季不计提任何费用，只有冲销凭证，正常计提EAS不能包含他们
    报告进度('确定新离职人员...', 30)
    离职名单路径 = os.path.join(输入文件夹, 季参['离职名单文件名']) if 季参['离职名单文件名'] else None
    新离职人员 = 确定新离职人员(大明细表路径, 季参['上季度末月份名'], 月份名列表[0],
                              离职名单路径, 季末日)
    结果['新离职人数'] = len(新离职人员)
    if 新离职人员:
        print(f'  新离职人员({len(新离职人员)}人): {新离职人员}')
        # 将新离职人员在月费用表中全部清零（当季不计提，仅有冲销）
        新离职姓名集_早 = set(新离职人员)
        清零数 = 0
        for key in list(月费用表.keys()):
            if key[0] in 新离职姓名集_早:
                月费用表[key] = (0.0, 0.0, 0.0, 0.0)
                清零数 += 1
        print(f'  已将{len(新离职姓名集_早)}名新离职人员的月费用清零（共{清零数}条）')

    # ---- Step 3-5: 正常计提EAS凭证 ----
    报告进度('生成正常计提EAS凭证...', 35)
    借方汇总, 公司期权合计, 公司限制性合计, 未匹配人员, 人员核算映射 = 生成正常计提凭证(
        人员列表, 月费用表, 月度薪酬数据, 月度部门对照, 研发人员映射,
        公司简称到编码, 三个月, 月份名列表, 上账费用性质
    )
    结果['正常借方分组数'] = len(借方汇总)
    结果['正常涉及公司数'] = len(公司期权合计)
    结果['未匹配人员数'] = len(未匹配人员)

    正常EAS路径 = os.path.join(输出文件夹, f'EAS导入模板-各公司股份支付费用计提-{月份名列表[-1]}.xlsx')
    正常行数 = 输出正常计提EAS(正常EAS路径, 借方汇总, 公司期权合计, 公司限制性合计,
                              季末日, 会计期间, 季参['正常摘要'])
    结果['正常EAS行数'] = 正常行数

    # ---- Step 6: 离职冲销 ----
    报告进度('处理离职冲销...', 50)
    # 复用前面已读取的上账记录（不再重复读取文件）
    上账记录行列表 = 上账记录行列表_预读

    冲销数据 = 生成离职冲销数据(上账记录行列表, 新离职人员, 公司简称到编码)
    冲销借方, 冲销公司期权贷, 冲销公司限制性贷 = 生成冲销EAS借贷方(冲销数据)
    结果['冲销分组数'] = len(冲销借方)

    冲销EAS路径 = os.path.join(输出文件夹, f'EAS导入模版-冲回离职人员成本费用-{月份名列表[-1]}.xlsx')
    冲销行数 = 输出冲销EAS(冲销EAS路径, 冲销借方, 冲销公司期权贷, 冲销公司限制性贷,
                          季末日, 会计期间, 季参['冲销摘要'])
    结果['冲销EAS行数'] = 冲销行数

    # ---- Step 7: 母公司对子公司长投凭证 ----
    报告进度('生成母公司长投凭证...', 65)
    新离职人员授予日公司 = 确定离职人员授予日公司(大明细表路径, 月份名列表[0], 新离职人员, 公司全称到编码)

    # 读取月度公司归属（fallback用）
    月度公司归属 = 读取月度公司归属(大明细表路径, 月份名列表, 公司全称到编码)

    长投期权合计, 长投限制性合计 = 生成母公司长投凭证_v2(
        人员列表, 月费用表, 月度薪酬数据_简单, 公司简称到编码,
        月度公司归属, 三个月, 月份名列表,
        上账记录行列表, 新离职人员, 新离职人员授予日公司
    )

    被投编码映射 = 构建被投编码映射(set(公司简称到编码.values()))

    母公司EAS路径 = os.path.join(输出文件夹, f'EAS导入模板-母公司对子公司-{月份名列表[-1]}.xlsx')
    母公司行数 = 输出母公司长投EAS(母公司EAS路径, 长投期权合计, 长投限制性合计, 被投编码映射,
                                  公司编码到全称, 季末日, 会计期间, 季参['母公司摘要'])
    结果['母公司EAS行数'] = 母公司行数

    # ---- Step 8: 递延所得税 ----
    报告进度('计算递延所得税...', 80)
    递延所得税结果 = 计算递延所得税(
        人员列表, 收盘价, 行权价, 授予价,
        季参['累计月数'], 季参['累计天数'], 公司全称到税率
    )
    结果['递延所得税人数'] = len([r for r in 递延所得税结果 if r['期权递延资产'] != 0 or r['限制性递延资产'] != 0])

    # ---- 自检 ----
    报告进度('自检校验...', 88)
    自检结果 = 执行自检(
        人员列表=人员列表,
        月费用表=月费用表,
        月份名列表=月份名列表,
        三个月=三个月,
        借方汇总=借方汇总,
        公司期权合计=公司期权合计,
        公司限制性合计=公司限制性合计,
        冲销借方=冲销借方,
        冲销公司期权贷=冲销公司期权贷,
        冲销公司限制性贷=冲销公司限制性贷,
        长投期权合计=长投期权合计,
        长投限制性合计=长投限制性合计,
        新离职人员=新离职人员,
        上账记录行列表=上账记录行列表,
        公司简称到编码=公司简称到编码,
        未匹配人员=未匹配人员,
        人员核算映射=人员核算映射,
    )
    结果['自检'] = 自检结果

    # ---- 输出季度工作簿 ----
    报告进度('输出季度工作簿...', 92)
    季度中文 = {1: 'Q1', 2: 'Q2', 3: 'Q3', 4: 'Q4'}
    工作簿路径 = os.path.join(输出文件夹, f'股份支付-{年份}{季度中文[季度]}.xlsx')
    输出季度工作簿(工作簿路径, 人员列表, 月费用表, 月份名列表, 递延所得税结果,
                  借方汇总, 公司期权合计, 公司限制性合计,
                  冲销借方, 冲销公司期权贷, 冲销公司限制性贷,
                  长投期权合计, 长投限制性合计,
                  公司编码到全称, 年份, 季度, 人员核算映射,
                  未匹配人员, 自检结果)

    # ---- 增量更新大明细表 ----
    报告进度('增量更新大明细表...', 96)
    大明细更新路径 = os.path.join(输出文件夹, f'股份支付费用分摊-{月份名列表[-1]}.xlsx')
    # 构建离职日期映射（从离职名单读取）
    离职日期映射 = {}
    if 离职名单路径 and os.path.exists(离职名单路径):
        wb_离职 = openpyxl.load_workbook(离职名单路径, read_only=True, data_only=True)
        ws_离职 = wb_离职[wb_离职.sheetnames[0]]
        import re as _re
        for row in ws_离职.iter_rows(min_row=2, values_only=True):
            if not row[1]:
                continue
            姓名 = str(row[1]).strip()
            离职日 = row[4]
            if not 离职日:
                continue
            if hasattr(离职日, 'date'):
                离职日期映射[姓名] = 离职日
            elif isinstance(离职日, date):
                from datetime import datetime as _dt
                离职日期映射[姓名] = _dt(离职日.year, 离职日.month, 离职日.day)
            elif isinstance(离职日, str):
                日期匹配 = _re.search(r'(\d{4})[/-](\d{1,2})[/-](\d{1,2})', str(离职日))
                if 日期匹配:
                    from datetime import datetime as _dt
                    离职日期映射[姓名] = _dt(int(日期匹配.group(1)), int(日期匹配.group(2)), int(日期匹配.group(3)))
        wb_离职.close()

    增量更新大明细表(
        源文件路径=大明细表路径,
        输出路径=大明细更新路径,
        人员列表=人员列表,
        月费用表=月费用表,
        人员核算映射=人员核算映射,
        月份名列表=月份名列表,
        三个月=三个月,
        新离职人员=新离职人员,
        冲销数据=冲销数据,
        公司简称到编码=公司简称到编码,
        上账记录行列表=上账记录行列表,
        离职日期映射=离职日期映射,
        年份=年份,
        季度=季度,
        收盘价=收盘价,
    )

    报告进度('完成！', 100)

    结果['输出文件'] = {
        '正常计提EAS': 正常EAS路径,
        '冲销EAS': 冲销EAS路径,
        '母公司EAS': 母公司EAS路径,
        '季度工作簿': 工作簿路径,
        '大明细表': 大明细更新路径,
    }

    return 结果


# ============================================================
# 十一、预匹配接口（供GUI复核用）
# ============================================================

def 预匹配成本中心(输入文件夹, 年份, 季度):
    """
    执行Step 1读取 + 成本中心匹配，返回每人每月的匹配结果供用户复核。

    返回: {
        '匹配结果': [{姓名, 月份, 公司简称, 成本中心, 部门名称, 来源('薪酬表'/'固定补充')}, ...],
        '未匹配': [{姓名, 月份}, ...],
        '内部数据': {季参, 人员列表, 月度薪酬数据, ...}  # 供后续运行使用
    }
    """
    季参 = 校验季度输入结构(输入文件夹, 年份, 季度)
    月份名列表 = 季参['月份名列表']

    大明细表路径 = os.path.join(输入文件夹, 季参['大明细表文件名'])

    人员列表 = 读取人员参数(大明细表路径, 月份名列表[0])
    公司简称到编码, 公司全称到简称, 公司全称到编码, 公司编码到全称, 公司全称到税率 = 读取映射表(大明细表路径)

    # 从所有月薪酬表补充公司简称到编码，同时读取薪酬数据
    # 使用合并后的读取函数，每份薪酬表只打开一次
    月度薪酬数据 = {}
    月度薪酬数据_简单 = {}
    各月原始部门对照 = {}
    for 月份名 in 月份名列表:
        薪酬路径 = os.path.join(输入文件夹, 季参['薪酬文件名映射'][月份名])
        完整信息 = 读取薪酬表完整信息(薪酬路径)
        薪酬数据 = 完整信息['薪酬数据']
        公司简称到编码.update(完整信息['公司映射'])
        月度薪酬数据[月份名] = 薪酬数据
        月度薪酬数据_简单[月份名] = {姓名: 信息[0] for 姓名, 信息 in 薪酬数据.items()}
        各月原始部门对照[月份名] = 完整信息['部门对照']

    # 补充固定人员
    固定补充人员 = {
        '丁永红': ('广州公司', '可靠性与环境工程事业部', '可靠性与环境军工技术部'),
        '张军4':  ('广州公司', '可靠性与环境工程事业部', '可靠性与环境军工技术部'),
    }
    补充的 = set()
    for 月份名 in 月份名列表:
        for 姓名, 信息 in 固定补充人员.items():
            if 姓名 not in 月度薪酬数据[月份名]:
                月度薪酬数据[月份名][姓名] = 信息
                月度薪酬数据_简单[月份名][姓名] = 信息[0]
                补充的.add(姓名)

    # 从上账记录回补薪酬表中找不到的人
    上账记录行列表 = 读取上账记录(大明细表路径)
    上账最新 = {}
    上账费用性质 = {}
    for r in 上账记录行列表[2:]:
        姓名 = str(r[6]).strip() if r[6] else ''
        期权 = r[8] if r[8] else 0
        限制性 = r[9] if r[9] else 0
        if not 姓名 or (期权 <= 0 and 限制性 <= 0):
            continue
        公司 = str(r[2]).strip() if r[2] else ''
        成本中心 = str(r[3]).strip() if r[3] else ''
        部门 = str(r[4]).strip() if r[4] else ''
        费用性质 = str(r[10]).strip() if r[10] and str(r[10]).strip() != 'None' else ''
        if 公司:
            上账最新[姓名] = (公司, 成本中心, 部门 if 部门 and 部门 != 'None' else 成本中心)
            if 费用性质:
                上账费用性质[姓名] = 费用性质简称映射.get(费用性质, 费用性质)

    激励对象姓名 = {人['姓名'] for 人 in 人员列表 if 人['是否在职'] == '是'}
    上账回补的 = set()
    for 月份名 in 月份名列表:
        for 姓名 in 激励对象姓名:
            if 姓名 not in 月度薪酬数据[月份名] and 姓名 in 上账最新:
                月度薪酬数据[月份名][姓名] = 上账最新[姓名]
                月度薪酬数据_简单[月份名][姓名] = 上账最新[姓名][0]
                上账回补的.add(姓名)

    # 读取各月原始部门对照表
    # 检测编码变动（供GUI复核窗口展示）
    部门编码变动 = 检测部门对照变动(各月原始部门对照, 月份名列表)
    if 部门编码变动:
        print(f'  检测到 {len(部门编码变动)} 个部门的成本中心编码在季度内发生变化')

    # 默认：所有月份统一使用最新月的部门对照表（旧月份的编码可能已作废）
    月度部门对照 = 合并部门对照_用最新月(各月原始部门对照, 月份名列表)

    研发来源路径 = None
    if 季参['研发人员文件名']:
        研发来源路径 = os.path.join(输入文件夹, 季参['研发人员文件名'])
    研发人员映射 = 读取研发人员映射(研发来源路径) if 研发来源路径 else {}

    # 计算费用（用于判断哪些人有金额）
    三个月 = 季参['三个月']
    月费用表 = 计算全部人员月费用(人员列表, 三个月)

    # 构建匹配结果
    匹配结果 = []
    未匹配 = []

    for 人 in 人员列表:
        if 人['是否在职'] == '否':
            continue
        for i, 月份名 in enumerate(月份名列表):
            费用数据 = 月费用表.get((人['姓名'], 月份名))
            if not 费用数据:
                continue
            期权, 限制性, _, _ = 费用数据
            if 期权 == 0 and 限制性 == 0:
                continue

            薪酬信息 = 月度薪酬数据[月份名].get(人['姓名'])
            if 薪酬信息:
                公司简称, 成本中心, 部门名称 = 薪酬信息
                来源 = '固定补充' if 人['姓名'] in 补充的 else ('上账回补' if 人['姓名'] in 上账回补的 else '薪酬表')
                匹配结果.append({
                    '姓名': 人['姓名'], '月份': 月份名,
                    '公司简称': 公司简称, '成本中心': 成本中心, '部门名称': 部门名称,
                    '来源': 来源, '期权': 期权, '限制性': 限制性,
                })
            else:
                未匹配.append({'姓名': 人['姓名'], '月份': 月份名, '期权': 期权, '限制性': 限制性})

    return {
        '匹配结果': 匹配结果,
        '未匹配': 未匹配,
        '内部数据': {
            '季参': 季参, '人员列表': 人员列表,
            '月度薪酬数据': 月度薪酬数据, '月度薪酬数据_简单': 月度薪酬数据_简单,
            '公司简称到编码': 公司简称到编码, '公司全称到简称': 公司全称到简称,
            '公司全称到编码': 公司全称到编码, '公司编码到全称': 公司编码到全称,
            '公司全称到税率': 公司全称到税率,
            '大明细表路径': 大明细表路径,
            '月费用表': 月费用表,
            '月度部门对照': 月度部门对照, '研发人员映射': 研发人员映射,
            '上账费用性质': 上账费用性质, '上账记录行列表': 上账记录行列表,
            '输入文件夹': 输入文件夹,
            '部门编码变动': 部门编码变动, '各月原始部门对照': 各月原始部门对照,
        },
    }


def 运行季度计提_从预匹配(输出文件夹, 年份, 季度, 收盘价, 行权价, 授予价,
                         内部数据, 薪酬覆盖=None, 部门对照覆盖=None, 进度回调=None):
    """在临时目录使用预匹配数据生成，全部成功后发布正式文件。"""
    return 在临时目录生成并发布(
        输出文件夹,
        lambda 临时目录: _运行季度计提_从预匹配直接输出(
            str(临时目录), 年份, 季度, 收盘价, 行权价, 授予价,
            内部数据, 薪酬覆盖=薪酬覆盖, 部门对照覆盖=部门对照覆盖,
            进度回调=进度回调),
    )


def _运行季度计提_从预匹配直接输出(输出文件夹, 年份, 季度, 收盘价, 行权价, 授予价,
                              内部数据, 薪酬覆盖=None, 部门对照覆盖=None, 进度回调=None):
    """
    使用预匹配的数据（可能经过用户修改）运行后续步骤。
    直接复用内部数据，不重新读取文件，比运行季度计提()快得多。
    薪酬覆盖: {(姓名, 月份名): (公司简称, 成本中心, 部门名称)} — 用户修改过的条目
    部门对照覆盖: {(部门名称, 月份名): (费用性质, 核算项目列表)} — 用户在变动表中修改的条目
    """
    def 报告进度(描述, 百分比):
        if 进度回调:
            进度回调(描述, 百分比)
        print(f'[{百分比:3d}%] {描述}')

    os.makedirs(输出文件夹, exist_ok=True)
    结果 = {}

    # 解包内部数据
    季参 = 内部数据['季参']
    人员列表 = 内部数据['人员列表']
    月度薪酬数据 = 内部数据['月度薪酬数据']
    月度薪酬数据_简单 = 内部数据['月度薪酬数据_简单']
    公司简称到编码 = 内部数据['公司简称到编码']
    公司全称到编码 = 内部数据['公司全称到编码']
    公司编码到全称 = 内部数据['公司编码到全称']
    公司全称到税率 = 内部数据['公司全称到税率']
    大明细表路径 = 内部数据['大明细表路径']
    月费用表 = 内部数据['月费用表']
    月度部门对照 = 内部数据['月度部门对照']
    研发人员映射 = 内部数据['研发人员映射']
    上账费用性质 = 内部数据['上账费用性质']
    上账记录行列表 = 内部数据['上账记录行列表']
    输入文件夹 = 内部数据['输入文件夹']

    三个月 = 季参['三个月']
    月份名列表 = 季参['月份名列表']
    季末日 = 季参['季末日']
    会计期间 = 三个月[-1][1]

    结果['人员数'] = len(人员列表)
    结果['研发人员数'] = len(研发人员映射)

    # 应用用户修改的匹配结果
    if 薪酬覆盖:
        for (姓名, 月份名), 信息 in 薪酬覆盖.items():
            月度薪酬数据[月份名][姓名] = 信息
            月度薪酬数据_简单[月份名][姓名] = 信息[0]
        print(f'  已应用 {len(薪酬覆盖)} 条用户修改')

    # 应用用户修改的部门对照（成本中心编码变动覆盖）
    if 部门对照覆盖:
        已复制月份 = set()
        for (部门名称, 月份名), 对照值 in 部门对照覆盖.items():
            if 月份名 in 月度部门对照:
                # 首次修改某月时复制一份，避免修改共享的最新月映射
                if 月份名 not in 已复制月份:
                    月度部门对照[月份名] = dict(月度部门对照[月份名])
                    已复制月份.add(月份名)
                月度部门对照[月份名][部门名称] = 对照值
        print(f'  已应用 {len(部门对照覆盖)} 条部门对照覆盖')

    # ---- 确定新离职人员 ----
    报告进度('确定新离职人员...', 30)
    离职名单路径 = os.path.join(输入文件夹, 季参['离职名单文件名']) if 季参['离职名单文件名'] else None
    新离职人员 = 确定新离职人员(大明细表路径, 季参['上季度末月份名'], 月份名列表[0],
                              离职名单路径, 季末日)
    结果['新离职人数'] = len(新离职人员)
    if 新离职人员:
        print(f'  新离职人员({len(新离职人员)}人): {新离职人员}')
        新离职姓名集 = set(新离职人员)
        清零数 = 0
        for key in list(月费用表.keys()):
            if key[0] in 新离职姓名集:
                月费用表[key] = (0.0, 0.0, 0.0, 0.0)
                清零数 += 1
        print(f'  已将{len(新离职姓名集)}名新离职人员的月费用清零（共{清零数}条）')

    # ---- Step 3-5: 正常计提EAS凭证 ----
    报告进度('生成正常计提EAS凭证...', 35)
    借方汇总, 公司期权合计, 公司限制性合计, 未匹配人员, 人员核算映射 = 生成正常计提凭证(
        人员列表, 月费用表, 月度薪酬数据, 月度部门对照, 研发人员映射,
        公司简称到编码, 三个月, 月份名列表, 上账费用性质
    )
    结果['正常借方分组数'] = len(借方汇总)
    结果['正常涉及公司数'] = len(公司期权合计)
    结果['未匹配人员数'] = len(未匹配人员)

    正常EAS路径 = os.path.join(输出文件夹, f'EAS导入模板-各公司股份支付费用计提-{月份名列表[-1]}.xlsx')
    正常行数 = 输出正常计提EAS(正常EAS路径, 借方汇总, 公司期权合计, 公司限制性合计,
                              季末日, 会计期间, 季参['正常摘要'])
    结果['正常EAS行数'] = 正常行数

    # ---- Step 6: 离职冲销 ----
    报告进度('处理离职冲销...', 50)
    冲销数据 = 生成离职冲销数据(上账记录行列表, 新离职人员, 公司简称到编码)
    冲销借方, 冲销公司期权贷, 冲销公司限制性贷 = 生成冲销EAS借贷方(冲销数据)
    结果['冲销分组数'] = len(冲销借方)

    冲销EAS路径 = os.path.join(输出文件夹, f'EAS导入模版-冲回离职人员成本费用-{月份名列表[-1]}.xlsx')
    冲销行数 = 输出冲销EAS(冲销EAS路径, 冲销借方, 冲销公司期权贷, 冲销公司限制性贷,
                          季末日, 会计期间, 季参['冲销摘要'])
    结果['冲销EAS行数'] = 冲销行数

    # ---- Step 7: 母公司对子公司长投凭证 ----
    报告进度('生成母公司长投凭证...', 65)
    新离职人员授予日公司 = 确定离职人员授予日公司(大明细表路径, 月份名列表[0], 新离职人员, 公司全称到编码)
    月度公司归属 = 读取月度公司归属(大明细表路径, 月份名列表, 公司全称到编码)

    长投期权合计, 长投限制性合计 = 生成母公司长投凭证_v2(
        人员列表, 月费用表, 月度薪酬数据_简单, 公司简称到编码,
        月度公司归属, 三个月, 月份名列表,
        上账记录行列表, 新离职人员, 新离职人员授予日公司
    )

    被投编码映射 = 构建被投编码映射(set(公司简称到编码.values()))

    母公司EAS路径 = os.path.join(输出文件夹, f'EAS导入模板-母公司对子公司-{月份名列表[-1]}.xlsx')
    母公司行数 = 输出母公司长投EAS(母公司EAS路径, 长投期权合计, 长投限制性合计, 被投编码映射,
                                  公司编码到全称, 季末日, 会计期间, 季参['母公司摘要'])
    结果['母公司EAS行数'] = 母公司行数

    # ---- Step 8: 递延所得税 ----
    报告进度('计算递延所得税...', 80)
    递延所得税结果 = 计算递延所得税(
        人员列表, 收盘价, 行权价, 授予价,
        季参['累计月数'], 季参['累计天数'], 公司全称到税率
    )
    结果['递延所得税人数'] = len([r for r in 递延所得税结果 if r['期权递延资产'] != 0 or r['限制性递延资产'] != 0])

    # ---- 自检 ----
    报告进度('自检校验...', 88)
    自检结果 = 执行自检(
        人员列表=人员列表, 月费用表=月费用表, 月份名列表=月份名列表, 三个月=三个月,
        借方汇总=借方汇总, 公司期权合计=公司期权合计, 公司限制性合计=公司限制性合计,
        冲销借方=冲销借方, 冲销公司期权贷=冲销公司期权贷, 冲销公司限制性贷=冲销公司限制性贷,
        长投期权合计=长投期权合计, 长投限制性合计=长投限制性合计,
        新离职人员=新离职人员, 上账记录行列表=上账记录行列表,
        公司简称到编码=公司简称到编码, 未匹配人员=未匹配人员, 人员核算映射=人员核算映射,
    )
    结果['自检'] = 自检结果

    # ---- 输出季度工作簿 ----
    报告进度('输出季度工作簿...', 92)
    季度中文 = {1: 'Q1', 2: 'Q2', 3: 'Q3', 4: 'Q4'}
    工作簿路径 = os.path.join(输出文件夹, f'股份支付-{年份}{季度中文[季度]}.xlsx')
    输出季度工作簿(工作簿路径, 人员列表, 月费用表, 月份名列表, 递延所得税结果,
                  借方汇总, 公司期权合计, 公司限制性合计,
                  冲销借方, 冲销公司期权贷, 冲销公司限制性贷,
                  长投期权合计, 长投限制性合计,
                  公司编码到全称, 年份, 季度, 人员核算映射,
                  未匹配人员, 自检结果)

    # ---- 增量更新大明细表 ----
    报告进度('增量更新大明细表...', 96)
    大明细更新路径 = os.path.join(输出文件夹, f'股份支付费用分摊-{月份名列表[-1]}.xlsx')
    离职日期映射 = {}
    离职名单路径2 = os.path.join(输入文件夹, 季参['离职名单文件名']) if 季参['离职名单文件名'] else None
    if 离职名单路径2 and os.path.exists(离职名单路径2):
        wb_离职 = openpyxl.load_workbook(离职名单路径2, read_only=True, data_only=True)
        ws_离职 = wb_离职[wb_离职.sheetnames[0]]
        import re as _re
        for row in ws_离职.iter_rows(min_row=2, values_only=True):
            if not row[1]:
                continue
            姓名 = str(row[1]).strip()
            离职日 = row[4]
            if not 离职日:
                continue
            if hasattr(离职日, 'date'):
                离职日期映射[姓名] = 离职日
            elif isinstance(离职日, date):
                from datetime import datetime as _dt
                离职日期映射[姓名] = _dt(离职日.year, 离职日.month, 离职日.day)
            elif isinstance(离职日, str):
                日期匹配 = _re.search(r'(\d{4})[/-](\d{1,2})[/-](\d{1,2})', str(离职日))
                if 日期匹配:
                    from datetime import datetime as _dt
                    离职日期映射[姓名] = _dt(int(日期匹配.group(1)), int(日期匹配.group(2)), int(日期匹配.group(3)))
        wb_离职.close()

    增量更新大明细表(
        源文件路径=大明细表路径, 输出路径=大明细更新路径,
        人员列表=人员列表, 月费用表=月费用表, 人员核算映射=人员核算映射,
        月份名列表=月份名列表, 三个月=三个月, 新离职人员=新离职人员,
        冲销数据=冲销数据, 公司简称到编码=公司简称到编码,
        上账记录行列表=上账记录行列表, 离职日期映射=离职日期映射,
        年份=年份, 季度=季度, 收盘价=收盘价,
    )

    报告进度('完成！', 100)

    结果['输出文件'] = {
        '正常计提EAS': 正常EAS路径, '冲销EAS': 冲销EAS路径,
        '母公司EAS': 母公司EAS路径, '季度工作簿': 工作簿路径,
        '大明细表': 大明细更新路径,
    }

    return 结果


# ============================================================
# 直接运行入口（用于测试2025Q4）
# ============================================================

if __name__ == '__main__':
    import sys
    if hasattr(sys.stdout, 'reconfigure'):
        sys.stdout.reconfigure(encoding='utf-8')

    结果 = 运行季度计提(
        输入文件夹='input',
        输出文件夹='output',
        年份=2025,
        季度=4,
        收盘价=22.01,
        行权价=14.56,
        授予价=8.68,
    )

    print('\n' + '=' * 60)
    print('运行结果摘要:')
    print('=' * 60)
    for k, v in 结果.items():
        if k == '输出文件':
            print(f'\n输出文件:')
            for 名称, 路径 in v.items():
                print(f'  {名称}: {路径}')
        else:
            print(f'  {k}: {v}')
