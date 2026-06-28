# -*- coding: utf-8 -*-
"""
增量更新大明细表模块。
复制原始大明细表，增量追加本季度数据（月度sheet、上账记录、分摊明细累计等）。
"""
from copy import copy as _copy
from collections import defaultdict


def 补填历史离职日期(ws_上账, 最后一行, 离职姓名集, 离职日期映射):
    """为离职人员已有的正数上账记录补填离职日期，不覆盖原值。"""
    补填数 = 0
    for 行号 in range(3, 最后一行 + 1):
        姓名值 = ws_上账.cell(row=行号, column=7).value
        姓名 = str(姓名值).strip() if 姓名值 else ''
        if 姓名 not in 离职姓名集:
            continue
        if ws_上账.cell(row=行号, column=8).value:
            continue
        期权 = ws_上账.cell(row=行号, column=9).value or 0
        限制性 = ws_上账.cell(row=行号, column=10).value or 0
        if not ((isinstance(期权, (int, float)) and 期权 > 0)
                or (isinstance(限制性, (int, float)) and 限制性 > 0)):
            continue
        离职日 = 离职日期映射.get(姓名)
        if not 离职日:
            continue
        单元格 = ws_上账.cell(row=行号, column=8, value=离职日)
        单元格.number_format = 'mm-dd-yy'
        补填数 += 1
    return 补填数


def _复制格式(源cell, 目标cell):
    """从源cell复制字体/填充/边框/对齐/数字格式到目标cell"""
    if 源cell.has_style:
        目标cell.font = _copy(源cell.font)
        目标cell.fill = _copy(源cell.fill)
        目标cell.border = _copy(源cell.border)
        目标cell.alignment = _copy(源cell.alignment)
        目标cell.number_format = 源cell.number_format
        目标cell.protection = _copy(源cell.protection)


def 验证大明细表一致性(文件路径, 月份名列表, 人员列表, 月费用表, 离职姓名集):
    """保存后重新打开文件，验证各表合计一致性。"""
    import calendar as _cal
    问题 = []
    wb = openpyxl.load_workbook(文件路径)
    ws_上账 = wb['上账记录']
    ws_明细 = wb['分摊明细累计']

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

    for m in 月份名列表:
        明细期权 = 0.0; 明细限制性 = 0.0; 明细行数 = 0
        for r in range(4, ws_明细.max_row + 1):
            归属期 = ws_明细.cell(row=r, column=20).value
            if not 归属期 or not hasattr(归属期, 'strftime'):
                continue
            if 归属期.strftime('%Y%m') != m:
                continue
            明细行数 += 1
            q = ws_明细.cell(row=r, column=17).value
            r18 = ws_明细.cell(row=r, column=18).value
            if isinstance(q, (int, float)):
                明细期权 += q
                明细限制性 += (r18 if isinstance(r18, (int, float)) else 0)

        上账 = 上账月合计.get(m, [0, 0, 0])
        if m != 月份名列表[-1]:
            期权差 = round(上账[0] - 明细期权, 2)
            限制性差 = round(上账[1] - 明细限制性, 2)
            if abs(期权差) > 0.01 or abs(限制性差) > 0.01:
                问题.append(f'{m} 上账vs明细不一致: 期权差{期权差}, 限制性差{限制性差}')
        if 明细行数 != len(人员列表):
            问题.append(f'{m} 分摊明细行数{明细行数} ≠ 人员数{len(人员列表)}')

    # 月度sheet离职人数检查
    for m in 月份名列表:
        if m not in wb.sheetnames:
            问题.append(f'月度sheet {m} 不存在')
            continue
        ws_月 = wb[m]
        月度否数 = sum(1 for r in range(4, ws_月.max_row + 1)
                     if ws_月.cell(row=r, column=2).value is not None
                     and str(ws_月.cell(row=r, column=12).value) == '否')

        明细否数 = 0
        for r in range(4, ws_明细.max_row + 1):
            归属期 = ws_明细.cell(row=r, column=20).value
            if 归属期 and hasattr(归属期, 'strftime') and 归属期.strftime('%Y%m') == m:
                if str(ws_明细.cell(row=r, column=9).value) == '否':
                    明细否数 += 1
        if 月度否数 != 明细否数:
            问题.append(f'{m} 月度sheet离职{月度否数}人 ≠ 分摊明细{明细否数}人')

    wb.close()
    return 问题


# 注意：_追加累计sheet月份列、_追加分公司汇总核对列、_追加分性质汇总核对列、
# _追加分对象汇总核对列 函数因代码量太大（约600行）且与原始core.py完全一致，
# 暂保留在原core.py中。模块拆分完成后从原文件迁移。
