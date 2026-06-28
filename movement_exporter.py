# -*- coding: utf-8 -*-
"""跨月变动人员数据整理与Excel导出。"""

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill


明细字段 = ('姓名', '月份', '公司简称', '成本中心', '部门名称', '来源', '期权', '限制性')


def _文本集合(条目, 字段):
    return sorted({str(记录.get(字段, '') or '') for 记录 in 条目})


def 整理跨月变动(匹配结果, 变动人员):
    """筛选跨月变动人员，返回稳定排序的明细和人员汇总。"""
    分组 = {}
    for 记录 in 匹配结果:
        姓名 = 记录.get('姓名')
        if 姓名 in 变动人员:
            分组.setdefault(姓名, []).append(记录)

    明细 = []
    汇总 = []
    for 姓名 in sorted(分组):
        条目 = sorted(分组[姓名], key=lambda 记录: str(记录.get('月份', '')))
        公司 = _文本集合(条目, '公司简称')
        成本中心 = _文本集合(条目, '成本中心')
        部门 = _文本集合(条目, '部门名称')

        维度 = []
        if len(公司) > 1:
            维度.append(f'公司变化({"→".join(公司)})')
        if len(成本中心) > 1:
            维度.append('成本中心变化')
        if len(部门) > 1:
            维度.append('部门变化')

        for 记录 in 条目:
            明细.append({字段: 记录.get(字段) for 字段 in 明细字段} | {
                '变动说明': '、'.join(维度),
                '公司是否变化': len(公司) > 1,
                '成本中心是否变化': len(成本中心) > 1,
            })

        汇总.append({
            '姓名': 姓名,
            '涉及月份数': len(条目),
            '变动维度': f'{len(维度)}个维度',
            '公司变化': '→'.join(公司) if len(公司) > 1 else '',
            '成本中心变化': '、'.join(成本中心) if len(成本中心) > 1 else '',
            '部门变化': '、'.join(部门) if len(部门) > 1 else '',
            '明细': '; '.join(
                f'{记录.get("月份", "")}: '
                f'{记录.get("公司简称", "")}/{记录.get("成本中心", "")}/{记录.get("部门名称", "")}'
                for 记录 in 条目
            ),
        })
    return 明细, 汇总


def _设置表头(ws):
    for cell in ws[1]:
        cell.font = Font(bold=True)


def 导出跨月变动(文件路径, 匹配结果, 变动人员):
    """生成跨月变动明细工作簿并返回输出路径。"""
    明细, 汇总 = 整理跨月变动(匹配结果, 变动人员)
    if not 明细:
        raise ValueError('没有跨月变动人员数据')

    输出路径 = Path(文件路径)
    wb = Workbook()
    ws = wb.active
    ws.title = '跨月变动明细'
    ws.append(['姓名', '月份', '公司', '成本中心', '部门', '来源', '期权', '限制性', '变动说明'])
    _设置表头(ws)

    黄色填充 = PatternFill(start_color='FFFFCC', end_color='FFFFCC', fill_type='solid')
    绿色填充 = PatternFill(start_color='CCFFCC', end_color='CCFFCC', fill_type='solid')
    for 记录 in 明细:
        ws.append([
            记录['姓名'], 记录['月份'], 记录['公司简称'], 记录['成本中心'],
            记录['部门名称'], 记录['来源'], 记录['期权'], 记录['限制性'],
            记录['变动说明'],
        ])
        行号 = ws.max_row
        if 记录['公司是否变化']:
            for cell in ws[行号]:
                cell.fill = 黄色填充
        if 记录['成本中心是否变化']:
            ws.cell(row=行号, column=4).fill = 绿色填充

    for 列, 宽度 in zip('ABCDEFGHI', (10, 10, 12, 25, 28, 10, 12, 12, 35)):
        ws.column_dimensions[列].width = 宽度

    ws2 = wb.create_sheet('变动人员汇总')
    汇总字段 = ('姓名', '涉及月份数', '变动维度', '公司变化', '成本中心变化', '部门变化', '明细')
    ws2.append(list(汇总字段))
    _设置表头(ws2)
    for 记录 in 汇总:
        ws2.append([记录[字段] for 字段 in 汇总字段])
    for 列, 宽度 in zip('ABCDEFG', (10, 12, 12, 20, 25, 28, 60)):
        ws2.column_dimensions[列].width = 宽度

    wb.save(输出路径)
    wb.close()
    return 输出路径
