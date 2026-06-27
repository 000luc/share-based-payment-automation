# -*- coding: utf-8 -*-
"""复核后的大明细表检查与重生成。"""
from collections import defaultdict
from copy import copy
from pathlib import Path
import calendar
import shutil
import tempfile

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Font, PatternFill

from core import (
    不生成凭证的公司, 科目映射, 科目映射_冲销,
    计算指定月份费用, 构建月度sheet标准费用公式,
    读取映射表, 构建被投编码映射,
    输出正常计提EAS, 输出冲销EAS, 输出母公司长投EAS,
)


def 季度月份(年份, 季度):
    首月 = (季度 - 1) * 3 + 1
    return [f'{年份}{月:02d}' for 月 in range(首月, 首月 + 3)]


def _金额(value):
    if isinstance(value, (int, float)):
        return round(float(value), 2)
    return 0.0


def 读取复核金额(文件路径, 年份, 季度):
    """读取目标季度的逐人逐月明细和上账金额。"""
    月份集 = set(季度月份(年份, 季度))
    wb公式 = openpyxl.load_workbook(文件路径, read_only=True, data_only=False)
    wb值 = openpyxl.load_workbook(文件路径, read_only=True, data_only=True)
    明细 = defaultdict(lambda: [0.0, 0.0])
    上账 = defaultdict(lambda: [0.0, 0.0])
    读取问题 = []

    ws公式 = wb公式['分摊明细累计']
    ws值 = wb值['分摊明细累计']
    公式行 = ws公式.iter_rows(min_row=4, values_only=True)
    值行 = ws值.iter_rows(min_row=4, values_only=True)
    for 行号, (row_f, row_v) in enumerate(zip(公式行, 值行), start=4):
        姓名, 归属期 = row_v[1], row_v[19]
        if not 姓名 or not hasattr(归属期, 'strftime'):
            continue
        月份 = 归属期.strftime('%Y%m')
        if 月份 not in 月份集:
            continue
        姓名 = str(姓名).strip()
        for 列索引, 列名 in ((16, 'Q'), (17, 'R')):
            if isinstance(row_f[列索引], str) and row_f[列索引].startswith('=') and row_v[列索引] is None:
                读取问题.append({
                    '类型': '无法读取金额', '位置': f'分摊明细累计!{列名}{行号}',
                    '姓名': 姓名, '月份': 月份,
                })
        明细[(月份, 姓名)][0] += _金额(row_v[16])
        明细[(月份, 姓名)][1] += _金额(row_v[17])

    for row in wb值['上账记录'].iter_rows(min_row=3, values_only=True):
        期间, 姓名 = row[0], row[6]
        if not 姓名 or not hasattr(期间, 'strftime'):
            continue
        月份 = 期间.strftime('%Y%m')
        if 月份 not in 月份集:
            continue
        key = (月份, str(姓名).strip())
        上账[key][0] += _金额(row[8])
        上账[key][1] += _金额(row[9])

    wb公式.close()
    wb值.close()
    return 明细, 上账, 读取问题


def 检查复核文件一致性(文件路径, 年份, 季度, 容差=0.01):
    明细, 上账, 问题 = 读取复核金额(文件路径, 年份, 季度)
    if not 问题:
        for 月份, 姓名 in sorted(set(明细) | set(上账)):
            mq, mr = 明细.get((月份, 姓名), (0.0, 0.0))
            pq, pr = 上账.get((月份, 姓名), (0.0, 0.0))
            mq, mr, pq, pr = [round(v, 2) for v in (mq, mr, pq, pr)]
            dq, dr = round(mq - pq, 2), round(mr - pr, 2)
            if abs(dq) > 容差 or abs(dr) > 容差:
                问题.append({
                    '姓名': 姓名, '月份': 月份,
                    '明细期权': mq, '上账期权': pq, '期权差额': dq,
                    '明细限制性': mr, '上账限制性': pr, '限制性差额': dr,
                })
    return {
        '通过': not 问题, '问题': 问题,
        '明细金额': dict(明细), '上账金额': dict(上账),
    }


def 计算复核调整(最终金额, 标准金额):
    调整 = {}
    for key in set(最终金额) | set(标准金额):
        最终期权, 最终限制性 = 最终金额.get(key, (0.0, 0.0))
        标准期权, 标准限制性 = 标准金额.get(key, (0.0, 0.0))
        调整[key] = (
            round(最终期权 - 标准期权, 2),
            round(最终限制性 - 标准限制性, 2),
        )
    return 调整


def 构建月度最终公式(总费用列, 行号, 调整列):
    标准计提 = 构建月度sheet标准费用公式(总费用列, 行号)[1:]
    标准 = f'IF($L{行号}="否",0,({标准计提}))'
    调整 = (
        f"SUMIFS('复核调整'!${调整列}:${调整列},"
        f"'复核调整'!$A:$A,TEXT($S$3,\"yyyymm\"),"
        f"'复核调整'!$B:$B,$B{行号})"
    )
    return f'=ROUND({标准}+{调整},2)'


def 读取月度标准金额(文件路径, 年份, 季度):
    wb公式 = openpyxl.load_workbook(文件路径, read_only=True, data_only=False)
    wb值 = openpyxl.load_workbook(文件路径, read_only=True, data_only=True)
    标准金额 = {}
    问题 = []
    for 月份 in 季度月份(年份, 季度):
        if 月份 not in wb值.sheetnames:
            问题.append({'类型': '缺少月度Sheet', '位置': 月份, '月份': 月份})
            continue
        ws值 = wb值[月份]
        ws公式 = wb公式[月份]
        值行 = ws值.iter_rows(min_row=4, min_col=1, max_col=20, values_only=True)
        公式行 = ws公式.iter_rows(min_row=4, min_col=1, max_col=20, values_only=True)
        for 行号, (row_v, row_f) in enumerate(zip(值行, 公式行), start=4):
            姓名 = row_v[1]
            if 姓名 is None:
                break
            姓名 = str(姓名).strip()
            状态 = row_v[11]
            总期权 = row_v[16]
            总限制性 = row_v[17]
            for 列号, 列名, value in ((17, 'Q', 总期权), (18, 'R', 总限制性)):
                公式值 = row_f[列号 - 1]
                if isinstance(公式值, str) and 公式值.startswith('=') and value is None:
                    问题.append({
                        '类型': '无法读取金额', '位置': f'{月份}!{列名}{行号}',
                        '姓名': 姓名, '月份': 月份,
                    })
            if 状态 == '否':
                标准金额[(月份, 姓名)] = (0.0, 0.0)
            else:
                年, 月 = int(月份[:4]), int(月份[4:])
                标准金额[(月份, 姓名)] = (
                    计算指定月份费用(_金额(总期权), 年, 月),
                    计算指定月份费用(_金额(总限制性), 年, 月),
                )
    wb公式.close()
    wb值.close()
    return 标准金额, 问题


def 写入复核调整sheet(wb, 最终金额, 标准金额):
    if '复核调整' in wb.sheetnames:
        del wb['复核调整']
    ws = wb.create_sheet('复核调整')
    表头 = [
        '月份', '姓名', '标准期权', '最终期权', '期权特殊调整',
        '标准限制性', '最终限制性', '限制性特殊调整', '说明',
    ]
    ws.append(表头)
    for cell in ws[1]:
        cell.font = Font(bold=True)
    黄色 = PatternFill('solid', fgColor='FFF2CC')
    调整金额 = 计算复核调整(最终金额, 标准金额)
    for key in sorted(set(最终金额) | set(标准金额)):
        月份, 姓名 = key
        标准期权, 标准限制性 = 标准金额.get(key, (0.0, 0.0))
        最终期权, 最终限制性 = 最终金额.get(key, (0.0, 0.0))
        期权调整, 限制性调整 = 调整金额[key]
        有调整 = abs(期权调整) > 0.01 or abs(限制性调整) > 0.01
        ws.append([
            月份, 姓名, 标准期权, 最终期权, 期权调整,
            标准限制性, 最终限制性, 限制性调整,
            '含特殊调整，最终金额与分摊明细累计及上账记录一致' if 有调整 else '',
        ])
        if 有调整:
            for cell in ws[ws.max_row]:
                cell.fill = copy(黄色)
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = f'A1:I{ws.max_row}'
    for col in ('C', 'D', 'E', 'F', 'G', 'H'):
        for cell in ws[col][1:]:
            cell.number_format = '#,##0.00;[Red]-#,##0.00'
    for col, width in {'A': 10, 'B': 12, 'C': 14, 'D': 14, 'E': 16,
                       'F': 16, 'G': 16, 'H': 18, 'I': 48}.items():
        ws.column_dimensions[col].width = width
    return 调整金额


def 更新月度sheet公式(wb, 月份列表, 调整金额):
    for 月份 in 月份列表:
        ws = wb[月份]
        for 行号 in range(4, ws.max_row + 1):
            姓名 = ws.cell(行号, 2).value
            if 姓名 is None:
                break
            姓名 = str(姓名).strip()
            ws.cell(行号, 19, 构建月度最终公式('Q', 行号, 'E'))
            ws.cell(行号, 20, 构建月度最终公式('R', 行号, 'H'))
            期权调整, 限制性调整 = 调整金额.get((月份, 姓名), (0.0, 0.0))
            if abs(期权调整) > 0.01 or abs(限制性调整) > 0.01:
                说明 = f'特殊调整：期权{期权调整:.2f}，限制性{限制性调整:.2f}；详见复核调整Sheet'
                ws.cell(行号, 19).comment = Comment(说明, '股份支付计提工具')
                ws.cell(行号, 20).comment = Comment(说明, '股份支付计提工具')


def 更新复核工作簿(复核文件, 输出文件, 年份, 季度):
    """检查通过后复制复核文件，并重建调整表和目标季度月度公式。"""
    检查 = 检查复核文件一致性(复核文件, 年份, 季度)
    if not 检查['通过']:
        return {'成功': False, '问题': 检查['问题']}
    标准金额, 标准问题 = 读取月度标准金额(复核文件, 年份, 季度)
    if 标准问题:
        return {'成功': False, '问题': 标准问题}

    输出文件 = Path(输出文件)
    输出文件.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(复核文件, 输出文件)
    wb = openpyxl.load_workbook(输出文件, data_only=False)
    调整金额 = 写入复核调整sheet(wb, 检查['明细金额'], 标准金额)
    更新月度sheet公式(wb, 季度月份(年份, 季度), 调整金额)
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = 'auto'
    wb.save(输出文件)
    wb.close()
    return {
        '成功': True, '问题': [], '输出文件': str(输出文件),
        '标准金额': 标准金额, '调整金额': 调整金额,
    }


def _公司编码(value, 公司简称到编码):
    text = str(value or '').strip()
    if text.isdigit():
        return text.zfill(3)
    return 公司简称到编码.get(text, '')


def _核算项目(row):
    result = []
    for k in range(4):
        idx = 11 + k * 3
        类型, 编码, 名称 = row[idx:idx + 3]
        if 类型 and str(类型).strip() not in ('', '0'):
            result.append((str(类型).strip(), str(编码 or '').strip(), str(名称 or '').strip()))
    return tuple(result)


def 读取目标季度上账记录(文件路径, 年份, 季度):
    月份集 = set(季度月份(年份, 季度))
    wb = openpyxl.load_workbook(文件路径, read_only=True, data_only=True)
    records = []
    for row in wb['上账记录'].iter_rows(min_row=3, max_col=23, values_only=True):
        日期 = row[0]
        if 日期 and hasattr(日期, 'strftime') and 日期.strftime('%Y%m') in 月份集:
            records.append(row)
    wb.close()
    return records


def 构建EAS汇总(记录, 公司简称到编码):
    正常借方 = defaultdict(float)
    正常期权 = defaultdict(float)
    正常限制性 = defaultdict(float)
    冲销借方 = defaultdict(float)
    冲销期权 = defaultdict(float)
    冲销限制性 = defaultdict(float)
    长投期权 = defaultdict(float)
    长投限制性 = defaultdict(float)
    问题 = []

    for row in 记录:
        公司 = _公司编码(row[2], 公司简称到编码)
        姓名 = str(row[6] or '').strip()
        费用性质 = str(row[10] or '').strip()
        期权, 限制性 = _金额(row[8]), _金额(row[9])
        核算 = _核算项目(row)
        if not 公司:
            问题.append({'类型': '公司无法映射', '姓名': 姓名, '公司': row[2]})
            continue

        if 公司 != '001':
            长投期权[公司] += 期权
            长投限制性[公司] += 限制性

        if 公司 in 不生成凭证的公司:
            continue

        if 期权 > 0 or 限制性 > 0:
            科目 = 科目映射.get(费用性质)
            if not 科目:
                问题.append({'类型': '未知费用性质', '姓名': 姓名, '费用性质': 费用性质})
                continue
            if 期权 > 0:
                正常借方[(公司, 科目[0], 科目[1], 核算)] += 期权
                正常期权[公司] += 期权
            if 限制性 > 0:
                正常借方[(公司, 科目[2], 科目[3], 核算)] += 限制性
                正常限制性[公司] += 限制性

        if 期权 < 0 or 限制性 < 0:
            科目 = 科目映射_冲销.get(费用性质)
            if not 科目:
                问题.append({'类型': '未知费用性质', '姓名': 姓名, '费用性质': 费用性质})
                continue
            if 期权 < 0:
                冲销借方[(公司, *科目['期权'], 核算)] += 期权
                冲销期权[公司] += -期权
            if 限制性 < 0:
                冲销借方[(公司, *科目['限制性'], 核算)] += 限制性
                冲销限制性[公司] += -限制性

    return {
        '正常借方': dict(正常借方), '正常期权': dict(正常期权),
        '正常限制性': dict(正常限制性), '冲销借方': dict(冲销借方),
        '冲销期权': dict(冲销期权), '冲销限制性': dict(冲销限制性),
        '长投期权': dict(长投期权), '长投限制性': dict(长投限制性),
        '问题': 问题,
    }


def 比较分公司金额(上账合计, eas合计, 模板, 容差=0.01):
    问题 = []
    for 公司 in sorted(set(上账合计) | set(eas合计)):
        上账期权, 上账限制性 = 上账合计.get(公司, (0.0, 0.0))
        eas期权, eas限制性 = eas合计.get(公司, (0.0, 0.0))
        values = [round(v, 2) for v in (上账期权, 上账限制性, eas期权, eas限制性)]
        上账期权, 上账限制性, eas期权, eas限制性 = values
        期权差额 = round(上账期权 - eas期权, 2)
        限制性差额 = round(上账限制性 - eas限制性, 2)
        if abs(期权差额) > 容差 or abs(限制性差额) > 容差:
            问题.append({
                '模板': 模板, '公司': 公司,
                '上账期权': 上账期权, 'EAS期权': eas期权, '期权差额': 期权差额,
                '上账限制性': 上账限制性, 'EAS限制性': eas限制性,
                '限制性差额': 限制性差额,
            })
    return 问题


def 格式化复核问题(问题):
    if 问题.get('类型') == '无法读取金额':
        return f"{问题.get('姓名', '')} {问题.get('月份', '')}：无法读取 {问题.get('位置', '')} 的公式结果"
    if 问题.get('模板') and '期权差额' in 问题:
        return (
            f"{问题['模板']} {问题.get('公司', '')}："
            f"期权 上账{问题.get('上账期权', 0):.2f} / EAS{问题.get('EAS期权', 0):.2f} / "
            f"差{问题.get('期权差额', 0):.2f}；"
            f"限制性 上账{问题.get('上账限制性', 0):.2f} / EAS{问题.get('EAS限制性', 0):.2f} / "
            f"差{问题.get('限制性差额', 0):.2f}"
        )
    if '期权差额' in 问题:
        return (
            f"{问题.get('姓名', 问题.get('公司', ''))} {问题.get('月份', '')}："
            f"期权 明细{问题.get('明细期权', 问题.get('上账期权', 0)):.2f} / "
            f"上账{问题.get('上账期权', 0):.2f} / 差{问题.get('期权差额', 0):.2f}；"
            f"限制性 明细{问题.get('明细限制性', 问题.get('上账限制性', 0)):.2f} / "
            f"上账{问题.get('上账限制性', 0):.2f} / 差{问题.get('限制性差额', 0):.2f}"
        )
    return '；'.join(f'{key}={value}' for key, value in 问题.items())


def _读取普通或冲销EAS分公司金额(文件路径):
    wb = openpyxl.load_workbook(文件路径, read_only=True, data_only=True)
    result = defaultdict(lambda: [0.0, 0.0])
    for row in wb.active.iter_rows(min_row=2, values_only=True):
        公司, 科目, 方向, 金额 = str(row[0] or '').zfill(3), row[8], row[12], _金额(row[13])
        if 方向 != 0:
            continue
        if 科目 == '4002.99.01.02.01':
            result[公司][0] += 金额
        elif 科目 == '4002.99.01.01.01':
            result[公司][1] += 金额
    wb.close()
    return {key: tuple(value) for key, value in result.items()}


def _读取长投EAS分公司金额(文件路径, 被投编码映射):
    编码到公司 = {value: key for key, value in 被投编码映射.items()}
    wb = openpyxl.load_workbook(文件路径, read_only=True, data_only=True)
    result = defaultdict(lambda: [0.0, 0.0])
    for row in wb.active.iter_rows(min_row=2, values_only=True):
        科目, 方向, 金额 = row[8], row[12], _金额(row[13])
        if 方向 != 1 or 科目 not in ('1511.01.02.01', '1511.01.02.02'):
            continue
        公司 = 编码到公司.get(str(row[35] or '').strip())
        if not 公司:
            continue
        if 科目 == '1511.01.02.02':
            result[公司][0] += 金额
        else:
            result[公司][1] += 金额
    wb.close()
    return {key: tuple(value) for key, value in result.items()}


def _预期分公司合计(汇总, 类型):
    if 类型 == '正常':
        keys = set(汇总['正常期权']) | set(汇总['正常限制性'])
        return {k: (汇总['正常期权'].get(k, 0.0), 汇总['正常限制性'].get(k, 0.0)) for k in keys}
    if 类型 == '冲销':
        keys = set(汇总['冲销期权']) | set(汇总['冲销限制性'])
        return {k: (-汇总['冲销期权'].get(k, 0.0), -汇总['冲销限制性'].get(k, 0.0)) for k in keys}
    keys = set(汇总['长投期权']) | set(汇总['长投限制性'])
    return {k: (汇总['长投期权'].get(k, 0.0), 汇总['长投限制性'].get(k, 0.0)) for k in keys}


def 从复核文件重生成(复核文件, 输出文件夹, 年份, 季度, 进度回调=None):
    """复核通过后原子化生成大明细表副本和三类EAS模板。"""
    def 报告(text, percent):
        if 进度回调:
            进度回调(text, percent)

    检查 = 检查复核文件一致性(复核文件, 年份, 季度)
    if not 检查['通过']:
        return {'成功': False, '问题': 检查['问题'], '输出文件': {}}

    输出目录 = Path(输出文件夹)
    输出目录.mkdir(parents=True, exist_ok=True)
    临时目录 = Path(tempfile.mkdtemp(prefix='.review-regeneration-', dir=输出目录))
    季末月份 = 季度月份(年份, 季度)[-1]
    月 = int(季末月份[4:])
    季末日 = __import__('datetime').date(年份, 月, calendar.monthrange(年份, 月)[1])
    会计期间 = f'{年份}-{月:02d}'
    文件名 = {
        '大明细表': f'股份支付费用分摊-{季末月份}-复核后重生成.xlsx',
        '正常计提EAS': f'EAS导入模板-各公司股份支付费用计提-{季末月份}-复核后.xlsx',
        '冲销EAS': f'EAS导入模版-冲回离职人员成本费用-{季末月份}-复核后.xlsx',
        '母公司EAS': f'EAS导入模板-母公司对子公司-{季末月份}-复核后.xlsx',
    }
    临时路径 = {key: 临时目录 / name for key, name in 文件名.items()}
    try:
        报告('检查通过，更新月度Sheet公式', 20)
        更新结果 = 更新复核工作簿(复核文件, 临时路径['大明细表'], 年份, 季度)
        if not 更新结果['成功']:
            return {'成功': False, '问题': 更新结果['问题'], '输出文件': {}}

        公司简称到编码, _, _, 公司编码到全称, _ = 读取映射表(复核文件)
        记录 = 读取目标季度上账记录(复核文件, 年份, 季度)
        汇总 = 构建EAS汇总(记录, 公司简称到编码)
        if 汇总['问题']:
            return {'成功': False, '问题': 汇总['问题'], '输出文件': {}}

        报告('生成三类EAS模板', 55)
        输出正常计提EAS(
            临时路径['正常计提EAS'], 汇总['正常借方'], 汇总['正常期权'],
            汇总['正常限制性'], 季末日, 会计期间, f'{年份}年{月}月股份支付费用计提')
        输出冲销EAS(
            临时路径['冲销EAS'], 汇总['冲销借方'], 汇总['冲销期权'],
            汇总['冲销限制性'], 季末日, 会计期间, f'{年份}年{月}月离职人员股份支付费用冲回')
        被投编码映射 = 构建被投编码映射(set(公司简称到编码.values()))
        输出母公司长投EAS(
            临时路径['母公司EAS'], 汇总['长投期权'], 汇总['长投限制性'],
            被投编码映射, 公司编码到全称, 季末日, 会计期间,
            f'{年份}年{月}月母公司对子公司股份支付长期股权投资')

        报告('按分公司复核导入模板', 80)
        验证问题 = []
        验证问题 += 比较分公司金额(
            _预期分公司合计(汇总, '正常'),
            _读取普通或冲销EAS分公司金额(临时路径['正常计提EAS']), '正常模板')
        验证问题 += 比较分公司金额(
            _预期分公司合计(汇总, '冲销'),
            _读取普通或冲销EAS分公司金额(临时路径['冲销EAS']), '冲销模板')
        验证问题 += 比较分公司金额(
            _预期分公司合计(汇总, '长投'),
            _读取长投EAS分公司金额(临时路径['母公司EAS'], 被投编码映射), '母公司长投模板')
        if 验证问题:
            return {'成功': False, '问题': 验证问题, '输出文件': {}}

        正式路径 = {}
        for key, name in 文件名.items():
            target = 输出目录 / name
            临时路径[key].replace(target)
            正式路径[key] = str(target)
        报告('复核后重新生成完成', 100)
        return {'成功': True, '问题': [], '输出文件': 正式路径, '分公司复核': '全部一致'}
    finally:
        shutil.rmtree(临时目录, ignore_errors=True)
