# -*- coding: utf-8 -*-
"""股份支付费用、归属期、递延所得税和离职确认计算。"""

import calendar
import os
import re
from collections import defaultdict
from datetime import date, timedelta

import openpyxl

from .config_loader import (
    D1, D2, D3, 授予日, 第一期归属日, 第二期归属日, 第三期归属日,
    比例1, 比例2, 比例3, 等待期月数,
)

def 计算总费用(数量, 公允价值, 离职率, 系数2024, 系数2025, 系数2026, 是否在职='是'):
    """
    计算某人期权或限制性股票的总费用。
    总费用 = Σ(数量 × 系数 × (1-离职率) × 公允价值 × 比例)，三期分别round后再加
    """
    if 是否在职 == '否':
        return 0.0
    第一期 = round(数量 * 系数2024 * (1 - 离职率) * 公允价值 * 比例1, 2)
    第二期 = round(数量 * 系数2025 * (1 - 离职率) * 公允价值 * 比例2, 2)
    第三期 = round(数量 * 系数2026 * (1 - 离职率) * 公允价值 * 比例3, 2)
    return 第一期 + 第二期 + 第三期


def 计算月费用(总费用, 月天数):
    """
    根据总费用和当月天数，计算当月应计提金额。
    月费用 = (ROUND(总费用×33%/D1, 2) + ROUND(总费用×33%/D2, 2) + ROUND(总费用×34%/D3, 2)) × 当月天数
    """
    if 总费用 == 0:
        return 0.0
    日费率1 = round(总费用 * 比例1 / D1, 2)
    日费率2 = round(总费用 * 比例2 / D2, 2)
    日费率3 = round(总费用 * 比例3 / D3, 2)
    return (日费率1 + 日费率2 + 日费率3) * 月天数


def 计算累计费用(总费用, 截止日期):
    """按归属期规则计算截至指定日期累计应确认的费用。"""
    if 总费用 == 0 or 截止日期 < 授予日:
        return 0.0

    第一期总额 = round(总费用 * 比例1, 2)
    第二期总额 = round(总费用 * 比例2, 2)
    第三期总额 = round(总费用 - 第一期总额 - 第二期总额, 2)
    累计 = 0.0

    for 比例, 天数, 归属日, 本期总额 in [
        (比例1, D1, 第一期归属日, 第一期总额),
        (比例2, D2, 第二期归属日, 第二期总额),
        (比例3, D3, 第三期归属日, 第三期总额),
    ]:
        归属前月末 = 归属日.replace(day=1) - timedelta(days=1)
        if 截止日期 >= 归属前月末:
            累计 += 本期总额
        else:
            已计提天数 = max(0, (截止日期 - 授予日).days)
            累计 += round(总费用 * 比例 / 天数, 2) * 已计提天数

    return round(累计, 2)


def 计算指定月份费用(总费用, 年, 月):
    """计算指定自然月费用；归属前最后一个月自动补齐本期尾差。"""
    月末 = date(年, 月, calendar.monthrange(年, 月)[1])
    上月末 = 月末.replace(day=1) - timedelta(days=1)
    return round(计算累计费用(总费用, 月末) - 计算累计费用(总费用, 上月末), 2)


def 构建分摊明细月费用公式(总费用列, 行号):
    """生成“分摊明细累计”普通人员Q/R列的按归属期计提公式。"""
    c = 总费用列.upper()
    r = 行号
    一期 = (
        f'IF(EOMONTH(T{r},0)<$AK$2,IF(EOMONTH(T{r},0)=EOMONTH($AK$2,-1),'
        f'ROUND(${c}{r}*33%,2)-ROUND(${c}{r}*33%/($AK$2-$AJ$2),2)*(EOMONTH(T{r},-1)-$AJ$2),'
        f'ROUND(${c}{r}*33%/($AK$2-$AJ$2),2)*IF(ROW()=3,DAY(EOMONTH(T{r},0))-1,'
        f'DAY(EOMONTH(T{r},0)))),0)'
    )
    二期 = (
        f'IF(EOMONTH(T{r},0)<$AL$2,IF(EOMONTH(T{r},0)=EOMONTH($AL$2,-1),'
        f'ROUND(${c}{r}*33%,2)-ROUND(${c}{r}*33%/($AL$2-$AJ$2),2)*(EOMONTH(T{r},-1)-$AJ$2),'
        f'ROUND(${c}{r}*33%/($AL$2-$AJ$2),2)*IF(ROW()=3,DAY(EOMONTH(T{r},0))-1,'
        f'DAY(EOMONTH(T{r},0)))),0)'
    )
    三期 = (
        f'IF(EOMONTH(T{r},0)<$AM$2,IF(EOMONTH(T{r},0)=EOMONTH($AM$2,-1),'
        f'${c}{r}-ROUND(${c}{r}*33%,2)-ROUND(${c}{r}*33%,2)-'
        f'ROUND(${c}{r}*34%/($AM$2-$AJ$2),2)*(EOMONTH(T{r},-1)-$AJ$2),'
        f'ROUND(${c}{r}*34%/($AM$2-$AJ$2),2)*IF(ROW()=3,DAY(EOMONTH(T{r},0))-1,'
        f'DAY(EOMONTH(T{r},0)))),0)'
    )
    return f'=ROUND({一期}+{二期}+{三期},2)'


def 构建月度sheet标准费用公式(总费用列, 行号):
    """生成月度sheet普通人员S/T列的按归属期标准计提公式。"""
    c = 总费用列.upper()
    r = 行号
    一期 = (
        f'IF(EOMONTH($S$3,0)<$AM$3,IF(EOMONTH($S$3,0)=EOMONTH($AM$3,-1),'
        f'ROUND(${c}{r}*33%,2)-ROUND(${c}{r}*33%/($AM$3-$AL$3),2)*(EOMONTH($S$3,-1)-$AL$3),'
        f'ROUND(${c}{r}*33%/($AM$3-$AL$3),2)*DAY(EOMONTH($S$3,0))),0)'
    )
    二期 = (
        f'IF(EOMONTH($S$3,0)<$AN$3,IF(EOMONTH($S$3,0)=EOMONTH($AN$3,-1),'
        f'ROUND(${c}{r}*33%,2)-ROUND(${c}{r}*33%/($AN$3-$AL$3),2)*(EOMONTH($S$3,-1)-$AL$3),'
        f'ROUND(${c}{r}*33%/($AN$3-$AL$3),2)*DAY(EOMONTH($S$3,0))),0)'
    )
    三期 = (
        f'IF(EOMONTH($S$3,0)<$AO$3,IF(EOMONTH($S$3,0)=EOMONTH($AO$3,-1),'
        f'${c}{r}-ROUND(${c}{r}*33%,2)-ROUND(${c}{r}*33%,2)-'
        f'ROUND(${c}{r}*34%/($AO$3-$AL$3),2)*(EOMONTH($S$3,-1)-$AL$3),'
        f'ROUND(${c}{r}*34%/($AO$3-$AL$3),2)*DAY(EOMONTH($S$3,0))),0)'
    )
    return f'=ROUND({一期}+{二期}+{三期},2)'


def 更新月度sheet标准公式(ws):
    """将月度sheet所有人员的S/T列统一改为最新归属期计提公式。"""
    for r in range(4, ws.max_row + 1):
        if ws.cell(row=r, column=2).value is None:
            break
        ws.cell(row=r, column=19, value=构建月度sheet标准费用公式('Q', r))
        ws.cell(row=r, column=20, value=构建月度sheet标准费用公式('R', r))


def 计算日费率(总费用):
    """计算每日费率（三期加总），用于递延所得税的累计费用计算"""
    if 总费用 == 0:
        return 0.0
    return round(总费用 * 比例1 / D1, 2) + round(总费用 * 比例2 / D2, 2) + round(总费用 * 比例3 / D3, 2)


def 计算全部人员月费用(人员列表, 三个月):
    """
    逐人逐月计算期权和限制性股票费用。
    返回: {(姓名, 月份名): (期权金额, 限制性金额, 期权总费用, 限制性总费用)}
    """
    月费用表 = {}
    for 人 in 人员列表:
        期权总 = 计算总费用(
            人['期权数量'], 人['期权公允价值'], 人['离职率'],
            人['系数2024'], 人['系数2025'], 人['系数2026'], 人['是否在职']
        )
        限制性总 = 计算总费用(
            人['限制性数量'], 人['限制性公允价值'], 人['离职率'],
            人['系数2024'], 人['系数2025'], 人['系数2026'], 人['是否在职']
        )

        for 年, 月 in 三个月:
            月份名 = f'{年}{月:02d}'
            期权金额 = 计算指定月份费用(期权总, 年, 月)
            限制性金额 = 计算指定月份费用(限制性总, 年, 月)
            月费用表[(人['姓名'], 月份名)] = (期权金额, 限制性金额, 期权总, 限制性总)

    return 月费用表


def 确定新离职人员(大明细表路径, 上季度末月份名, 首月sheet名, 离职名单路径=None, 季末日=None):
    """
    确定本季度新离职人员。
    方式1（大明细表有本季度sheet）：对比上季度末和本季度初的在职状态
    方式2（大明细表没有本季度sheet）：从离职名单文件取上季度末之后的离职人员
    返回: 新离职姓名集合
    """
    wb = openpyxl.load_workbook(大明细表路径, read_only=True, data_only=True)

    if 首月sheet名 in wb.sheetnames:
        # 方式1：大明细表有本季度sheet
        上季度末在职 = set()
        # 找上季度末sheet（可能是上季度末月份名，也可能是最新的6位数字sheet）
        if 上季度末月份名 in wb.sheetnames:
            目标sheet = 上季度末月份名
        else:
            月度sheets = sorted([s for s in wb.sheetnames if len(s) == 6 and s.isdigit()])
            目标sheet = 月度sheets[-1] if 月度sheets else None

        if 目标sheet:
            for row in wb[目标sheet].iter_rows(min_row=4, values_only=True):
                if row[0] is None or not isinstance(row[0], (int, float)):
                    break
                if row[11] == '是':
                    上季度末在职.add(str(row[1]).strip())

        新离职 = set()
        for row in wb[首月sheet名].iter_rows(min_row=4, values_only=True):
            if row[0] is None or not isinstance(row[0], (int, float)):
                break
            姓名 = str(row[1]).strip()
            if row[11] == '否' and 姓名 in 上季度末在职:
                新离职.add(姓名)
    else:
        # 方式2：从离职名单文件判断
        # 上季度末在职人员
        月度sheets = sorted([s for s in wb.sheetnames if len(s) == 6 and s.isdigit()])
        最新sheet = 月度sheets[-1] if 月度sheets else None
        上季度末在职 = set()
        if 最新sheet:
            for row in wb[最新sheet].iter_rows(min_row=4, values_only=True):
                if row[0] is None or not isinstance(row[0], (int, float)):
                    break
                if row[11] == '是':
                    上季度末在职.add(str(row[1]).strip())

        新离职 = set()
        if 离职名单路径 and os.path.exists(离职名单路径):
            from datetime import datetime
            wb2 = openpyxl.load_workbook(离职名单路径, read_only=True, data_only=True)
            ws2 = wb2[wb2.sheetnames[0]]
            # 上季度末日期
            上季末年 = int(上季度末月份名[:4])
            上季末月 = int(上季度末月份名[4:])
            上季末日 = date(上季末年, 上季末月, calendar.monthrange(上季末年, 上季末月)[1])

            for row in ws2.iter_rows(min_row=2, values_only=True):
                if not row[1]:
                    continue
                姓名 = str(row[1]).strip()
                离职日期 = row[4]
                if not 离职日期:
                    continue
                # 兼容datetime对象和文本格式的日期
                if hasattr(离职日期, 'date'):
                    离职date = 离职日期.date()
                elif isinstance(离职日期, date):
                    离职date = 离职日期
                elif isinstance(离职日期, str):
                    # 尝试从文本中提取日期，如"暂定2025/12/26"、"2025-11-07"等
                    import re
                    日期匹配 = re.search(r'(\d{4})[/-](\d{1,2})[/-](\d{1,2})', str(离职日期))
                    if 日期匹配:
                        离职date = date(int(日期匹配.group(1)), int(日期匹配.group(2)), int(日期匹配.group(3)))
                    else:
                        continue
                else:
                    continue
                # 离职日期在上季度末之后且在本季度末之前（或季末日）
                if 离职date > 上季末日 and 姓名 in 上季度末在职:
                    if 季末日 is None or 离职date <= 季末日:
                        新离职.add(姓名)
            wb2.close()
            print(f'  从离职名单确定本季度新离职: {新离职}')

    wb.close()
    return 新离职


def 确定离职人员授予日公司(大明细表路径, 首月sheet名, 新离职人员, 公司全称到编码):
    """
    确定每个新离职人员的授予日归属公司编码。
    返回: {姓名: 授予日公司编码}
    """
    wb = openpyxl.load_workbook(大明细表路径, read_only=True, data_only=True)
    # 如果首月sheet不存在，用最新的月度sheet
    if 首月sheet名 not in wb.sheetnames:
        月度sheets = sorted([s for s in wb.sheetnames if len(s) == 6 and s.isdigit()])
        首月sheet名 = 月度sheets[-1] if 月度sheets else 首月sheet名
    离职人员公司 = {}
    for row in wb[首月sheet名].iter_rows(min_row=4, values_only=True):
        if row[0] is None or not isinstance(row[0], (int, float)):
            break
        姓名 = str(row[1]).strip()
        if 姓名 in 新离职人员:
            授予日公司 = str(row[3]).strip() if row[3] else ''
            离职人员公司[姓名] = 公司全称到编码.get(授予日公司, '')
    wb.close()
    return 离职人员公司


def 计算递延所得税(人员列表, 收盘价, 行权价, 授予价, 累计月数, 累计天数, 公司全称到税率):
    """
    逐人计算期权和限制性股票的递延所得税。
    返回: 递延所得税列表 [{姓名, 公司, 各项递延所得税数据}, ...]
    """
    结果列表 = []

    for 人 in 人员列表:
        公司 = 人['授予日归属公司']
        税率 = 公司全称到税率.get(公司, 0.15)

        if 人['是否在职'] == '否':
            # 离职人员递延所得税全为0
            结果列表.append({
                '序号': 人['序号'], '姓名': 人['姓名'], '公司': 公司, '税率': 税率,
                '期权预计': 0, '期权归属': 0, '期权递延资产': 0,
                '期权计入损益': 0, '期权计入权益': 0,
                '限制性预计': 0, '限制性归属': 0, '限制性递延资产': 0,
                '限制性计入损益': 0, '限制性计入权益': 0,
                '累计期权': 0, '累计限制性': 0,
            })
            continue

        # --- 期权 ---
        期权预计 = 人['期权数量'] * max(收盘价 - 行权价, 0) * (1 - 人['离职率'])

        # 归属（按tranche计算，33%/33%/34%，累计月数/等待期月数，乘以系数）
        期权归属 = (
            round(期权预计 * 比例1, 2) * 人['系数2024'] * min(1, 累计月数 / 等待期月数[0])
            + round(期权预计 * 比例2, 2) * 人['系数2025'] * min(1, 累计月数 / 等待期月数[1])
            + round(期权预计 * 比例3, 2) * 人['系数2026'] * min(1, 累计月数 / 等待期月数[2])
        )

        期权递延资产 = round(期权归属, 2) * 税率

        # 累计已确认成本费用
        期权总费用 = 计算总费用(
            人['期权数量'], 人['期权公允价值'], 人['离职率'],
            人['系数2024'], 人['系数2025'], 人['系数2026']
        )
        截止日期 = 授予日 + timedelta(days=累计天数)
        累计期权 = 计算累计费用(期权总费用, 截止日期)

        期权计入损益 = min(round(期权递延资产, 2), round(累计期权 * 税率, 2))
        期权计入权益 = round(期权递延资产, 2) - 期权计入损益

        # --- 限制性 ---
        限制性预计 = 人['限制性数量'] * max(收盘价 - 授予价, 0) * (1 - 人['离职率'])

        限制性归属 = (
            round(限制性预计 * 比例1, 2) * 人['系数2024'] * min(1, 累计月数 / 等待期月数[0])
            + round(限制性预计 * 比例2, 2) * 人['系数2025'] * min(1, 累计月数 / 等待期月数[1])
            + round(限制性预计 * 比例3, 2) * 人['系数2026'] * min(1, 累计月数 / 等待期月数[2])
        )

        限制性递延资产 = round(限制性归属, 2) * 税率

        限制性总费用 = 计算总费用(
            人['限制性数量'], 人['限制性公允价值'], 人['离职率'],
            人['系数2024'], 人['系数2025'], 人['系数2026']
        )
        累计限制性 = 计算累计费用(限制性总费用, 截止日期)

        限制性计入损益 = min(round(限制性递延资产, 2), round(累计限制性 * 税率, 2))
        限制性计入权益 = round(限制性递延资产, 2) - 限制性计入损益

        结果列表.append({
            '序号': 人['序号'], '姓名': 人['姓名'], '公司': 公司, '税率': 税率,
            '期权预计': round(期权预计, 2),
            '期权归属': round(期权归属, 2),
            '期权递延资产': round(期权递延资产, 2),
            '期权计入损益': round(期权计入损益, 2),
            '期权计入权益': round(期权计入权益, 2),
            '限制性预计': round(限制性预计, 2),
            '限制性归属': round(限制性归属, 2),
            '限制性递延资产': round(限制性递延资产, 2),
            '限制性计入损益': round(限制性计入损益, 2),
            '限制性计入权益': round(限制性计入权益, 2),
            '累计期权': 累计期权,
            '累计限制性': 累计限制性,
        })

    return 结果列表
