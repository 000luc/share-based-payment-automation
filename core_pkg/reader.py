# -*- coding: utf-8 -*-
"""输入文件读取和季度参数推导。"""

import calendar
import os
from datetime import date

import openpyxl

from .config_loader import 公司简称到编码_默认, 授予日

def 扫描输入文件(输入文件夹, 关键词, 扩展名=None):
    """在输入文件夹中按关键词模糊匹配文件，返回找到的文件名（不含路径）。"""
    import glob
    结果 = []
    for f in os.listdir(输入文件夹):
        if f.startswith('~$'):  # 跳过Office临时锁定文件
            continue
        if 扩展名 and not f.lower().endswith(扩展名.lower()):
            continue
        if all(k in f for k in (关键词 if isinstance(关键词, list) else [关键词])):
            结果.append(f)
    return sorted(结果)


def 推导季度参数(年份, 季度, 输入文件夹=None):
    """根据年份和季度推导本季度的三个月、季末日期，并自动扫描输入文件夹匹配文件名"""
    # 季度对应的三个月
    起始月 = (季度 - 1) * 3 + 1
    三个月 = [(年份, 起始月 + i) for i in range(3)]

    # 季末日期（最后一个月的最后一天）
    最后月 = 三个月[-1]
    季末日 = date(最后月[0], 最后月[1], calendar.monthrange(最后月[0], 最后月[1])[1])

    # 月份名列表（如['202510', '202511', '202512']）
    月份名列表 = [f'{y}{m:02d}' for y, m in 三个月]

    # 薪酬表文件名规则：Q4的10/11/12月分别对应"计提9/10/11月工资"
    薪酬表月份 = [(y, m - 1) if m > 1 else (y - 1, 12) for y, m in 三个月]
    薪酬文件名映射 = {}
    for i, 月份名 in enumerate(月份名列表):
        薪酬年, 薪酬月 = 薪酬表月份[i]
        # 先尝试自动扫描
        if 输入文件夹:
            找到 = 扫描输入文件(输入文件夹, f'计提{薪酬月}月工资')
            if 找到:
                薪酬文件名映射[月份名] = 找到[0]
                continue
        薪酬文件名映射[月份名] = f'工资表-数据源-计提{薪酬月}月工资.xlsm'

    # 上季度末月份名（用于确定新离职人员）
    if 季度 == 1:
        上季度末月份名 = f'{年份 - 1}12'
    else:
        上季度末月 = (季度 - 1) * 3
        上季度末月份名 = f'{年份}{上季度末月:02d}'

    # 大明细表：扫描含"股份支付费用分摊"的xlsx文件
    大明细表文件名 = None
    if 输入文件夹:
        找到 = 扫描输入文件(输入文件夹, '股份支付费用分摊', '.xlsx')
        if 找到:
            大明细表文件名 = 找到[0]  # 如果有多个，取第一个（按文件名排序，最新的在后面）
            if len(找到) > 1:
                大明细表文件名 = 找到[-1]  # 多个时取最后一个（通常是最新）
    if not 大明细表文件名:
        大明细表文件名 = f'股份支付费用分摊-{月份名列表[-1]}.xlsx'

    # 上账模版/研发人员：扫描含"上账模版"或"研发人员"的xlsm文件
    上账模版文件名 = None
    研发人员文件名 = None
    if 输入文件夹:
        找到 = 扫描输入文件(输入文件夹, '上账模版')
        if 找到:
            上账模版文件名 = 找到[-1]
        # 单独的研发人员文件
        找到 = 扫描输入文件(输入文件夹, '研发人员')
        if 找到:
            研发人员文件名 = 找到[0]
    if not 上账模版文件名 and not 研发人员文件名:
        上账模版文件名 = f'上账模版-股份支付费用-数据源-{月份名列表[-1]}.xlsm'

    # 离职名单：扫描含"离职"的xlsx文件
    离职名单文件名 = None
    if 输入文件夹:
        找到 = 扫描输入文件(输入文件夹, '离职', '.xlsx')
        if 找到:
            离职名单文件名 = 找到[-1]

    # 累计月数（从授予日2024.7到季末所在月，用于递延所得税）
    累计月数 = (年份 - 2024) * 12 + 最后月[1] - 7 + 1

    # 累计天数（从授予日到季末日）
    累计天数 = (季末日 - 授予日).days

    # 摘要文字
    季度中文 = {1: '一', 2: '二', 3: '三', 4: '四'}
    正常摘要 = f'计提{年份}年第{季度中文[季度]}季度股份支付费用'
    冲销摘要 = '部分激励对象已离职，本期不再确认相关费用并冲减前期已确认费用'
    母公司摘要 = f'计提{年份}年第{季度中文[季度]}季度股份支付费用'

    return {
        '三个月': 三个月,
        '季末日': 季末日,
        '月份名列表': 月份名列表,
        '薪酬文件名映射': 薪酬文件名映射,
        '上季度末月份名': 上季度末月份名,
        '大明细表文件名': 大明细表文件名,
        '上账模版文件名': 上账模版文件名,
        '研发人员文件名': 研发人员文件名,
        '离职名单文件名': 离职名单文件名,
        '累计月数': 累计月数,
        '累计天数': 累计天数,
        '正常摘要': 正常摘要,
        '冲销摘要': 冲销摘要,
        '母公司摘要': 母公司摘要,
    }


def 读取人员参数(大明细表路径, 首月sheet名):
    """
    从大明细表读取557人的参数列表。
    优先用首月sheet，找不到则自动用最新的月度sheet。
    返回: 人员列表（每人一个字典）
    """
    wb = openpyxl.load_workbook(大明细表路径, read_only=True, data_only=True)

    # 如果首月sheet不存在，找最新的月度sheet（6位数字如202509）
    if 首月sheet名 not in wb.sheetnames:
        月度sheets = sorted([s for s in wb.sheetnames if len(s) == 6 and s.isdigit()])
        if 月度sheets:
            实际sheet名 = 月度sheets[-1]
            print(f'  提示：{首月sheet名} 不存在，使用 {实际sheet名} 读取人员参数')
        else:
            wb.close()
            raise KeyError(f'大明细表中找不到月度sheet（需要 {首月sheet名} 或类似的6位数字sheet）')
    else:
        实际sheet名 = 首月sheet名

    人员列表 = []
    for row in wb[实际sheet名].iter_rows(min_row=4, values_only=True):
        if row[0] is None or not isinstance(row[0], (int, float)):
            break
        人员列表.append({
            '序号': int(row[0]),
            '姓名': str(row[1]).strip(),
            '工号': row[2],
            '授予日归属公司': str(row[3]).strip() if row[3] else '',
            '期权数量': row[7] or 0,
            '限制性数量': row[8] or 0,
            '期权公允价值': row[9] or 0,
            '限制性公允价值': row[10] or 0,
            '是否在职': row[11],
            '离职率': row[12] or 0,
            '系数2024': row[13] or 0,
            '系数2025': row[14] or 0,
            '系数2026': row[15] or 0,
        })
    wb.close()
    return 人员列表


def 读取映射表(大明细表路径):
    """
    从大明细表的"映射"sheet读取公司名称/编码/全称/税率等映射。
    返回: (公司简称到编码, 公司全称到简称, 公司全称到编码, 公司编码到全称, 公司全称到税率)
    """
    wb = openpyxl.load_workbook(大明细表路径, read_only=True, data_only=True)
    # 兼容不同版本的sheet名：Q3叫"公司映射"，Q4叫"映射"
    映射sheet名 = None
    for 候选 in ['映射', '公司映射']:
        if 候选 in wb.sheetnames:
            映射sheet名 = 候选
            break
    if not 映射sheet名:
        wb.close()
        raise KeyError(f'大明细表中找不到映射sheet（尝试了"映射"和"公司映射"）')
    映射行 = list(wb[映射sheet名].iter_rows(values_only=True))

    公司简称到编码 = dict(公司简称到编码_默认)  # 先用默认值
    公司全称到简称 = {}
    公司全称到编码 = {}
    公司编码到全称 = {}
    公司全称到税率 = {}

    for r in 映射行[1:]:
        if r[0] and r[1]:
            简称 = str(r[0]).strip()
            编码 = str(r[1]).zfill(3)
            公司简称到编码[简称] = 编码
            if r[3]:
                全称 = str(r[3]).strip()
                公司全称到简称[全称] = 简称
                公司全称到编码[全称] = 编码
                公司编码到全称[编码] = 全称
            if r[3] and r[5] is not None:
                公司全称到税率[str(r[3]).strip()] = r[5]

    wb.close()
    return 公司简称到编码, 公司全称到简称, 公司全称到编码, 公司编码到全称, 公司全称到税率


def 读取薪酬表公司账套号(薪酬表路径):
    """从薪酬表的'公司账套号'sheet读取公司简称→编码映射"""
    wb = openpyxl.load_workbook(薪酬表路径, read_only=True, data_only=True)
    映射 = {}
    for r in wb['公司账套号'].iter_rows(min_row=2, values_only=True):
        if r[0] and r[1]:
            映射[str(r[0]).strip()] = str(r[1]).zfill(3)
    wb.close()
    return 映射


def 读取月度薪酬(薪酬表路径):
    """
    从薪酬表读取每人的(公司简称, 成本中心, 部门名称)。
    返回: {姓名: (公司简称, 成本中心, 部门名称)}
    """
    wb = openpyxl.load_workbook(薪酬表路径, read_only=True, data_only=True)
    薪酬数据 = {}
    for row in wb['工资表'].iter_rows(min_row=2, values_only=True):
        if row[4]:  # 职员姓名在E列
            薪酬数据[str(row[4]).strip()] = (
                str(row[0]).strip() if row[0] else '',  # 公司简称
                str(row[1]).strip() if row[1] else '',  # 成本中心
                str(row[2]).strip() if row[2] else '',  # 部门名称
            )
    wb.close()
    return 薪酬数据


def 读取薪酬表全部信息(薪酬表路径):
    """
    一次打开薪酬表，同时读取公司账套号映射和月度薪酬数据。
    替代分别调用 读取薪酬表公司账套号() 和 读取月度薪酬()，减少一半的 load_workbook。

    返回: (公司账套号映射, 月度薪酬数据)
    """
    wb = openpyxl.load_workbook(薪酬表路径, read_only=True, data_only=True)

    # 读取公司账套号
    公司映射 = {}
    for r in wb['公司账套号'].iter_rows(min_row=2, values_only=True):
        if r[0] and r[1]:
            公司映射[str(r[0]).strip()] = str(r[1]).zfill(3)

    # 读取月度薪酬
    薪酬数据 = {}
    for row in wb['工资表'].iter_rows(min_row=2, values_only=True):
        if row[4]:  # 职员姓名在E列
            薪酬数据[str(row[4]).strip()] = (
                str(row[0]).strip() if row[0] else '',
                str(row[1]).strip() if row[1] else '',
                str(row[2]).strip() if row[2] else '',
            )

    wb.close()
    return 公司映射, 薪酬数据


def 读取薪酬表完整信息(薪酬表路径):
    """一次打开薪酬工作簿，读取公司映射、人员信息和部门对照。"""
    wb = openpyxl.load_workbook(薪酬表路径, read_only=True, data_only=True)
    try:
        公司映射 = {}
        for row in wb['公司账套号'].iter_rows(min_row=2, values_only=True):
            if row[0] and row[1]:
                公司映射[str(row[0]).strip()] = str(row[1]).zfill(3)

        薪酬数据 = {}
        for row in wb['工资表'].iter_rows(min_row=2, values_only=True):
            if len(row) > 4 and row[4]:
                薪酬数据[str(row[4]).strip()] = (
                    str(row[0]).strip() if row[0] else '',
                    str(row[1]).strip() if row[1] else '',
                    str(row[2]).strip() if row[2] else '',
                )

        部门对照 = {}
        for row in wb['部门对照表'].iter_rows(min_row=2, values_only=True):
            部门名 = str(row[0]).strip() if row and row[0] else ''
            if not 部门名:
                continue
            费用性质 = str(row[1]).strip() if len(row) > 1 and row[1] else ''
            核算项目 = []
            for k in range(4):
                idx = 2 + k * 3
                类型 = row[idx] if idx < len(row) and row[idx] else None
                编码 = row[idx + 1] if idx + 1 < len(row) and row[idx + 1] else None
                名称 = row[idx + 2] if idx + 2 < len(row) and row[idx + 2] else None
                if 类型 and str(类型).strip():
                    核算项目.append((
                        str(类型).strip(), str(编码).strip(), str(名称).strip()))
            部门对照[部门名] = (费用性质, 核算项目)
        return {
            '公司映射': 公司映射,
            '薪酬数据': 薪酬数据,
            '部门对照': 部门对照,
        }
    finally:
        wb.close()


def 读取部门对照表(薪酬表路径):
    """
    从薪酬表的'部门对照表'sheet读取部门名称到费用性质和核算项目的映射。
    返回: {部门名称: (费用性质, [(核算项目类型, 编码, 名称), ...])}
    """
    wb = openpyxl.load_workbook(薪酬表路径, read_only=True, data_only=True)
    部门对照 = {}
    for row in wb['部门对照表'].iter_rows(min_row=2, values_only=True):
        部门名 = str(row[0]).strip() if row[0] else ''
        if not 部门名:
            continue
        费用性质 = str(row[1]).strip() if row[1] else ''
        核算项目 = []
        for k in range(4):
            idx = 2 + k * 3
            类型 = row[idx] if idx < len(row) and row[idx] else None
            编码 = row[idx + 1] if idx + 1 < len(row) and row[idx + 1] else None
            名称 = row[idx + 2] if idx + 2 < len(row) and row[idx + 2] else None
            if 类型 and str(类型).strip():
                核算项目.append((str(类型).strip(), str(编码).strip(), str(名称).strip()))
        部门对照[部门名] = (费用性质, 核算项目)
    wb.close()
    return 部门对照


def 检测部门对照变动(各月部门对照, 月份名列表):
    """
    对比各月部门对照表，找出成本中心编码发生变化的部门。
    各月部门对照: {月份名: {部门名: (费用性质, [(类型, 编码, 名称), ...])}}
    返回: [{'部门名称': str, '各月编码': {月份名: (编码, 名称) 或 None}, '最新编码': str, '最新名称': str}]
    """
    # 收集所有部门名称
    所有部门 = set()
    for 月份名 in 月份名列表:
        对照 = 各月部门对照.get(月份名, {})
        所有部门.update(对照.keys())

    变动列表 = []
    for 部门名 in sorted(所有部门):
        # 提取每月的成本中心编码和名称
        各月编码 = {}
        for 月份名 in 月份名列表:
            对照 = 各月部门对照.get(月份名, {})
            if 部门名 not in 对照:
                各月编码[月份名] = None
                continue
            费用性质, 核算项目 = 对照[部门名]
            成本中心编码 = None
            成本中心名称 = None
            for 项 in 核算项目:
                if 项[0] == '成本中心':
                    成本中心编码 = 项[1]
                    成本中心名称 = 项[2]
                    break
            各月编码[月份名] = (成本中心编码, 成本中心名称) if 成本中心编码 else None

        # 过滤掉全部为None的
        有效编码 = {月: 值 for 月, 值 in 各月编码.items() if 值 is not None}
        if len(有效编码) <= 1:
            continue

        # 检查是否有不同的编码
        编码集 = set(值[0] for 值 in 有效编码.values())
        if len(编码集) > 1:
            最新月 = 月份名列表[-1]
            最新 = 各月编码.get(最新月)
            变动列表.append({
                '部门名称': 部门名,
                '各月编码': 各月编码,
                '最新编码': 最新[0] if 最新 else None,
                '最新名称': 最新[1] if 最新 else None,
            })

    return 变动列表


def 合并部门对照_用最新月(各月部门对照, 月份名列表):
    """
    以最后一个月的部门对照表为基准，所有月份统一使用最新月的映射。
    返回: {月份名: {部门名: (费用性质, 核算项目列表)}}
    """
    最新月 = 月份名列表[-1]
    最新映射 = 各月部门对照.get(最新月, {})
    return {月份名: 最新映射 for 月份名 in 月份名列表}


def 读取研发人员映射(文件路径):
    """
    读取专职研发人员映射。只读单独的研发人员文件（含'研发人员'sheet）。
    格式：工号/姓名/项目名称/非研发工时比例，非研发工时比例=0的行视为研发人员。
    返回: {姓名: {成本中心编码, 成本中心名, 项目编码, 项目名称}}
    """
    wb = openpyxl.load_workbook(文件路径, read_only=True, data_only=True)
    研发人员映射 = {}

    if '研发人员' not in wb.sheetnames:
        wb.close()
        raise ValueError(f'研发人员文件中找不到"研发人员"sheet，请检查文件：{文件路径}')

    # 读取研发人员文件：非研发工时比例=0 的行视为研发人员
    for row in wb['研发人员'].iter_rows(min_row=2, values_only=True):
        if row and row[0] and row[3] == 0:
            姓名 = str(row[1]).strip()
            项目名称 = str(row[2]).strip() if row[2] else ''
            研发人员映射[姓名] = {
                '成本中心编码': '',
                '成本中心名': '',
                '项目编码': '',
                '项目名称': 项目名称,
            }

    wb.close()
    return 研发人员映射


def 读取上账记录(大明细表路径):
    """从大明细表的'上账记录'sheet读取全部历史上账记录"""
    wb = openpyxl.load_workbook(大明细表路径, read_only=True, data_only=True)
    rows = list(wb['上账记录'].iter_rows(values_only=True))
    wb.close()
    return rows


def 读取月度公司归属(大明细表路径, 月份名列表, 公司全称到编码):
    """
    从大明细表的月度sheet读取每人每月的等待期归属公司编码。
    用于薪酬表匹配不到时的fallback。
    返回: {(姓名, 月份名): 公司编码}
    """
    wb = openpyxl.load_workbook(大明细表路径, read_only=True, data_only=True)
    月度公司 = {}
    for 月份名 in 月份名列表:
        if 月份名 not in wb.sheetnames:
            continue
        for row in wb[月份名].iter_rows(min_row=4, values_only=True):
            if row[0] is None or not isinstance(row[0], (int, float)):
                break
            公司全称 = str(row[22]).strip() if row[22] else ''
            编码 = 公司全称到编码.get(公司全称, '')
            if 编码:
                月度公司[(str(row[1]).strip(), 月份名)] = 编码
    wb.close()
    return 月度公司
