# -*- coding: utf-8 -*-
"""季度计提运行前参数和输入文件结构校验。"""

from pathlib import Path

import openpyxl

from core_pkg.reader import 推导季度参数


def _整数(值, 名称):
    try:
        return int(值)
    except (TypeError, ValueError) as exc:
        raise ValueError(f'{名称}必须填写整数') from exc


def _正数(值, 名称):
    try:
        结果 = float(值)
    except (TypeError, ValueError) as exc:
        raise ValueError(f'{名称}必须填写数字') from exc
    if 结果 <= 0:
        raise ValueError(f'{名称}必须大于0')
    return 结果


def 校验基础参数(输入文件夹, 输出文件夹, 年份, 季度, 收盘价):
    """校验并规范化GUI和核心入口共用的基础参数。"""
    输入路径 = Path(输入文件夹).expanduser().resolve() if 输入文件夹 else None
    if not 输入路径 or not 输入路径.is_dir():
        raise ValueError(f'输入文件夹不存在：{输入文件夹 or "未选择"}。请重新选择输入文件夹')
    if not 输出文件夹:
        raise ValueError('未选择输出文件夹。请选择保存结果的文件夹')
    输出路径 = Path(输出文件夹).expanduser().resolve()
    年份值 = _整数(年份, '年份')
    季度值 = _整数(季度, '季度')
    if 季度值 not in (1, 2, 3, 4):
        raise ValueError('季度只能填写1到4')
    if not 2000 <= 年份值 <= 2100:
        raise ValueError('年份必须在2000到2100之间')
    收盘价值 = _正数(收盘价, '收盘价')
    return {
        '输入文件夹': 输入路径,
        '输出文件夹': 输出路径,
        '年份': 年份值,
        '季度': 季度值,
        '收盘价': 收盘价值,
    }


def _检查工作表(文件路径, 必需工作表, 文件说明, 问题):
    try:
        wb = openpyxl.load_workbook(文件路径, read_only=True, data_only=True)
    except (OSError, ValueError, KeyError) as exc:
        问题.append(f'{文件说明}无法打开：{文件路径.name}（{exc}）')
        return
    try:
        for sheet in 必需工作表:
            if sheet not in wb.sheetnames:
                问题.append(f'{文件说明}缺少工作表“{sheet}”：{文件路径.name}')
    finally:
        wb.close()


def 校验季度输入结构(输入文件夹, 年份, 季度):
    """一次列出季度输入目录中所有缺失文件和关键工作表。"""
    输入路径 = Path(输入文件夹).expanduser().resolve() if 输入文件夹 else None
    if not 输入路径 or not 输入路径.is_dir():
        raise ValueError(f'输入文件夹不存在：{输入文件夹 or "未选择"}。请重新选择输入文件夹')
    年份值 = _整数(年份, '年份')
    季度值 = _整数(季度, '季度')
    if 季度值 not in (1, 2, 3, 4):
        raise ValueError('季度只能填写1到4')

    季参 = 推导季度参数(年份值, 季度值, str(输入路径))
    问题 = []

    大明细路径 = 输入路径 / 季参['大明细表文件名']
    if not 大明细路径.is_file():
        问题.append(f'缺少大明细表：{季参["大明细表文件名"]}')
    else:
        _检查工作表(大明细路径, ('映射', '上账记录'), '大明细表', 问题)

    研发文件名 = 季参['研发人员文件名']
    研发路径 = 输入路径 / 研发文件名 if 研发文件名 else None
    if not 研发路径 or not 研发路径.is_file():
        问题.append('缺少研发人员文件：请放入文件名含“研发人员”的Excel文件')
    else:
        _检查工作表(研发路径, ('研发人员',), '研发人员文件', 问题)

    for 月份名, 文件名 in 季参['薪酬文件名映射'].items():
        薪酬路径 = 输入路径 / 文件名
        if not 薪酬路径.is_file():
            问题.append(f'缺少薪酬表（{月份名}）：{文件名}')
        else:
            _检查工作表(
                薪酬路径, ('公司账套号', '工资表', '部门对照表'),
                f'薪酬表（{月份名}）', 问题)

    if 问题:
        raise ValueError('输入文件检查未通过：\n- ' + '\n- '.join(问题))
    return 季参
