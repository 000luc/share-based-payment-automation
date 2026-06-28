# -*- coding: utf-8 -*-
import os
from pathlib import Path

import openpyxl
import pytest

from core import 运行季度计提


项目目录 = Path(__file__).resolve().parents[1]
运行真实回归 = os.environ.get('RUN_REAL_EXCEL_REGRESSION') == '1'


def _EAS摘要(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    摘要 = (
        ws.max_row,
        round(sum((row[16] or 0) for row in ws.iter_rows(min_row=2, values_only=True)), 2),
        round(sum((row[17] or 0) for row in ws.iter_rows(min_row=2, values_only=True)), 2),
    )
    wb.close()
    return 摘要


def _工作簿结构(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=False)
    结构 = (tuple(wb.sheetnames), tuple((ws.title, ws.max_row, ws.max_column) for ws in wb.worksheets))
    wb.close()
    return 结构


def _大明细摘要(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    上账 = wb['上账记录']
    明细 = wb['分摊明细累计']
    期权 = 0.0
    限制性 = 0.0
    for row in 上账.iter_rows(min_row=3, values_only=True):
        期权 += row[8] if isinstance(row[8], (int, float)) else 0
        限制性 += row[9] if isinstance(row[9], (int, float)) else 0
    摘要 = (上账.max_row, 明细.max_row, round(期权, 2), round(限制性, 2))
    wb.close()
    return 摘要


@pytest.mark.skipif(not 运行真实回归, reason='设置RUN_REAL_EXCEL_REGRESSION=1后运行本地真实工作簿回归')
def test_2026Q2完整输出与本地基准一致(tmp_path):
    输入目录 = 项目目录 / 'input2'
    基准目录 = 项目目录 / 'output'
    if not 输入目录.is_dir() or not 基准目录.is_dir():
        pytest.skip('本地真实输入或基准输出不存在')

    结果 = 运行季度计提(
        输入目录, tmp_path / 'out', 2026, 2, 20.49, 14.56, 8.68)

    assert 结果['人员数'] == 557
    assert 结果['未匹配人员数'] == 0
    文件名 = {
        '正常计提EAS': 'EAS导入模板-各公司股份支付费用计提-202606.xlsx',
        '冲销EAS': 'EAS导入模版-冲回离职人员成本费用-202606.xlsx',
        '母公司EAS': 'EAS导入模板-母公司对子公司-202606.xlsx',
        '季度工作簿': '股份支付-2026Q2.xlsx',
        '大明细表': '股份支付费用分摊-202606.xlsx',
    }
    assert {名称: Path(路径).name for 名称, 路径 in 结果['输出文件'].items()} == 文件名

    for 名称 in ('正常计提EAS', '冲销EAS', '母公司EAS'):
        assert _EAS摘要(结果['输出文件'][名称]) == _EAS摘要(基准目录 / 文件名[名称])
    assert _工作簿结构(结果['输出文件']['季度工作簿']) == _工作簿结构(基准目录 / 文件名['季度工作簿'])
    assert _大明细摘要(结果['输出文件']['大明细表']) == _大明细摘要(基准目录 / 文件名['大明细表'])
