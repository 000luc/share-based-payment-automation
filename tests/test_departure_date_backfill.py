# -*- coding: utf-8 -*-
from datetime import datetime

from openpyxl import Workbook

from core_pkg.updater import 补填历史离职日期


def test_只补填离职人员已有正数记录的空日期():
    ws = Workbook().active
    ws.cell(3, 7, '张三'); ws.cell(3, 8, None); ws.cell(3, 9, 100)
    ws.cell(4, 7, '张三'); ws.cell(4, 8, None); ws.cell(4, 9, -100)
    ws.cell(5, 7, '李四'); ws.cell(5, 8, None); ws.cell(5, 9, 100)
    日期 = datetime(2026, 5, 1)

    数量 = 补填历史离职日期(ws, 5, {'张三'}, {'张三': 日期})

    assert 数量 == 1
    assert ws.cell(3, 8).value == 日期
    assert ws.cell(3, 8).number_format == 'mm-dd-yy'
    assert ws.cell(4, 8).value is None
    assert ws.cell(5, 8).value is None


def test_不覆盖已有离职日期():
    ws = Workbook().active
    原日期 = datetime(2026, 4, 1)
    ws.cell(3, 7, '张三'); ws.cell(3, 8, 原日期); ws.cell(3, 9, 100)

    数量 = 补填历史离职日期(
        ws, 3, {'张三'}, {'张三': datetime(2026, 5, 1)})

    assert 数量 == 0
    assert ws.cell(3, 8).value == 原日期
