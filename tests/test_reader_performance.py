# -*- coding: utf-8 -*-
from openpyxl import Workbook

import core_pkg.reader as reader
from core_pkg.reader import 读取薪酬表完整信息


def _创建薪酬表(path):
    wb = Workbook()
    公司 = wb.active
    公司.title = '公司账套号'
    公司.append(['公司', '编码'])
    公司.append(['广州公司', 1])

    工资 = wb.create_sheet('工资表')
    工资.append(['公司', '成本中心', '部门', '工号', '姓名'])
    工资.append(['广州公司', '001', '管理部', 'A001', '张三'])

    部门 = wb.create_sheet('部门对照表')
    部门.append(['部门', '费用性质', '类型', '编码', '名称'])
    部门.append(['管理部', '管理费用', '成本中心', '001', '管理部'])
    wb.save(path)
    wb.close()


def test_完整薪酬信息只打开工作簿一次(tmp_path, monkeypatch):
    路径 = tmp_path / '薪酬.xlsx'
    _创建薪酬表(路径)
    原加载 = reader.openpyxl.load_workbook
    次数 = 0

    def 计数加载(*args, **kwargs):
        nonlocal 次数
        次数 += 1
        return 原加载(*args, **kwargs)

    monkeypatch.setattr(reader.openpyxl, 'load_workbook', 计数加载)

    结果 = 读取薪酬表完整信息(路径)

    assert 次数 == 1
    assert 结果['公司映射'] == {'广州公司': '001'}
    assert 结果['薪酬数据']['张三'] == ('广州公司', '001', '管理部')
    assert 结果['部门对照']['管理部'] == (
        '管理费用', [('成本中心', '001', '管理部')])
