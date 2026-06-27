# -*- coding: utf-8 -*-
from datetime import datetime
import os
import sys

import openpyxl
from openpyxl import Workbook

sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..'))

from review_regenerator import (
    季度月份,
    检查复核文件一致性,
    计算复核调整,
    构建月度最终公式,
    更新复核工作簿,
    从复核文件重生成,
    比较分公司金额,
)


def 创建复核文件(path, 明细期权=100.0, 上账期权=100.0):
    wb = Workbook()
    ws = wb.active
    ws.title = '分摊明细累计'
    ws.cell(4, 2, '张三')
    ws.cell(4, 17, 明细期权)
    ws.cell(4, 18, 20.0)
    ws.cell(4, 20, datetime(2026, 4, 30))

    post = wb.create_sheet('上账记录')
    post.cell(3, 1, datetime(2026, 4, 30))
    post.cell(3, 3, '001')
    post.cell(3, 7, '张三')
    post.cell(3, 9, 上账期权)
    post.cell(3, 10, 20.0)
    wb.save(path)


def test_季度月份():
    assert 季度月份(2026, 2) == ['202604', '202605', '202606']


def test_一致时检查通过(tmp_path):
    path = tmp_path / 'review.xlsx'
    创建复核文件(path)
    结果 = 检查复核文件一致性(path, 2026, 2)
    assert 结果['通过']
    assert 结果['问题'] == []


def test_不一致时返回具体姓名月份和差额(tmp_path):
    path = tmp_path / 'review.xlsx'
    创建复核文件(path, 明细期权=100.0, 上账期权=99.0)
    结果 = 检查复核文件一致性(path, 2026, 2)
    assert not 结果['通过']
    assert 结果['问题'] == [{
        '姓名': '张三', '月份': '202604',
        '明细期权': 100.0, '上账期权': 99.0, '期权差额': 1.0,
        '明细限制性': 20.0, '上账限制性': 20.0, '限制性差额': 0.0,
    }]


def test_一人一月多行按合计核对(tmp_path):
    path = tmp_path / 'review.xlsx'
    创建复核文件(path)
    wb = openpyxl.load_workbook(path)
    ws = wb['上账记录']
    ws.cell(3, 9, 60.0)
    ws.cell(3, 10, 10.0)
    for col, value in (
        (1, datetime(2026, 4, 30)), (3, '001'), (7, '张三'),
        (9, 40.0), (10, 10.0),
    ):
        ws.cell(4, col, value)
    wb.save(path)
    assert 检查复核文件一致性(path, 2026, 2)['通过']


def test_公式没有缓存值时不能按零处理(tmp_path):
    path = tmp_path / 'review.xlsx'
    创建复核文件(path)
    wb = openpyxl.load_workbook(path)
    wb['分摊明细累计']['Q4'] = '=1+99'
    wb.save(path)
    结果 = 检查复核文件一致性(path, 2026, 2)
    assert not 结果['通过']
    assert 结果['问题'][0]['类型'] == '无法读取金额'
    assert 结果['问题'][0]['位置'] == '分摊明细累计!Q4'


def test_特殊调整等于最终减标准():
    调整 = 计算复核调整(
        {('202606', '陈争'): (11720.34, 22411.67)},
        {('202606', '陈争'): (536.20, 1504.23)},
    )
    assert 调整[('202606', '陈争')] == (11184.14, 20907.44)


def test_月度最终公式显示标准公式加特殊调整():
    公式 = 构建月度最终公式('Q', 4, 'E')
    assert 'IF($L4="否",0' in 公式
    assert 'EOMONTH($S$3,0)<$AM$3' in 公式
    assert "+SUMIFS('复核调整'!$E:$E" in 公式
    assert "'复核调整'!$A:$A,TEXT($S$3,\"yyyymm\")" in 公式
    assert "'复核调整'!$B:$B,$B4" in 公式


def test_更新复核工作簿生成调整表和月度公式且不覆盖源文件(tmp_path):
    source = tmp_path / 'review.xlsx'
    output = tmp_path / 'regenerated.xlsx'
    创建复核文件(source)
    wb = openpyxl.load_workbook(source)
    for 月份, 月末 in (
        ('202604', datetime(2026, 4, 30)),
        ('202605', datetime(2026, 5, 31)),
        ('202606', datetime(2026, 6, 30)),
    ):
        month = wb.create_sheet(月份)
        month['B4'] = '张三'
        month['L4'] = '是'
        month['Q4'] = 1000.0
        month['R4'] = 500.0
        month['S3'] = 月末
    wb.save(source)

    原始大小 = source.stat().st_size
    结果 = 更新复核工作簿(source, output, 2026, 2)

    assert 结果['成功']
    assert source.stat().st_size == 原始大小
    assert output.exists()
    out = openpyxl.load_workbook(output, data_only=False)
    assert '复核调整' in out.sheetnames
    调整 = out['复核调整']
    assert [调整.cell(1, c).value for c in range(1, 10)] == [
        '月份', '姓名', '标准期权', '最终期权', '期权特殊调整',
        '标准限制性', '最终限制性', '限制性特殊调整', '说明',
    ]
    assert 调整['A2'].value == '202604'
    assert 调整['B2'].value == '张三'
    assert out['202604']['S4'].value == 构建月度最终公式('Q', 4, 'E')
    assert out['202604']['T4'].value == 构建月度最终公式('R', 4, 'H')
    out.close()


def test_更新前不一致则不产生输出文件(tmp_path):
    source = tmp_path / 'review.xlsx'
    output = tmp_path / 'regenerated.xlsx'
    创建复核文件(source, 明细期权=100.0, 上账期权=99.0)
    结果 = 更新复核工作簿(source, output, 2026, 2)
    assert not 结果['成功']
    assert not output.exists()


def _补齐完整复核工作簿(path, 公司='北京公司'):
    wb = openpyxl.load_workbook(path)
    post = wb['上账记录']
    post.cell(3, 3, 公司)
    post.cell(3, 11, '管理费用')
    post.cell(3, 12, '成本中心')
    post.cell(3, 13, '002001')
    post.cell(3, 14, '北京管理部')
    post.cell(3, 15, '费用属性')
    post.cell(3, 16, '11-001')
    post.cell(3, 17, '非暂估')
    mapping = wb.create_sheet('映射')
    mapping.append(['简称', '编码', None, '全称', None, '税率'])
    mapping.append(['北京公司', '002', None, '广电计量检测（北京）有限公司', None, 0.25])
    for 月份, 月末 in (
        ('202604', datetime(2026, 4, 30)),
        ('202605', datetime(2026, 5, 31)),
        ('202606', datetime(2026, 6, 30)),
    ):
        month = wb.create_sheet(月份)
        month['B4'] = '张三'
        month['L4'] = '是'
        month['Q4'] = 1000.0
        month['R4'] = 500.0
        month['S3'] = 月末
    wb.save(path)


def test_分公司比较能定位差额():
    问题 = 比较分公司金额(
        {'002': (100.0, 50.0)}, {'002': (99.0, 50.0)}, '正常模板')
    assert 问题 == [{
        '模板': '正常模板', '公司': '002',
        '上账期权': 100.0, 'EAS期权': 99.0, '期权差额': 1.0,
        '上账限制性': 50.0, 'EAS限制性': 50.0, '限制性差额': 0.0,
    }]


def test_完整重生成以复核后上账记录为金额来源(tmp_path):
    source = tmp_path / 'review.xlsx'
    output_dir = tmp_path / 'out'
    创建复核文件(source, 明细期权=100.0, 上账期权=100.0)
    _补齐完整复核工作簿(source)

    结果 = 从复核文件重生成(source, output_dir, 2026, 2)

    assert 结果['成功']
    assert set(结果['输出文件']) == {'大明细表', '正常计提EAS', '冲销EAS', '母公司EAS'}
    for path in 结果['输出文件'].values():
        assert os.path.exists(path)
    normal = openpyxl.load_workbook(结果['输出文件']['正常计提EAS'], data_only=True).active
    借方 = sum((row[16] or 0) for row in normal.iter_rows(min_row=2, values_only=True))
    贷方 = sum((row[17] or 0) for row in normal.iter_rows(min_row=2, values_only=True))
    assert round(借方, 2) == 120.0
    assert round(贷方, 2) == 120.0
