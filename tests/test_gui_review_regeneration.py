# -*- coding: utf-8 -*-
import os
import sys

sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..'))

from gui import 主界面
from review_regenerator import 格式化复核问题


def test_主界面提供复核后重生成入口():
    assert hasattr(主界面, '_创建复核重生成区')
    assert hasattr(主界面, '_开始复核重生成')
    assert hasattr(主界面, '_执行复核重生成')


def test_差异日志包含姓名月份和两类差额():
    text = 格式化复核问题({
        '姓名': '张三', '月份': '202604',
        '明细期权': 100.0, '上账期权': 99.0, '期权差额': 1.0,
        '明细限制性': 20.0, '上账限制性': 20.0, '限制性差额': 0.0,
    })
    assert '张三 202604' in text
    assert '期权' in text and '差1.00' in text
    assert '限制性' in text


def test_分公司差异日志区分上账和EAS金额():
    text = 格式化复核问题({
        '模板': '正常模板', '公司': '002',
        '上账期权': 100.0, 'EAS期权': 99.0, '期权差额': 1.0,
        '上账限制性': 50.0, 'EAS限制性': 50.0, '限制性差额': 0.0,
    })
    assert '正常模板 002' in text
    assert '上账100.00 / EAS99.00' in text
