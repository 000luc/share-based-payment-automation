# -*- coding: utf-8 -*-
from pathlib import Path

import pytest

from input_validator import 校验基础参数, 校验季度输入结构


def test_季度必须在1到4之间(tmp_path):
    with pytest.raises(ValueError, match='季度只能填写1到4'):
        校验基础参数(tmp_path, tmp_path / 'out', 2026, 5, 20.0)


def test_输入目录必须存在(tmp_path):
    with pytest.raises(ValueError, match='输入文件夹不存在'):
        校验基础参数(tmp_path / 'missing', tmp_path / 'out', 2026, 2, 20.0)


def test_收盘价必须大于零(tmp_path):
    with pytest.raises(ValueError, match='收盘价必须大于0'):
        校验基础参数(tmp_path, tmp_path / 'out', 2026, 2, 0)


def test_基础参数返回规范化值(tmp_path):
    结果 = 校验基础参数(str(tmp_path), str(tmp_path / 'out'), '2026', '2', '20.5')

    assert 结果 == {
        '输入文件夹': Path(tmp_path).resolve(),
        '输出文件夹': (tmp_path / 'out').resolve(),
        '年份': 2026,
        '季度': 2,
        '收盘价': 20.5,
    }


def test_空输入目录一次列出全部缺失文件(tmp_path):
    with pytest.raises(ValueError) as exc_info:
        校验季度输入结构(tmp_path, 2026, 2)

    错误 = str(exc_info.value)
    assert '缺少大明细表' in 错误
    assert '缺少研发人员文件' in 错误
    assert '缺少薪酬表（202604）' in 错误
    assert '缺少薪酬表（202605）' in 错误
    assert '缺少薪酬表（202606）' in 错误
