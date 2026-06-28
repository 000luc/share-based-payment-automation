# -*- coding: utf-8 -*-
from app_info import 发布日期, 更新日志, 版本号, 窗口标题


def test_版本号和窗口标题来自同一来源():
    assert 版本号 == '2.3.0'
    assert 发布日期 == '2026-06-28'
    assert f'v{版本号}' in 窗口标题
    assert f'【v{版本号}】{发布日期}' in 更新日志


def test_更新日志包含本版主要优化():
    assert '跨月变动明细' in 更新日志
    assert '配置文件' in 更新日志
    assert '运行前校验' in 更新日志
