# -*- coding: utf-8 -*-
from pathlib import Path

import pytest

from atomic_output import 在临时目录生成并发布


def test_生成失败不留下正式文件(tmp_path):
    输出目录 = tmp_path / 'out'

    def 失败生成器(临时目录):
        (临时目录 / '正常计提.xlsx').write_text('半成品', encoding='utf-8')
        raise RuntimeError('模拟第二个文件生成失败')

    with pytest.raises(RuntimeError, match='模拟第二个文件生成失败'):
        在临时目录生成并发布(输出目录, 失败生成器)

    assert not (输出目录 / '正常计提.xlsx').exists()
    assert not list(tmp_path.glob('.股份支付-*'))


def test_全部生成成功后同时发布并改写结果路径(tmp_path):
    输出目录 = tmp_path / 'out'

    def 成功生成器(临时目录):
        文件一 = 临时目录 / '正常计提.xlsx'
        文件二 = 临时目录 / '季度工作簿.xlsx'
        文件一.write_text('正常', encoding='utf-8')
        文件二.write_text('工作簿', encoding='utf-8')
        return {'输出文件': {'正常计提EAS': str(文件一), '季度工作簿': str(文件二)}}

    结果 = 在临时目录生成并发布(输出目录, 成功生成器)

    assert (输出目录 / '正常计提.xlsx').read_text(encoding='utf-8') == '正常'
    assert (输出目录 / '季度工作簿.xlsx').read_text(encoding='utf-8') == '工作簿'
    assert 结果['输出文件'] == {
        '正常计提EAS': str(输出目录 / '正常计提.xlsx'),
        '季度工作簿': str(输出目录 / '季度工作簿.xlsx'),
    }
    assert not list(tmp_path.glob('.股份支付-*'))


def test_不会发布生成器未声明的临时文件(tmp_path):
    输出目录 = tmp_path / 'out'

    def 生成器(临时目录):
        声明文件 = 临时目录 / '结果.xlsx'
        声明文件.write_text('结果', encoding='utf-8')
        (临时目录 / '调试.tmp').write_text('调试', encoding='utf-8')
        return {'输出文件': {'结果': str(声明文件)}}

    在临时目录生成并发布(输出目录, 生成器)

    assert (输出目录 / '结果.xlsx').exists()
    assert not (输出目录 / '调试.tmp').exists()


def test_季度计提入口在内部失败时不留下半成品(tmp_path, monkeypatch):
    import core

    输入目录 = tmp_path / 'input'
    输出目录 = tmp_path / 'out'
    输入目录.mkdir()

    def 模拟直接输出(输入文件夹, 输出文件夹, *args, **kwargs):
        Path(输出文件夹, '正常计提.xlsx').write_text('半成品', encoding='utf-8')
        raise RuntimeError('模拟季度工作簿生成失败')

    monkeypatch.setattr(core, '_运行季度计提直接输出', 模拟直接输出)

    with pytest.raises(RuntimeError, match='模拟季度工作簿生成失败'):
        core.运行季度计提(输入目录, 输出目录, 2026, 2, 20.0, 14.56, 8.68)

    assert not (输出目录 / '正常计提.xlsx').exists()
