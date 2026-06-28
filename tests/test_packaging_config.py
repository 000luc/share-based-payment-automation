# -*- coding: utf-8 -*-
import json
import sys
from pathlib import Path

from core_pkg.config_loader import 加载配置, 固定补充人员, 资源路径


def test_加载指定配置文件(tmp_path):
    配置文件 = tmp_path / 'config.json'
    配置文件.write_text(
        json.dumps({'行权比例': [0.2, 0.3, 0.5]}, ensure_ascii=False),
        encoding='utf-8')

    assert 加载配置(配置文件)['行权比例'] == [0.2, 0.3, 0.5]


def test_资源路径在源码模式指向项目文件(monkeypatch):
    monkeypatch.delattr(sys, '_MEIPASS', raising=False)

    路径 = 资源路径('config.json')

    assert isinstance(路径, Path)
    assert 路径 == Path(__file__).resolve().parents[1] / 'config.json'


def test_资源路径在exe模式指向打包目录(monkeypatch, tmp_path):
    monkeypatch.setattr(sys, '_MEIPASS', str(tmp_path), raising=False)

    assert 资源路径('config.json') == tmp_path / 'config.json'


def test_spec显式打包配置和动态模块():
    spec = Path('股份支付计提工具.spec').read_text(encoding='utf-8')

    assert "('config.json', '.')" in spec
    assert "'review_regenerator'" in spec
    assert "'movement_exporter'" in spec
    assert "'app_info'" in spec


def test_固定补充人员来自配置且核心流程不再硬编码():
    assert 固定补充人员['丁永红'][0] == '广州公司'
    assert 固定补充人员['张军4'][0] == '广州公司'
    core源码 = Path('core.py').read_text(encoding='utf-8')
    assert "'丁永红'" not in core源码
    assert "'张军4'" not in core源码
