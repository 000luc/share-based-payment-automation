# -*- coding: utf-8 -*-
"""在临时目录完成全部生成后再发布正式输出。"""

import shutil
import tempfile
from pathlib import Path


def _验证声明文件(临时目录, 输出文件):
    已验证 = {}
    临时根 = 临时目录.resolve()
    for 名称, 文件路径 in 输出文件.items():
        源文件 = Path(文件路径).resolve()
        try:
            相对路径 = 源文件.relative_to(临时根)
        except ValueError as exc:
            raise ValueError(f'输出文件不在临时目录中：{源文件}') from exc
        if not 源文件.is_file():
            raise FileNotFoundError(f'生成结果缺少文件：{源文件.name}')
        已验证[名称] = (源文件, 相对路径)
    return 已验证


def _发布文件(输出目录, 临时目录, 已验证):
    备份目录 = 临时目录 / '_原文件备份'
    已发布 = []
    已备份 = []
    try:
        for 名称, (源文件, 相对路径) in 已验证.items():
            目标文件 = 输出目录 / 相对路径
            目标文件.parent.mkdir(parents=True, exist_ok=True)
            if 目标文件.exists():
                备份文件 = 备份目录 / 相对路径
                备份文件.parent.mkdir(parents=True, exist_ok=True)
                目标文件.replace(备份文件)
                已备份.append((备份文件, 目标文件))
            源文件.replace(目标文件)
            已发布.append(目标文件)
        return {
            名称: str(输出目录 / 相对路径)
            for 名称, (_, 相对路径) in 已验证.items()
        }
    except Exception:
        for 目标文件 in reversed(已发布):
            if 目标文件.exists():
                目标文件.unlink()
        for 备份文件, 目标文件 in reversed(已备份):
            if 备份文件.exists():
                备份文件.replace(目标文件)
        raise


def 在临时目录生成并发布(输出文件夹, 生成器):
    """调用生成器完成全部文件；成功后发布其结果字典声明的文件。"""
    输出目录 = Path(输出文件夹).expanduser().resolve()
    输出目录.parent.mkdir(parents=True, exist_ok=True)
    输出目录.mkdir(parents=True, exist_ok=True)
    临时目录 = Path(tempfile.mkdtemp(prefix='.股份支付-', dir=输出目录.parent))
    try:
        结果 = 生成器(临时目录)
        if not isinstance(结果, dict) or not isinstance(结果.get('输出文件'), dict):
            raise ValueError('生成器必须返回包含“输出文件”字典的结果')
        已验证 = _验证声明文件(临时目录, 结果['输出文件'])
        结果['输出文件'] = _发布文件(输出目录, 临时目录, 已验证)
        return 结果
    finally:
        shutil.rmtree(临时目录, ignore_errors=True)
