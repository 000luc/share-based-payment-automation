# -*- coding: utf-8 -*-
import ast
from pathlib import Path


def _顶层函数名(path):
    tree = ast.parse(Path(path).read_text(encoding='utf-8'))
    return {
        node.name for node in tree.body
        if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef))
    }


def test_core不重复实现模块包函数():
    core函数 = _顶层函数名('core.py')
    模块函数 = set()
    for path in Path('core_pkg').glob('*.py'):
        模块函数 |= _顶层函数名(path)

    允许保留 = {
        '_读取全部输入', '运行季度计提', '预匹配成本中心', '运行季度计提_从预匹配',
        '增量更新大明细表', '_验证大明细表一致性', '_追加累计sheet月份列',
        '_追加分公司汇总核对列', '_追加分性质汇总核对列', '_追加分对象汇总核对列',
    }
    assert (core函数 & 模块函数) <= 允许保留


def test_core_pkg明确公开兼容接口():
    import core_pkg

    assert hasattr(core_pkg, '__all__')
    for 名称 in ('计算总费用', '读取人员参数', '输出正常计提EAS', '补填历史离职日期'):
        assert 名称 in core_pkg.__all__
