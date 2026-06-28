# -*- coding: utf-8 -*-
import io
from contextlib import redirect_stdout

from core import _打印大明细验证结果


def test_大明细验证日志可写入Windows_gbk终端():
    缓冲 = io.BytesIO()
    文本流 = io.TextIOWrapper(缓冲, encoding='gbk', errors='strict')

    with redirect_stdout(文本流):
        _打印大明细验证结果([])
        _打印大明细验证结果(['金额不一致'])

    文本流.flush()
    输出 = 缓冲.getvalue().decode('gbk')
    assert '[通过]' in 输出
    assert '[警告]' in 输出
