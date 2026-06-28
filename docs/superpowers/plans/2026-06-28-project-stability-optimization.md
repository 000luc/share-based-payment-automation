# 股份支付计提工具稳健优化 Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 在保持财务口径、公开接口和输出格式不变的前提下，完成测试补强、配置与打包修复、GUI解耦、核心去重、输入校验、原子输出、性能优化和EXE交付验证。

**Architecture:** `core_pkg` 成为配置、读取、计算和生成逻辑的唯一实现层，`core.py` 保留兼容导出、季度编排及复杂工作簿更新。GUI只处理交互，纯数据整理、校验、导出和版本信息进入可独立测试的模块。所有输出先写临时目录，验证通过后再移动到正式目录。

**Tech Stack:** Python 3、tkinter、openpyxl、pytest、PyInstaller

---

## 文件结构

- 创建 `app_info.py`：版本号、发布日期和更新日志的唯一来源。
- 创建 `movement_exporter.py`：跨月变动数据整理及Excel导出。
- 创建 `input_validator.py`：运行前参数、文件和工作表校验。
- 修改 `gui.py`：只保留界面交互，调用独立模块。
- 修改 `core.py`：保留兼容接口和流程编排，删除与 `core_pkg` 重复实现。
- 修改 `core_pkg/config_loader.py`：统一源码/EXE资源路径和配置加载。
- 修改 `core_pkg/reader.py`：合并同一薪酬工作簿的重复读取。
- 修改 `core_pkg/calculator.py`：承接 `core.py` 中最新计算实现。
- 修改 `core_pkg/generator.py`：承接 `core.py` 中最新生成实现。
- 修改 `core_pkg/updater.py`：承接可独立测试的历史离职日期补填。
- 修改 `股份支付计提工具.spec`：打包配置和版本资源。
- 新增或修改 `tests/` 下对应测试文件。

### Task 1：锁定当前未提交功能

**Files:**
- Create: `tests/test_movement_exporter.py`
- Create: `tests/test_departure_date_backfill.py`
- Create: `movement_exporter.py`
- Modify: `core_pkg/updater.py`
- Modify: `core.py`
- Modify: `gui.py`

- [ ] **Step 1：为跨月变动整理写失败测试**

```python
from movement_exporter import 整理跨月变动


def test_跨月变动按月份排序且说明稳定():
    数据 = [
        {'姓名': '张三', '月份': '202605', '公司简称': '广州公司', '成本中心': '002',
         '部门名称': '新部门', '来源': '薪酬', '期权': 20, '限制性': 10},
        {'姓名': '张三', '月份': '202604', '公司简称': '北京公司', '成本中心': '001',
         '部门名称': '原部门', '来源': '薪酬', '期权': 20, '限制性': 10},
    ]
    明细, 汇总 = 整理跨月变动(数据, {'张三'})
    assert [行['月份'] for 行 in 明细] == ['202604', '202605']
    assert 明细[0]['变动说明'] == '公司变化(北京公司→广州公司)、成本中心变化、部门变化'
    assert 汇总[0]['公司变化'] == '北京公司→广州公司'
```

- [ ] **Step 2：运行测试确认因模块不存在而失败**

Run: `python -m pytest tests/test_movement_exporter.py -q`

Expected: `ModuleNotFoundError: No module named 'movement_exporter'`

- [ ] **Step 3：实现纯整理函数和导出函数**

`movement_exporter.py` 提供：

```python
def 整理跨月变动(匹配结果, 变动人员):
    分组 = {}
    for 记录 in 匹配结果:
        if 记录['姓名'] in 变动人员:
            分组.setdefault(记录['姓名'], []).append(记录)
    明细 = []
    汇总 = []
    for 姓名 in sorted(分组):
        条目 = sorted(分组[姓名], key=lambda 记录: 记录['月份'])
        公司 = sorted({记录['公司简称'] for 记录 in 条目})
        成本中心 = sorted({记录['成本中心'] for 记录 in 条目})
        部门 = sorted({记录['部门名称'] for 记录 in 条目})
        维度 = []
        if len(公司) > 1:
            维度.append(f'公司变化({"→".join(公司)})')
        if len(成本中心) > 1:
            维度.append('成本中心变化')
        if len(部门) > 1:
            维度.append('部门变化')
        for 记录 in 条目:
            明细.append({**记录, '变动说明': '、'.join(维度)})
        汇总.append({
            '姓名': 姓名,
            '涉及月份数': len(条目),
            '变动维度': f'{len(维度)}个维度',
            '公司变化': '→'.join(公司) if len(公司) > 1 else '',
            '成本中心变化': '、'.join(成本中心) if len(成本中心) > 1 else '',
            '部门变化': '、'.join(部门) if len(部门) > 1 else '',
            '明细': '; '.join(
                f'{记录["月份"]}: {记录["公司简称"]}/{记录["成本中心"]}/{记录["部门名称"]}'
                for 记录 in 条目
            ),
        })
    return 明细, 汇总


def 导出跨月变动(文件路径, 匹配结果, 变动人员):
    明细, 汇总 = 整理跨月变动(匹配结果, 变动人员)
    if not 明细:
        raise ValueError('没有跨月变动人员数据')
    wb = Workbook()
    ws = wb.active
    ws.title = '跨月变动明细'
    明细列 = ['姓名', '月份', '公司简称', '成本中心', '部门名称', '来源', '期权', '限制性', '变动说明']
    ws.append(['姓名', '月份', '公司', '成本中心', '部门', '来源', '期权', '限制性', '变动说明'])
    for 记录 in 明细:
        ws.append([记录[列] for 列 in 明细列])
    ws2 = wb.create_sheet('变动人员汇总')
    汇总列 = ['姓名', '涉及月份数', '变动维度', '公司变化', '成本中心变化', '部门变化', '明细']
    ws2.append(汇总列)
    for 记录 in 汇总:
        ws2.append([记录[列] for 列 in 汇总列])
    wb.save(文件路径)
```

将 `gui.py:497` 的Excel处理替换为文件选择、函数调用和消息展示。

- [ ] **Step 4：为历史离职日期补填写失败测试**

```python
from datetime import datetime
from openpyxl import Workbook
from core_pkg.updater import 补填历史离职日期


def test_只补填离职人员已有正数记录的空日期():
    ws = Workbook().active
    ws.cell(3, 7, '张三'); ws.cell(3, 8, None); ws.cell(3, 9, 100)
    ws.cell(4, 7, '张三'); ws.cell(4, 8, None); ws.cell(4, 9, -100)
    ws.cell(5, 7, '李四'); ws.cell(5, 8, None); ws.cell(5, 9, 100)
    日期 = datetime(2026, 5, 1)
    数量 = 补填历史离职日期(ws, 5, {'张三'}, {'张三': 日期})
    assert 数量 == 1
    assert ws.cell(3, 8).value == 日期
    assert ws.cell(4, 8).value is None
    assert ws.cell(5, 8).value is None
```

- [ ] **Step 5：运行测试确认因函数不存在而失败**

Run: `python -m pytest tests/test_departure_date_backfill.py -q`

Expected: `ImportError: cannot import name '补填历史离职日期'`

- [ ] **Step 6：提取并调用补填函数**

函数只处理第3行至模板末行、姓名属于离职集合、期权或限制性金额为正、离职日期为空的记录；返回补填数量。`core.py` 原内联循环改为调用该函数。

- [ ] **Step 7：运行新增测试和全量测试**

Run: `python -m pytest tests/test_movement_exporter.py tests/test_departure_date_backfill.py -q`

Expected: all passed

Run: `python -m pytest -q`

Expected: 现有30项及新增测试全部通过

- [ ] **Step 8：提交当前未提交功能及测试**

```powershell
git add -- gui.py core.py core_pkg/updater.py movement_exporter.py tests/test_movement_exporter.py tests/test_departure_date_backfill.py CLAUDE.md
git commit -m "feat: 完善跨月变动导出和离职日期补填"
```

### Task 2：统一版本与EXE配置资源

**Files:**
- Create: `app_info.py`
- Create: `tests/test_app_info.py`
- Create: `tests/test_packaging_config.py`
- Modify: `gui.py`
- Modify: `core_pkg/config_loader.py`
- Modify: `core.py`
- Modify: `股份支付计提工具.spec`

- [ ] **Step 1：写版本和资源路径失败测试**

```python
import json
from pathlib import Path
from core_pkg.config_loader import 资源路径, 加载配置
from app_info import 版本号, 窗口标题


def test_版本号和窗口标题来自同一来源():
    assert 版本号 == '2.3.0'
    assert f'v{版本号}' in 窗口标题


def test_加载指定配置文件(tmp_path):
    path = tmp_path / 'config.json'
    path.write_text(json.dumps({'行权比例': [0.2, 0.3, 0.5]}), encoding='utf-8')
    assert 加载配置(path)['行权比例'] == [0.2, 0.3, 0.5]


def test_资源路径在源码模式指向项目文件():
    assert 资源路径('config.json').name == 'config.json'
    assert isinstance(资源路径('config.json'), Path)
```

- [ ] **Step 2：写打包清单失败测试**

```python
from pathlib import Path


def test_spec显式打包配置文件():
    spec = Path('股份支付计提工具.spec').read_text(encoding='utf-8')
    assert "('config.json', '.')" in spec
    assert "hiddenimports=['review_regenerator', 'movement_exporter']" in spec
```

- [ ] **Step 3：运行测试确认失败**

Run: `python -m pytest tests/test_app_info.py tests/test_packaging_config.py -q`

Expected: 缺少 `app_info`、`资源路径` 或spec数据项

- [ ] **Step 4：实现版本和资源路径**

`app_info.py` 定义 `版本号='2.3.0'`、`发布日期='2026-06-28'`、`更新日志` 和 `窗口标题=f'股份支付成本费用计提自动化工具 v{版本号}'`。`gui.py` 删除内联更新日志并导入这些常量。

`core_pkg/config_loader.py` 使用：

```python
def 资源路径(文件名):
    基目录 = Path(getattr(sys, '_MEIPASS', Path(__file__).resolve().parents[1]))
    return 基目录 / 文件名
```

`core.py` 删除自身配置加载副本并从 `core_pkg` 导入同一 `CONFIG`。

- [ ] **Step 5：修改spec**

将 `datas=[]` 改为 `datas=[('config.json', '.')]`，隐藏导入设为 `['review_regenerator', 'movement_exporter']`。

- [ ] **Step 6：运行测试**

Run: `python -m pytest tests/test_app_info.py tests/test_packaging_config.py -q`

Expected: all passed

- [ ] **Step 7：提交**

```powershell
git add -- app_info.py gui.py core.py core_pkg/config_loader.py '股份支付计提工具.spec' tests/test_app_info.py tests/test_packaging_config.py
git commit -m "fix: 统一版本信息和EXE配置资源"
```

### Task 3：增加运行前输入校验

**Files:**
- Create: `input_validator.py`
- Create: `tests/test_input_validator.py`
- Modify: `gui.py`
- Modify: `core.py`

- [ ] **Step 1：写失败测试**

```python
import pytest
from input_validator import 校验基础参数


def test_季度必须在1到4之间(tmp_path):
    with pytest.raises(ValueError, match='季度只能填写1到4'):
        校验基础参数(tmp_path, tmp_path / 'out', 2026, 5, 20.0)


def test_输入目录必须存在(tmp_path):
    with pytest.raises(ValueError, match='输入文件夹不存在'):
        校验基础参数(tmp_path / 'missing', tmp_path / 'out', 2026, 2, 20.0)


def test_收盘价必须大于零(tmp_path):
    with pytest.raises(ValueError, match='收盘价必须大于0'):
        校验基础参数(tmp_path, tmp_path / 'out', 2026, 2, 0)
```

- [ ] **Step 2：运行测试确认模块不存在**

Run: `python -m pytest tests/test_input_validator.py -q`

Expected: `ModuleNotFoundError`

- [ ] **Step 3：实现基础参数和输入结构校验**

`校验基础参数()` 统一返回规范化后的 `Path`、整数年份/季度和浮点收盘价；错误信息必须直接说明修复方法。`校验季度输入结构()` 调用 `推导季度参数()` 后检查三个月薪酬表、大明细表、研发人员表及关键Sheet。

- [ ] **Step 4：接入GUI和两个核心入口**

`gui.py` 在启动线程前校验；`运行季度计提()` 与 `预匹配成本中心()` 入口再次校验，保证非GUI调用同样安全。

- [ ] **Step 5：运行测试并提交**

Run: `python -m pytest tests/test_input_validator.py -q && python -m pytest -q`

Expected: all passed

```powershell
git add -- input_validator.py gui.py core.py tests/test_input_validator.py
git commit -m "feat: 增加季度计提输入校验"
```

### Task 4：消除 `core.py` 与 `core_pkg` 重复实现

**Files:**
- Create: `tests/test_module_boundaries.py`
- Modify: `core.py`
- Modify: `core_pkg/__init__.py`
- Modify: `core_pkg/config_loader.py`
- Modify: `core_pkg/reader.py`
- Modify: `core_pkg/calculator.py`
- Modify: `core_pkg/generator.py`

- [ ] **Step 1：写模块边界失败测试**

```python
import ast
from pathlib import Path


def 函数名(path):
    tree = ast.parse(Path(path).read_text(encoding='utf-8'))
    return {node.name for node in tree.body if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef))}


def test_core不重复实现模块包函数():
    core = 函数名('core.py')
    package = set()
    for path in Path('core_pkg').glob('*.py'):
        package |= 函数名(path)
    允许保留 = {
        '_读取全部输入', '运行季度计提', '预匹配成本中心', '运行季度计提_从预匹配',
        '增量更新大明细表', '_验证大明细表一致性', '_追加累计sheet月份列',
        '_追加分公司汇总核对列', '_追加分性质汇总核对列', '_追加分对象汇总核对列',
    }
    assert (core & package) <= 允许保留
```

- [ ] **Step 2：运行测试确认列出重复函数**

Run: `python -m pytest tests/test_module_boundaries.py -q`

Expected: FAIL，并显示配置、读取、计算和生成函数重名集合

- [ ] **Step 3：同步最新行为到模块包**

先把 `core.py` 当前实现及最新归属期函数迁移到对应模块：

- `config_loader.py`：配置、常量、科目及公司映射。
- `reader.py`：文件扫描、季度参数、人员、映射、薪酬、部门及上账读取。
- `calculator.py`：总费用、指定月份、累计费用、公式构建、递延所得税及离职识别。
- `generator.py`：凭证汇总、EAS写入、季度工作簿和自检。

在删除每组 `core.py` 定义前，先运行该组现有测试，确认模块包实现与当前 `core.py` 行为一致。

- [ ] **Step 4：扩充 `core_pkg/__init__.py` 并删除重复定义**

`core.py` 通过 `from core_pkg import *` 保持原公开导入方式；模块包新增 `__all__`，明确导出兼容API。删除 `core.py` 中已迁移的同名函数，只保留编排与复杂更新函数。

- [ ] **Step 5：验证边界和公开API**

Run: `python -m pytest tests/test_module_boundaries.py tests/test_calculator.py -q`

Expected: all passed

Run: `python -c "from core import 计算总费用, 运行季度计提, 预匹配成本中心; print('API OK')"`

Expected: `API OK`

- [ ] **Step 6：全量测试并提交**

Run: `python -m pytest -q`

Expected: all passed

```powershell
git add -- core.py core_pkg tests/test_module_boundaries.py
git commit -m "refactor: 统一核心模块实现来源"
```

### Task 5：同一薪酬工作簿只读取一次

**Files:**
- Create: `tests/test_reader_performance.py`
- Modify: `core_pkg/reader.py`
- Modify: `core.py`

- [ ] **Step 1：写工作簿只打开一次的失败测试**

使用最小薪酬工作簿夹具，并通过 `monkeypatch` 计数 `openpyxl.load_workbook`；调用新接口 `读取薪酬表完整信息()` 后断言计数等于1，同时返回公司映射、人员匹配和部门对照。

- [ ] **Step 2：运行测试确认接口不存在**

Run: `python -m pytest tests/test_reader_performance.py -q`

Expected: `ImportError`

- [ ] **Step 3：实现一次读取接口**

`读取薪酬表完整信息(路径)` 在一个工作簿实例中依次读取账套号、薪酬人员和部门对照，使用 `try/finally` 关闭工作簿，返回：

```python
{
    '公司映射': 公司映射,
    '薪酬数据': 薪酬数据,
    '部门对照': 部门对照,
}
```

`_读取全部输入()` 和 `预匹配成本中心()` 复用该结果，不再二次打开同一文件。

- [ ] **Step 4：运行测试、实际输入计时并提交**

Run: `python -m pytest tests/test_reader_performance.py -q && python -m pytest -q`

Expected: all passed

记录 `input2` 完整预匹配耗时以及人员数、未匹配数；优化后不得增加文件打开次数，业务统计必须一致。

```powershell
git add -- core.py core_pkg/reader.py tests/test_reader_performance.py
git commit -m "perf: 合并薪酬工作簿重复读取"
```

### Task 6：关键输出使用临时目录原子发布

**Files:**
- Create: `tests/test_atomic_output.py`
- Modify: `core.py`
- Modify: `review_regenerator.py`

- [ ] **Step 1：写失败不留下正式文件的测试**

测试通过猴子补丁让第二个生成步骤抛出异常，断言正式输出目录没有新建的EAS、季度工作簿或大明细表；成功路径断言所有文件同时出现。

- [ ] **Step 2：运行测试确认当前会留下半成品**

Run: `python -m pytest tests/test_atomic_output.py -q`

Expected: FAIL，正式目录存在第一个已生成文件

- [ ] **Step 3：抽出内部执行函数并原子发布**

公开入口创建位于目标目录同盘的临时目录，内部流程全部写临时目录；自检和文件存在性检查通过后，使用 `Path.replace()` 逐个发布。异常时删除临时目录并原样抛出。`review_regenerator.py` 复用同一发布辅助函数。

- [ ] **Step 4：运行测试并提交**

Run: `python -m pytest tests/test_atomic_output.py tests/test_review_regenerator.py -q && python -m pytest -q`

Expected: all passed

```powershell
git add -- core.py review_regenerator.py tests/test_atomic_output.py
git commit -m "feat: 原子发布季度计提输出"
```

### Task 7：完整业务回归与错误信息检查

**Files:**
- Create: `tests/test_end_to_end_regression.py`
- Modify: `README.md`
- Modify: `使用教程.md`
- Modify: `CHANGELOG.md`

- [ ] **Step 1：建立非敏感基准清单**

测试读取本地 `input2` 时记录并断言：输出文件集合、Sheet名称、关键合计、人员数、离职人数、EAS借贷平衡和分公司核对结果。若 `input2` 不存在则明确跳过，不把真实姓名或金额写入仓库。

- [ ] **Step 2：运行端到端回归**

Run: `python -m pytest tests/test_end_to_end_regression.py -q`

Expected: 真实输入存在时PASS；不存在时显示单项SKIPPED及原因

- [ ] **Step 3：运行静态和全量检查**

Run: `python -m compileall -q core.py core_pkg gui.py review_regenerator.py movement_exporter.py input_validator.py app_info.py`

Expected: exit 0，无输出

Run: `python -m pytest -q`

Expected: all passed

- [ ] **Step 4：更新用户文档和更新日志**

README和使用教程说明新版本号、输入校验、配置位置、错误定位格式、原子输出和跨月变动导出。CHANGELOG新增v2.3，内容与 `app_info.py` 一致。

- [ ] **Step 5：提交**

```powershell
git add -- tests/test_end_to_end_regression.py README.md 使用教程.md CHANGELOG.md app_info.py
git commit -m "docs: 更新v2.3使用说明和回归基准"
```

### Task 8：重新打包并验证EXE

**Files:**
- Modify: `股份支付计提工具.spec`（仅当构建验证发现缺失导入）
- Generate: `dist/股份支付计提工具.exe`

- [ ] **Step 1：构建前最终验证**

Run: `python -m pytest -q`

Expected: all passed

Run: `git diff --check`

Expected: 无空白错误

- [ ] **Step 2：清理PyInstaller缓存并构建**

Run: `python -m PyInstaller --clean --noconfirm 股份支付计提工具.spec`

Expected: exit 0，生成 `dist/股份支付计提工具.exe`

- [ ] **Step 3：验证构建内容和启动**

Run: `python -m PyInstaller.utils.cliutils.archive_viewer -l dist/股份支付计提工具.exe`

Expected: 清单包含 `config.json`、`review_regenerator`、`movement_exporter`、`app_info`

启动EXE，确认主窗口标题包含 `v2.3.0`；依次验证更新日志、预匹配窗口、跨月变动导出和复核后重生成入口，然后正常关闭。

- [ ] **Step 4：核对产物时间和大小**

Run: `Get-Item dist\股份支付计提工具.exe | Select-Object FullName,Length,LastWriteTime`

Expected: 修改时间晚于所有源码文件，文件大小大于20MB

- [ ] **Step 5：最终完成审计**

逐项对照设计文档验证：业务口径不变、重复实现消除、配置已打包、输入校验生效、同一薪酬表只读取一次、输出原子发布、真实工作簿回归通过、EXE可启动。仅在全部证据齐全后标记目标完成。
