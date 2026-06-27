# 按归属期控制月费用公式 Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 让Python月费用、EAS金额、“分摊明细累计”Q/R公式和校验统一采用按归属日停止计提、归属前最后一月补尾差的新规则。

**Architecture:** 在 `core.py` 增加按截止日累计费用、按目标月份费用和Excel公式构造三个集中入口。主流程与递延所得税调用Python计算入口，增量更新调用公式构造入口，验证逻辑调用同一Python入口，避免重复业务公式。

**Tech Stack:** Python 3、openpyxl、pytest、Excel公式

---

### Task 1: 按月份计算费用

**Files:**
- Modify: `tests/test_calculator.py`
- Modify: `core.py:310-331`
- Modify: `core.py:624-648`
- Modify: `core.py:1052-1113`

- [ ] **Step 1: Write the failing tests**

在 `tests/test_calculator.py` 增加：

```python
from datetime import date
from core import 计算指定月份费用, 计算累计费用


def test_普通月份按三期日费率计提():
    总费用 = 10000.00
    期望 = round((round(总费用 * 0.33 / D1, 2)
                + round(总费用 * 0.33 / D2, 2)
                + round(总费用 * 0.34 / D3, 2)) * 31, 2)
    assert 计算指定月份费用(总费用, 2025, 1) == 期望


def test_第一期最后计提月补齐尾差():
    总费用 = 10000.00
    第一期尾差 = round(总费用 * 0.33, 2) - round(总费用 * 0.33 / D1, 2) * (
        date(2026, 5, 31) - date(2024, 7, 1)).days
    第二期 = round(总费用 * 0.33 / D2, 2) * 30
    第三期 = round(总费用 * 0.34 / D3, 2) * 30
    assert 计算指定月份费用(总费用, 2026, 6) == round(第一期尾差 + 第二期 + 第三期, 2)


def test_第一期归属后停止计提():
    总费用 = 10000.00
    期望 = round((round(总费用 * 0.33 / D2, 2)
                + round(总费用 * 0.34 / D3, 2)) * 31, 2)
    assert 计算指定月份费用(总费用, 2026, 7) == 期望


def test_全部归属后月费用为零且累计等于总费用():
    总费用 = 10000.01
    assert 计算指定月份费用(总费用, 2028, 7) == 0.0
    assert 计算累计费用(总费用, date(2028, 7, 31)) == 总费用
```

- [ ] **Step 2: Run tests to verify RED**

Run: `pytest tests/test_calculator.py -q`

Expected: collection error，提示无法从 `core` 导入 `计算指定月份费用`。

- [ ] **Step 3: Implement the calculation helpers**

在 `core.py` 增加：

```python
def 计算累计费用(总费用, 截止日期):
    if 总费用 == 0 or 截止日期 < 授予日:
        return 0.0
    第一期总额 = round(总费用 * 比例1, 2)
    第二期总额 = round(总费用 * 比例2, 2)
    第三期总额 = round(总费用 - 第一期总额 - 第二期总额, 2)
    累计 = 0.0
    for 比例, 天数, 归属日, 本期总额 in [
        (比例1, D1, 第一期归属日, 第一期总额),
        (比例2, D2, 第二期归属日, 第二期总额),
        (比例3, D3, 第三期归属日, 第三期总额),
    ]:
        归属前月末 = 归属日.replace(day=1) - timedelta(days=1)
        if 截止日期 >= 归属前月末:
            累计 += 本期总额
        else:
            已计提天数 = max(0, (截止日期 - 授予日).days)
            累计 += round(总费用 * 比例 / 天数, 2) * 已计提天数
    return round(累计, 2)


def 计算指定月份费用(总费用, 年, 月):
    月末 = date(年, 月, calendar.monthrange(年, 月)[1])
    上月末 = 月末.replace(day=1) - timedelta(days=1)
    return round(计算累计费用(总费用, 月末) - 计算累计费用(总费用, 上月末), 2)
```

补充 `from datetime import date, timedelta`，并让 `计算全部人员月费用()` 调用 `计算指定月份费用(总费用, 年, 月)`。

将递延所得税中的累计已确认费用改为按季末日期计算；通过 `授予日 + 累计天数` 得到截止日：

```python
截止日期 = 授予日 + timedelta(days=累计天数)
累计期权 = 计算累计费用(期权总费用, 截止日期)
累计限制性 = 计算累计费用(限制性总费用, 截止日期)
```

- [ ] **Step 4: Run tests to verify GREEN**

Run: `pytest tests/test_calculator.py -q`

Expected: all tests pass。

### Task 2: 生成与样本一致的Q/R公式

**Files:**
- Modify: `tests/test_calculator.py`
- Modify: `core.py:2332-2471`

- [ ] **Step 1: Write the failing formula test**

```python
from core import 构建分摊明细月费用公式


def test_分摊明细普通公式包含归属判断和尾差处理():
    公式 = 构建分摊明细月费用公式('N', 12852)
    assert 公式.startswith('=ROUND(IF(EOMONTH(T12852,0)<$AK$2')
    assert 'ROUND($N12852*33%,2)-ROUND($N12852*33%/($AK$2-$AJ$2),2)' in 公式
    assert '$N12852-ROUND($N12852*33%,2)-ROUND($N12852*33%,2)' in 公式
    assert 公式.endswith(',2)')
```

- [ ] **Step 2: Run test to verify RED**

Run: `pytest tests/test_calculator.py::test_分摊明细普通公式包含归属判断和尾差处理 -q`

Expected: collection error，提示无法导入 `构建分摊明细月费用公式`。

- [ ] **Step 3: Implement formula construction and use it**

在 `core.py` 增加 `构建分摊明细月费用公式(总费用列, 行号)`，返回样本公式的通用行号版本。三期结构分别为：

```python
def 构建分摊明细月费用公式(总费用列, 行号):
    c = 总费用列.upper()
    r = 行号
    一期 = f'IF(EOMONTH(T{r},0)<$AK$2,IF(EOMONTH(T{r},0)=EOMONTH($AK$2,-1),ROUND(${c}{r}*33%,2)-ROUND(${c}{r}*33%/($AK$2-$AJ$2),2)*(EOMONTH(T{r},-1)-$AJ$2),ROUND(${c}{r}*33%/($AK$2-$AJ$2),2)*IF(ROW()=3,DAY(EOMONTH(T{r},0))-1,DAY(EOMONTH(T{r},0)))),0)'
    二期 = f'IF(EOMONTH(T{r},0)<$AL$2,IF(EOMONTH(T{r},0)=EOMONTH($AL$2,-1),ROUND(${c}{r}*33%,2)-ROUND(${c}{r}*33%/($AL$2-$AJ$2),2)*(EOMONTH(T{r},-1)-$AJ$2),ROUND(${c}{r}*33%/($AL$2-$AJ$2),2)*IF(ROW()=3,DAY(EOMONTH(T{r},0))-1,DAY(EOMONTH(T{r},0)))),0)'
    三期 = f'IF(EOMONTH(T{r},0)<$AM$2,IF(EOMONTH(T{r},0)=EOMONTH($AM$2,-1),${c}{r}-ROUND(${c}{r}*33%,2)-ROUND(${c}{r}*33%,2)-ROUND(${c}{r}*34%/($AM$2-$AJ$2),2)*(EOMONTH(T{r},-1)-$AJ$2),ROUND(${c}{r}*34%/($AM$2-$AJ$2),2)*IF(ROW()=3,DAY(EOMONTH(T{r},0))-1,DAY(EOMONTH(T{r},0)))),0)'
    return f'=ROUND({一期}+{二期}+{三期},2)'
```

在“分摊明细累计”普通人员分支中替换旧Q/R公式：

```python
ws_明细.cell(row=r, column=17, value=构建分摊明细月费用公式('N', r))
ws_明细.cell(row=r, column=18, value=构建分摊明细月费用公式('O', r))
```

新离职人员最后一个月的 `SUMIFS` 分支不改。

- [ ] **Step 4: Run test to verify GREEN**

Run: `pytest tests/test_calculator.py -q`

Expected: all tests pass。

### Task 3: 同步一致性验证并完成回归检查

**Files:**
- Modify: `core.py:2635-2725`
- Verify: `tests/test_calculator.py`

- [ ] **Step 1: Replace duplicated validation calculation**

在 `_验证大明细表一致性()` 中删除手工计算N/O及旧日费率的代码，改为：

```python
N = 计算总费用(E, G, J, K, Lv, Mv, '是')
O = 计算总费用(F, H, J, K, Lv, Mv, '是')
明细期权 += 计算指定月份费用(N, 归属期.year, 归属期.month)
明细限制性 += 计算指定月份费用(O, 归属期.year, 归属期.month)
```

- [ ] **Step 2: Run the full test suite**

Run: `pytest -q`

Expected: all tests pass。

- [ ] **Step 3: Check syntax and inspect the diff**

Run: `python -m py_compile core.py tests/test_calculator.py`

Expected: exit code 0。

Run: `git diff --check && git diff -- core.py tests/test_calculator.py`

Expected: no whitespace errors；diff只包含本次公式同步改动及用户原有未提交内容。

- [ ] **Step 4: Verify generated formula against the workbook sample**

Run:

```powershell
python -c "from core import 构建分摊明细月费用公式; f=构建分摊明细月费用公式('N',12852); print(f)"
```

Expected: 输出与样本Q12852公式完全一致。
