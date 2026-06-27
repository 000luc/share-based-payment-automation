# 复核后重新生成月度 Sheet 与导入模板 Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 用户手工同步修改“分摊明细累计”和“上账记录”后，程序先逐人逐月核对一致性；通过后重新生成带完整计提公式逻辑的月度 Sheet 和三类 EAS 导入模板，不通过则列出姓名、月份和差额且不生成任何文件。

**Architecture:** 新增独立的 `review_regenerator.py`，负责读取复核文件、核对数据、计算特殊调整、更新月度 Sheet、从上账记录重建导入模板及生成后复核。`core.py` 提供一套通用的归属期公式构造器，使“分摊明细累计”Q/R 和月度 Sheet S/T 使用相同的标准计提规则；月度 S/T 最终公式为“标准计提公式 + 复核调整”，调整明细保存在可见的“复核调整”Sheet。`gui.py` 增加“复核后重新生成”区域，后台执行检查与生成，源复核文件始终不覆盖。

**Tech Stack:** Python 3、openpyxl、tkinter、pytest、PyInstaller

---

## 文件结构

- Create: `review_regenerator.py` — 复核文件读取、一致性检查、调整表、月度 Sheet、EAS 重生成和生成后复核。
- Create: `tests/test_review_regenerator.py` — 复核重生成的单元测试和小型工作簿集成测试。
- Modify: `core.py` — 抽取通用归属期公式构造器，并让原增量更新流程同步生成新月度公式。
- Modify: `tests/test_calculator.py` — 验证月度 Sheet 和分摊明细公式使用同一计提规则。
- Modify: `gui.py` — 增加复核文件选择框、“检查并重新生成”按钮及日志反馈。
- Modify: `股份支付计提工具.spec` — 将新模块纳入 EXE。
- Modify: `README.md`、`使用教程.md`、`CHANGELOG.md` — 记录新入口、操作顺序、失败条件和输出文件。

### Task 1: 抽取统一的月度计提公式构造器

**Files:**
- Modify: `core.py:323-379`
- Modify: `tests/test_calculator.py`

- [ ] **Step 1: 写公式构造器失败测试**

```python
from core import 构建归属期月费用公式, 构建分摊明细月费用公式, 构建月度sheet标准费用公式


def test_月度sheet公式包含截止和归属前最后月尾差():
    公式 = 构建月度sheet标准费用公式('Q', 4)
    assert 公式.startswith('=ROUND(')
    assert '$AL$3' in 公式
    assert '$AM$3' in 公式 and '$AN$3' in 公式 and '$AO$3' in 公式
    assert 'EOMONTH($S$3,0)=EOMONTH($AM$3,-1)' in 公式
    assert 'ROUND($Q4*33%,2)-' in 公式
    assert 'EOMONTH($S$3,0)<$AM$3' in 公式


def test_两个sheet共用同一归属期规则():
    明细公式 = 构建分摊明细月费用公式('N', 10)
    月度公式 = 构建月度sheet标准费用公式('Q', 10)
    for 片段 in ('33%', '34%', 'EOMONTH', 'ROUND'):
        assert 片段 in 明细公式
        assert 片段 in 月度公式
```

- [ ] **Step 2: 运行测试并确认失败**

Run: `pytest tests/test_calculator.py -q`

Expected: FAIL，提示 `构建归属期月费用公式` 或 `构建月度sheet标准费用公式` 尚不存在。

- [ ] **Step 3: 在 `core.py` 实现通用公式构造器**

```python
def 构建归属期月费用公式(总费用引用, 月末引用, 授予日引用, 归属日引用列表):
    比例列表 = ('33%', '33%', '34%')
    分期金额 = (
        f'ROUND({总费用引用}*33%,2)',
        f'ROUND({总费用引用}*33%,2)',
        f'{总费用引用}-ROUND({总费用引用}*33%,2)-ROUND({总费用引用}*33%,2)',
    )
    分期公式 = []
    for 比例, 归属日, 本期总额 in zip(比例列表, 归属日引用列表, 分期金额):
        日费率 = f'ROUND({总费用引用}*{比例}/({归属日}-{授予日引用}),2)'
        分期公式.append(
            f'IF(EOMONTH({月末引用},0)<{归属日},'
            f'IF(EOMONTH({月末引用},0)=EOMONTH({归属日},-1),'
            f'{本期总额}-{日费率}*(EOMONTH({月末引用},-1)-{授予日引用}),'
            f'{日费率}*DAY(EOMONTH({月末引用},0))),0)'
        )
    return f'=ROUND({"+".join(分期公式)},2)'


def 构建月度sheet标准费用公式(总费用列, 行号):
    return 构建归属期月费用公式(
        f'${总费用列.upper()}{行号}', '$S$3', '$AL$3',
        ('$AM$3', '$AN$3', '$AO$3'),
    )
```

保留 `构建分摊明细月费用公式()` 这个外部接口，但改为调用通用构造器，使用“分摊明细累计”的 `T行号`、`$AJ$2`、`$AK$2:$AM$2` 引用。首月少一天的既有规则必须原样保留在该包装函数中，避免改变历史结果。

- [ ] **Step 4: 运行现有计算测试和新增公式测试**

Run: `pytest tests/test_calculator.py -q`

Expected: 全部 PASS；2026 年 6 月尾差、2026 年 7 月停止第一期计提、归属完成后为零的现有测试继续通过。

- [ ] **Step 5: 提交**

```bash
git add core.py tests/test_calculator.py
git commit -m "refactor: unify monthly vesting formulas"
```

### Task 2: 读取复核工作簿并逐人逐月核对

**Files:**
- Create: `review_regenerator.py`
- Create: `tests/test_review_regenerator.py`

- [ ] **Step 1: 写一致性检查失败测试**

```python
from datetime import datetime
from openpyxl import Workbook
from review_regenerator import 检查复核文件一致性


def 创建复核文件(path, 明细期权=100.0, 上账期权=100.0):
    wb = Workbook()
    ws = wb.active
    ws.title = '分摊明细累计'
    ws.cell(4, 2, '张三')
    ws.cell(4, 17, 明细期权)
    ws.cell(4, 18, 20.0)
    ws.cell(4, 20, datetime(2026, 4, 30))
    post = wb.create_sheet('上账记录')
    post.cell(3, 1, datetime(2026, 4, 30))
    post.cell(3, 3, '001')
    post.cell(3, 7, '张三')
    post.cell(3, 9, 上账期权)
    post.cell(3, 10, 20.0)
    wb.save(path)


def test_不一致时返回具体姓名月份和差额(tmp_path):
    path = tmp_path / 'review.xlsx'
    创建复核文件(path, 明细期权=100.0, 上账期权=99.0)
    结果 = 检查复核文件一致性(path, 2026, 2)
    assert not 结果['通过']
    assert 结果['问题'] == [{
        '姓名': '张三', '月份': '202604',
        '明细期权': 100.0, '上账期权': 99.0, '期权差额': 1.0,
        '明细限制性': 20.0, '上账限制性': 20.0, '限制性差额': 0.0,
    }]


def test_允许一人一月多行并按合计核对(tmp_path):
    path = tmp_path / 'review.xlsx'
    创建复核文件(path)
    wb = openpyxl.load_workbook(path)
    ws = wb['上账记录']
    ws.cell(3, 9, 60.0)
    for col, value in ((1, datetime(2026, 4, 30)), (3, '001'), (7, '张三'), (9, 40.0), (10, 0.0)):
        ws.cell(4, col, value)
    wb.save(path)
    assert 检查复核文件一致性(path, 2026, 2)['通过']
```

- [ ] **Step 2: 运行测试并确认失败**

Run: `pytest tests/test_review_regenerator.py -q`

Expected: FAIL，提示 `review_regenerator` 不存在。

- [ ] **Step 3: 实现目标季度读取和聚合**

```python
from collections import defaultdict
from pathlib import Path
import openpyxl


def 季度月份(年份, 季度):
    首月 = (季度 - 1) * 3 + 1
    return [f'{年份}{月:02d}' for 月 in range(首月, 首月 + 3)]


def _数值(value):
    return round(float(value or 0), 2) if isinstance(value, (int, float)) else 0.0


def 读取复核金额(文件路径, 年份, 季度):
    月份集 = set(季度月份(年份, 季度))
    wb = openpyxl.load_workbook(文件路径, read_only=True, data_only=True)
    明细 = defaultdict(lambda: [0.0, 0.0])
    上账 = defaultdict(lambda: [0.0, 0.0])
    for row in wb['分摊明细累计'].iter_rows(min_row=4, values_only=True):
        姓名, 归属期 = row[1], row[19]
        if not 姓名 or not hasattr(归属期, 'strftime'):
            continue
        月份 = 归属期.strftime('%Y%m')
        if 月份 in 月份集:
            明细[(月份, str(姓名).strip())][0] += _数值(row[16])
            明细[(月份, str(姓名).strip())][1] += _数值(row[17])
    for row in wb['上账记录'].iter_rows(min_row=3, values_only=True):
        期间, 姓名 = row[0], row[6]
        if not 姓名 or not hasattr(期间, 'strftime'):
            continue
        月份 = 期间.strftime('%Y%m')
        if 月份 in 月份集:
            上账[(月份, str(姓名).strip())][0] += _数值(row[8])
            上账[(月份, str(姓名).strip())][1] += _数值(row[9])
    wb.close()
    return 明细, 上账
```

如果公式工作簿中 Q/R 是公式而 `data_only=True` 没有缓存值，将该行作为“无法读取金额”问题返回，不得按零处理。错误中包含 Sheet、行号、姓名和月份，提示用户先用 Excel 打开、计算并保存复核文件。

- [ ] **Step 4: 实现差异列表**

```python
def 检查复核文件一致性(文件路径, 年份, 季度, 容差=0.01):
    明细, 上账 = 读取复核金额(文件路径, 年份, 季度)
    问题 = []
    for 月份, 姓名 in sorted(set(明细) | set(上账)):
        mq, mr = 明细.get((月份, 姓名), (0.0, 0.0))
        pq, pr = 上账.get((月份, 姓名), (0.0, 0.0))
        dq, dr = round(mq - pq, 2), round(mr - pr, 2)
        if abs(dq) > 容差 or abs(dr) > 容差:
            问题.append({
                '姓名': 姓名, '月份': 月份,
                '明细期权': round(mq, 2), '上账期权': round(pq, 2), '期权差额': dq,
                '明细限制性': round(mr, 2), '上账限制性': round(pr, 2), '限制性差额': dr,
            })
    return {'通过': not 问题, '问题': 问题, '明细金额': 明细, '上账金额': 上账}
```

- [ ] **Step 5: 运行测试**

Run: `pytest tests/test_review_regenerator.py -q`

Expected: 一致、多行聚合、不一致明细、缺少姓名/月、公式无缓存五类测试全部 PASS。

- [ ] **Step 6: 提交**

```bash
git add review_regenerator.py tests/test_review_regenerator.py
git commit -m "feat: validate reviewed workbook by person and month"
```

### Task 3: 建立“复核调整”Sheet 并写入可审计月度公式

**Files:**
- Modify: `review_regenerator.py`
- Modify: `tests/test_review_regenerator.py`
- Modify: `core.py:2081-2244`

- [ ] **Step 1: 写调整金额和最终公式测试**

```python
from review_regenerator import 构建月度最终公式, 计算复核调整


def test_特殊调整等于最终金额减标准金额():
    调整 = 计算复核调整(
        {('202606', '陈争'): (11720.34, 22411.67)},
        {('202606', '陈争'): (536.20, 1504.23)},
    )
    assert 调整[('202606', '陈争')] == (11184.14, 20907.44)


def test_月度最终公式明确显示标准公式加特殊调整():
    公式 = 构建月度最终公式('Q', 4, 'E')
    assert 'EOMONTH($S$3,0)<$AM$3' in 公式
    assert 'IF($L4="否",0' in 公式
    assert "+SUMIFS('复核调整'!$E:$E" in 公式
    assert "'复核调整'!$A:$A,TEXT($S$3,\"yyyymm\")" in 公式
    assert "'复核调整'!$B:$B,$B4" in 公式
```

- [ ] **Step 2: 运行测试并确认失败**

Run: `pytest tests/test_review_regenerator.py -q`

Expected: FAIL，提示调整和最终公式函数不存在。

- [ ] **Step 3: 实现调整表结构**

“复核调整”Sheet 固定列为：

```text
A 月份
B 姓名
C 标准期权
D 最终期权
E 期权特殊调整
F 标准限制性
G 最终限制性
H 限制性特殊调整
I 说明
```

标准金额使用 `计算指定月份费用()` 计算；最终金额取已通过核对的“分摊明细累计”季度金额；调整金额为最终减标准。零调整也写入，以便完整查看所有人员的标准计算结果；非零行填“含特殊调整，最终金额与分摊明细累计及上账记录一致”。金额统一保留两位小数，表头冻结、开启筛选，非零调整行使用浅黄色填充。

- [ ] **Step 4: 实现月度 S/T 最终公式**

```python
def 构建月度最终公式(总费用列, 行号, 调整列):
    标准计提 = 构建月度sheet标准费用公式(总费用列, 行号)[1:]
    标准 = f'IF($L{行号}="否",0,({标准计提}))'
    调整 = (
        f'SUMIFS(\'复核调整\'!${调整列}:${调整列},'
        f'\'复核调整\'!$A:$A,TEXT($S$3,"yyyymm"),'
        f'\'复核调整\'!$B:$B,$B{行号})'
    )
    return f'=ROUND(({标准})+{调整},2)'
```

月度 Sheet 的 S 列使用 Q 总费用和 E 调整列；T 列使用 R 总费用和 H 调整列。普通人员的公式完整显示归属截止、最后计提月尾差补齐和特殊调整。离职人员不再用另一套隐藏逻辑：标准计提部分按是否在职条件归零，冲销金额作为特殊调整进入同一最终公式。

- [ ] **Step 5: 修改原增量更新流程的执行顺序**

在 `增量更新大明细表()` 中保留“先创建月度 Sheet 外壳”，但删除“从模板找正常行并复制旧 S/T 公式”的逻辑。完成“上账记录”和“分摊明细累计”追加后，再统一：

```python
复核结果 = 检查复核文件一致性(输出路径, 年份, 季度)
if not 复核结果['通过']:
    raise ValueError(格式化复核问题(复核结果['问题']))
写入复核调整sheet(wb, 人员列表, 月份名列表, 复核结果['明细金额'])
更新月度sheet公式(wb, 月份名列表)
```

由于工作簿尚未保存时公式没有缓存，原流程不得通过 `data_only=True` 回读新 Q/R 公式；应使用本次运行已有的 `月费用表` 和冲销数据构造最终金额映射。复核后重生成流程才从 Excel 缓存读取人工修改后的最终金额。

- [ ] **Step 6: 设置 Excel 重算属性并保存副本**

```python
wb.calculation.fullCalcOnLoad = True
wb.calculation.forceFullCalc = True
wb.calculation.calcMode = 'auto'
```

不得覆盖用户选择的复核文件。输出名固定为 `股份支付费用分摊-YYYYMM-复核后重生成.xlsx`。

- [ ] **Step 7: 运行公式和工作簿测试**

Run: `pytest tests/test_calculator.py tests/test_review_regenerator.py -q`

Expected: 全部 PASS；测试工作簿中 S/T 是公式，公式包含标准计提和 `复核调整`，调整 Sheet 金额能还原最终金额。

- [ ] **Step 8: 提交**

```bash
git add core.py review_regenerator.py tests/test_calculator.py tests/test_review_regenerator.py
git commit -m "feat: expose monthly formula and review adjustments"
```

### Task 4: 从复核后的“上账记录”重新生成三类 EAS 模板

**Files:**
- Modify: `review_regenerator.py`
- Modify: `tests/test_review_regenerator.py`

- [ ] **Step 1: 写“上账记录是唯一金额来源”的测试**

```python
def test_重生成模板金额取上账记录而不是重新计算(tmp_path):
    source = tmp_path / 'review.xlsx'
    创建带完整上账记录的复核文件(source, 期权金额=123.45, 限制性金额=67.89)
    result = 从复核文件重生成(source, tmp_path / 'out', 2026, 2)
    normal = openpyxl.load_workbook(result['正常计提EAS'], data_only=True).active
    assert round(读取EAS借方合计(normal), 2) == 191.34
    assert round(读取EAS贷方合计(normal), 2) == 191.34
```

- [ ] **Step 2: 运行测试并确认失败**

Run: `pytest tests/test_review_regenerator.py -q`

Expected: FAIL，提示 `从复核文件重生成` 不存在。

- [ ] **Step 3: 将目标季度上账记录转换为既有生成器输入**

读取 A-W 列，保留日期、公司、成本中心、部门、姓名、期权、限制性、费用性质及四组核算项目。按既有业务规则分流：

- 正常计提：目标季度正数记录，按公司、费用性质和核算项目汇总借方；按公司分别汇总期权、限制性贷方；公司 `025` 不进入一般公司模板。
- 离职冲销：目标季度负数记录，保留原公司、费用性质和核算项目，生成负数借贷；不能把同一姓名的不同公司或不同核算项目合并错位。
- 母公司长投：根据目标季度全部上账记录，按被投公司汇总母公司长期股权投资和资本公积；公司 `025` 按现有规则纳入母公司长投。

复用 `core.py` 的 `输出正常计提EAS()`、`输出冲销EAS()`、`输出母公司长投EAS()` 和 `构建被投编码映射()`，不要复制 68 列模板格式代码。

- [ ] **Step 4: 实现原子化输出**

```python
def 从复核文件重生成(复核文件, 输出文件夹, 年份, 季度, 进度回调=None):
    检查 = 检查复核文件一致性(复核文件, 年份, 季度)
    if not 检查['通过']:
        return {'成功': False, '问题': 检查['问题'], '输出文件': {}}
    临时目录 = Path(输出文件夹) / '.review-regeneration.tmp'
    # 所有文件先写临时目录；全部生成并验证通过后再移动到正式输出目录。
```

正式文件名：

```text
EAS导入模板-各公司股份支付费用计提-YYYYMM-复核后.xlsx
EAS导入模版-冲回离职人员成本费用-YYYYMM-复核后.xlsx
EAS导入模板-母公司对子公司-YYYYMM-复核后.xlsx
股份支付费用分摊-YYYYMM-复核后重生成.xlsx
```

任何检查失败时删除临时目录，正式输出目录不得留下半成品。

- [ ] **Step 5: 运行三类模板测试**

Run: `pytest tests/test_review_regenerator.py -q`

Expected: 正常、负数冲销、公司 025、多人多核算项目、零金额行五类场景全部 PASS。

- [ ] **Step 6: 提交**

```bash
git add review_regenerator.py tests/test_review_regenerator.py
git commit -m "feat: regenerate EAS templates from reviewed postings"
```

### Task 5: 增加分公司级生成后复核

**Files:**
- Modify: `review_regenerator.py`
- Modify: `tests/test_review_regenerator.py`

- [ ] **Step 1: 写分公司差异测试**

```python
def test_分公司不平时生成失败并指出公司和金额():
    上账合计 = {'001': (100.0, 50.0), '002': (30.0, 20.0)}
    eas合计 = {'001': (100.0, 50.0), '002': (29.0, 20.0)}
    问题 = 比较分公司金额(上账合计, eas合计)
    assert 问题 == [{
        '公司': '002', '期权差额': 1.0, '限制性差额': 0.0,
    }]
```

- [ ] **Step 2: 实现三层复核**

生成后必须全部通过：

1. 正常模板：逐公司比较上账记录正数金额与 EAS 借方、贷方，期权和限制性分别核对。
2. 冲销模板：逐公司比较上账记录负数金额与冲销 EAS 借方、贷方。
3. 母公司长投：逐被投公司比较上账记录应计长投金额与长投 EAS。

差额容差为 0.01 元。问题格式固定包含“模板、公司、上账期权、EAS 期权、期权差额、上账限制性、EAS 限制性、限制性差额”。任一公司不一致则不移动临时文件。

- [ ] **Step 3: 运行测试**

Run: `pytest tests/test_review_regenerator.py -q`

Expected: 全部 PASS，且人为篡改任一 EAS 金额时能定位公司。

- [ ] **Step 4: 提交**

```bash
git add review_regenerator.py tests/test_review_regenerator.py
git commit -m "test: reconcile regenerated templates by company"
```

### Task 6: 在 GUI 增加“复核后重新生成”入口

**Files:**
- Modify: `gui.py:606-724, 904-910`
- Modify: `tests/test_review_regenerator.py`

- [ ] **Step 1: 在主界面增加独立区域**

在季度参数区和原运行按钮区之间加入：

```text
复核后重新生成
复核文件：[D:\...\股份支付费用分摊-202606.xlsx] [选择文件...]
[检查并重新生成]
```

实现：

```python
def _创建复核重生成区(self):
    框架 = ttk.LabelFrame(self, text='复核后重新生成', padding=10)
    框架.pack(fill='x', padx=15, pady=5)
    self.复核文件路径 = tk.StringVar(value='')
    ttk.Entry(框架, textvariable=self.复核文件路径, width=52).grid(row=0, column=0, padx=5)
    ttk.Button(框架, text='选择文件...', command=self._选择复核文件).grid(row=0, column=1)
    self.复核重生成按钮 = ttk.Button(
        框架, text='检查并重新生成', command=self._开始复核重生成)
    self.复核重生成按钮.grid(row=1, column=0, sticky='w', padx=5, pady=(8, 0))
```

窗口高度从 `700x650` 调整为能完整显示新区和日志的尺寸。

- [ ] **Step 2: 实现文件选择和输入检查**

```python
def _选择复核文件(self):
    路径 = filedialog.askopenfilename(filetypes=[('Excel 工作簿', '*.xlsx')])
    if 路径:
        self.复核文件路径.set(路径)


def _开始复核重生成(self):
    if not os.path.isfile(self.复核文件路径.get()):
        messagebox.showerror('错误', '请选择复核后的股份支付费用分摊文件')
        return
    if not self.输出路径.get():
        messagebox.showerror('错误', '请选择输出文件夹')
        return
    self._清空日志()
    self._禁用按钮()
    threading.Thread(target=self._执行复核重生成, daemon=True).start()
```

此入口只需要复核文件、输出文件夹、年份和季度，不要求输入文件夹或季末收盘价。

- [ ] **Step 3: 实现后台执行和失败日志**

```python
def _执行复核重生成(self):
    from review_regenerator import 从复核文件重生成
    结果 = 从复核文件重生成(
        self.复核文件路径.get(), self.输出路径.get(),
        self.年份.get(), self.季度.get(), self._进度回调)
    self.after(0, self._显示复核重生成结果, 结果)
```

不一致时日志逐条显示：

```text
检查未通过，未生成任何文件：
张三 202604：期权 明细100.00 / 上账99.00 / 差1.00；限制性 差0.00
```

一致时日志依次显示“逐人逐月检查通过”“月度 Sheet 已重生成”“正常模板通过分公司复核”“冲销模板通过分公司复核”“母公司长投模板通过分公司复核”和四个输出文件名。

- [ ] **Step 4: 按钮状态覆盖新按钮**

`_禁用按钮()` 和 `_启用按钮()` 同步处理 `self.复核重生成按钮`，避免两个流程并发修改输出目录。

- [ ] **Step 5: 运行 GUI 导入冒烟测试**

Run: `python -c "import gui; app=gui.主界面(); app.update(); print(app.复核重生成按钮['text']); app.destroy()"`

Expected: 输出 `检查并重新生成`，无异常。

- [ ] **Step 6: 提交**

```bash
git add gui.py
git commit -m "feat: add reviewed workbook regeneration UI"
```

### Task 7: 更新说明文档

**Files:**
- Modify: `README.md`
- Modify: `使用教程.md`
- Modify: `CHANGELOG.md`

- [ ] **Step 1: 写明两条互不混用的操作流程**

```text
首次季度生成：选择输入文件夹 → 预匹配/直接运行 → 生成大明细表和导入模板。
复核后重生成：手工同步修改分摊明细累计和上账记录 → 选择复核文件 → 检查并重新生成。
```

- [ ] **Step 2: 写明检查和公式含义**

```text
检查口径：同一姓名、同一月份，分摊明细累计 Q/R 合计必须等于上账记录 I/J 合计。
月度公式：最终金额 = 标准归属期计提金额 + 特殊调整金额。
特殊调整：复核后的最终金额 - 标准归属期计提金额，详见“复核调整”Sheet。
```

- [ ] **Step 3: 写明输出和失败行为**

不一致时不生成文件，并列出姓名、月份和两类金额差额；一致后生成新的大明细表副本和三类 EAS 模板，源文件不覆盖。

- [ ] **Step 4: 提交**

```bash
git add README.md 使用教程.md CHANGELOG.md
git commit -m "docs: document post-review regeneration workflow"
```

### Task 8: 全量验证并重新封装 EXE

**Files:**
- Modify: `股份支付计提工具.spec`

- [ ] **Step 1: 确保 PyInstaller 收录新模块**

如果 `gui.py` 仍在函数内部动态导入，向 spec 的 `hiddenimports` 增加：

```python
hiddenimports=['review_regenerator']
```

- [ ] **Step 2: 运行全部自动测试**

Run: `pytest -q`

Expected: 全部 PASS，不少于当前 14 个测试，并包含新增复核重生成测试。

- [ ] **Step 3: 用 2026Q2 备份文件做只读回归验证**

Run:

```powershell
python -c "from review_regenerator import 检查复核文件一致性; r=检查复核文件一致性(r'output\股份支付费用分摊-202606-backup.xlsx',2026,2); print(r['通过'],len(r['问题']))"
```

Expected: `True 0`。不得修改备份文件。

- [ ] **Step 4: 在临时输出目录执行完整重生成**

Run:

```powershell
python -c "from review_regenerator import 从复核文件重生成; print(从复核文件重生成(r'output\股份支付费用分摊-202606-backup.xlsx',r'output\复核重生成验收',2026,2)['成功'])"
```

Expected: `True`，四个文件全部存在；正常、冲销、长投模板逐公司差额均为 0；月度 `202604`、`202605`、`202606` 的 S/T 公式包含标准计提和 `复核调整`。

- [ ] **Step 5: 检查代表性人员和月份**

至少验证：普通人员、2026 年 6 月第一期尾差人员、2026 年 7 月第一期停止计提人员、新离职冲销人员、陈争等特殊调整人员。每一人的月度 S/T 应等于“复核调整”中的最终金额，并与上账记录一致。

- [ ] **Step 6: 打包 EXE**

Run: `pyinstaller --clean 股份支付计提工具.spec`

Expected: `dist\股份支付计提工具.exe` 生成成功。

- [ ] **Step 7: EXE 冒烟验证**

Run: `Start-Process -FilePath '.\dist\股份支付计提工具.exe' -WindowStyle Hidden -PassThru`

Expected: 进程能启动，GUI 显示“复核后重新生成”区域；关闭进程后无启动异常日志。

- [ ] **Step 8: 最终提交**

```bash
git add 股份支付计提工具.spec
git commit -m "build: package reviewed workbook regeneration"
```

## 完成标准

- “分摊明细累计”与“上账记录”按姓名、月份、期权、限制性全部一致后才允许生成。
- 不一致时明确列出姓名、月份、两边金额和差额，正式输出目录没有新文件。
- 月度 S/T 公式直接显示“新归属期计提公式 + 特殊调整”，不再沿用旧的无限期按天计提公式。
- “复核调整”Sheet 能解释每个人每个月的标准金额、最终金额和调整金额。
- 三类 EAS 模板以复核后的“上账记录”为金额来源，并逐公司复核为零差异。
- 原首次季度生成流程和新增复核后重生成流程都使用同一套标准计提公式。
- 源复核文件不覆盖，自动测试、2026Q2 回归验证和 EXE 冒烟验证全部通过。
