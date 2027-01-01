# 查账 Excel 输出引擎 Implementation Plan

> **For agentic workers:** 使用 `executing-plans.md`，按任务 1 至 7 串行执行，以 `- [ ]` 逐项跟踪。先读设计与本计划，本轮仅制定计划。

**Goal:** 助手把已核清的查账数据直接交给技能，或由技能只读查账，在同一条输出流程内生成可追溯、可计算、经回读核验的 Excel。

**Architecture:** 一个中文脚本接收版本 1 请求，按来源分别处理 inline 和 cli，汇入相同的行记录。先规划版面、范围和公式，再分块封装工作簿，由独立解析器对照来源只读核验。收集和写入之间只传递本机数据，不为助手整理结果另写临时脚本。

**Tech Stack:** Windows 原生 Python 3.14，标准库 json、decimal、csv、subprocess、zipfile、xml.parsers.expat、unittest、unittest.mock、time。生产入口不依赖 COM、pandas、openpyxl 或其他第三方库。

**Spec:** [2027-01-01 设计文档](../specs/2027-01-01-excel-export-engine-design.md) 第三节双来源契约及第四至九节算法、验收规则。配套[已批准的需求](../../requirements/2027-01-01-excel-export-engine-requirement.md)、[术语表](../../../CONTEXT.md)、[直写决策](../../adr/0001-stdlib-ooxml.md)、[字体决策](../../adr/0002-theme-and-rich-text.md)。

## Global Constraints

- 仅在 `D:\BaiduSyncdisk\workbuddy skills\audit-ledger-viewer-skill` 内开发。以下仓库相对路径均以此为根。主程序源码、用户原账和桌面设置均不改。遵守只读、客户数据不外传及不落明细中间文件的要求。
- 先按 requirement-workflow 阶段 4 顺序读 test-driven-development.md、writing-good-tests.md、ponytail.md、karpathy-guidelines.md，检查工作区与分支授权。修改既有文件前核实编码，备份到 `C:\Users\27651\BackUp\` 下按项目名和时间命名的新目录，按相对路径保留原文件名，逐件核验 SHA-256。保持 BOM 及换行风格。严禁覆盖用户目标或自行删除文件。Git 提交、推送留在阶段 6。
- 只查数、只列目录和只给请求不生成工作簿。原表导出、账套副本和用户指定的原始 CSV 仍交主程序。普通 Excel 美化、写账、同表多区块和多层合并表头均排除。
- 纯 inline 不依赖 exe。任何 cli 来源都要求顶层 exe，主程序 ≥ 2.2.0，版本不明不启动。每页最多 512 行，操作按实际帮助与仓库操作说明核实。原值不经 float，空、零、缺数、零命中和失败分开。
- 每表最多 1,048,576 行、16,384 列。超过 15 位有效数字转超限保真文本且说明影响。千分位金额至少两位，按全列实际非零位扩至三或四位。不得跨级、重复或擅自抵销。
- 表头 #1F4E79 白色粗体，合计 #D6E4F0，数字 #163A5E，公式 #000000，极浅灰细边框 #D9D9D9。微软雅黑及 Times New Roman。每份逻辑结果初始阈值 10,000 行，超过才切纯主题。
- 纯写入 1,000 行以内 ≤ 0.2 秒、10,000 行 ≤ 1 秒、100,000 行目标 5 秒、上限 8 秒。查询、CSV 解析、写入、核验、清理、全程分别计时。
- 每个行为按“先写失败测试、确认失败原因、最小实现、重跑通过、全量回归”推进。每个小循环只处理一个可观察结果，一组中有多项反例时按列举顺序逐项重复失败、实现和验证。不得一次写完实现再补测试。任务中的代码块给出测试断言和最小实现要点，不在阶段 3 执行。

---

## 执行准备与文件分工

| 文件 | 职责 |
|---|---|
| `scripts\查账表格导出.py` | 唯一生产入口，按第 1～5 项逐步补齐契约、规划、写入、回读、主程序适配 |
| `tests\样本.py` | 仅合成数据，构造独立请求、模拟响应及唯一的测试目标名 |
| `tests\测试契约.py`、`tests\测试规划.py`、`tests\测试写入.py`、`tests\测试回读.py`、`tests\测试取数.py` | 各自测试一项职责，后项复用前项公开入口 |
| `tests\测试性能.py`、`tests\基准验收.py` | 快速验证计时与边界，显式运行耗时基准、百万行及客户端样本生成 |
| `tests\测试技能.py` | 检查文档示例、题库格式和分流边界。既有五个文件的定位见任务 7 |

**执行位置与总回归命令**。先确认解释器路径和版本，所有分项命令均在此根目录执行。每个任务通过后执行下列全量发现命令，核对实际运行数大于零、退出码 0、末行 OK。耗时验收在任务 6 单独运行，不能以快速测试替代。

```powershell
$OutputEncoding = [Console]::OutputEncoding = [Text.Encoding]::UTF8
Set-Location -LiteralPath 'D:\BaiduSyncdisk\workbuddy skills\audit-ledger-viewer-skill'
Get-Item -LiteralPath 'C:\Users\27651\AppData\Local\Programs\Python\Python314\python.exe'
& 'C:\Users\27651\AppData\Local\Programs\Python\Python314\python.exe' -B -X utf8 -V
& 'C:\Users\27651\AppData\Local\Programs\Python\Python314\python.exe' -B -X utf8 -m unittest discover -s .\tests -p '测试*.py' -v
```

**统一测试约定**。发现命令将 tests 加入导入路径。测试模块使用 `import unittest`、`from unittest.mock import patch`、`from pathlib import Path`、`from decimal import Decimal`、`from 样本 import 请求`。断言片段写在 `unittest.TestCase` 的 `test_` 方法内，首轮缺失入口的断言置于导入之前。生产模块在方法内用 `from scripts import 查账表格导出 as 引擎` 导入。首轮模块未创建时先在测试方法中用 `self.assertTrue(Path("scripts/查账表格导出.py").is_file())` 检查入口，确认该断言失败后创建空模块，再确认真实行为测试未通过。断言代码中的 self 是当前测试实例，最小实现片段中的局部变量在相应函数内赋值。不能将命令拼错、编码异常或未发现测试当作有效失败。

**数据约定**。下列签名中的 dict 均按设计第 3 节及本计划列出的键访问。来源记录统一含 id、type、meta、columns、rows、state、reason、expected、read、stage。rows 可重复遍历，按列序保存原文或精确数值。CLI 额外保留可用的行标识、凭证标识、取数总数及可核对金额。传输层使用 UTF-8 且不要求 BOM。全局结构错误抛 ValueError，已识别的单一来源失败记入该来源，输出边界按第七节映射状态。所有新增测试文件用中文名，运行时不写客户路径和明细日志。

### Task 1: 双来源契约与直传数据规范化

**Files:** 新建 `scripts\查账表格导出.py`、`tests\样本.py` 和 `tests\测试契约.py`。

**Interfaces:** 输入为 UTF-8 请求字节。提供 `解析请求(data: bytes) -> dict`、`校验请求(req: dict) -> None`、`规范直传(src: dict) -> dict`。测试助手 `请求() -> dict` 每次返回全新请求，含单一来源 a、单表“明细”、无标题及派生项。

- [ ] **1.1 先写测试样本。** 在样本模块用下列固定数据构造请求。创建新输出目录只在实际写盘测试开始时做，检查目录位于本机非同步测试区，使用唯一文件名避免重名。

```python
from pathlib import Path
from tempfile import gettempdir
from uuid import uuid4

def 请求() -> dict:
    meta = dict(org="甲公司", book="总账", period="202606",
                filter="全部", basis="异常清单", unit="元")
    cols = [dict(key="code", label="编号", type="code"),
            dict(key="memo", label="摘要", type="text"),
            dict(key="amt", label="金额", type="amount")]
    src = dict(id="a", type="inline", meta=meta, columns=cols,
               rows=[["0012", "甲公司 ABC 001号", "-4.1250"]])
    target = Path(gettempdir()) / ("查账合成_" + uuid4().hex + ".xlsx")
    return dict(version=1, mode="single", target=str(target), sources=[src],
                sheets=[dict(name="明细", kind="detail", sources=["a"])])
```

- [ ] **1.2 写失败测试。** 验证不需要 exe、保留编号和金额，混合请求缺 exe 必须拒绝。

```python
import json
q = 请求()
with patch("subprocess.run", side_effect=AssertionError("直传不得调用外部程序")):
    raw = json.dumps(q, ensure_ascii=False).encode("utf-8")
    parsed = 引擎.解析请求(raw)
    r = 引擎.规范直传(parsed["sources"][0])
self.assertEqual((r["state"], r["expected"], r["read"]), ("ok", 1, 1))
self.assertEqual(r["rows"][0][0], "0012")
self.assertEqual(r["rows"][0][2], Decimal("-4.1250"))
q["sources"].append(dict(id="b", type="cli", book=r"D:\核对\甲.auditbook",
    steps=[{"op":"query","a":{"q":{"page":"序时账"}}}], scope="filtered",
    basis="命中分录", unit="元"))
q["sheets"].append(dict(name="原始明细", kind="detail", sources=["b"]))
with self.assertRaisesRegex(ValueError, "exe"):
    引擎.校验请求(q)
```

- [ ] **1.3 运行红灯。** 首次应因入口或解析请求未实现而失败。断言应能识别纯直传被错误要求 exe 或混合请求漏检。

```powershell
$OutputEncoding = [Console]::OutputEncoding = [Text.Encoding]::UTF8
& 'C:\Users\27651\AppData\Local\Programs\Python\Python314\python.exe' -B -X utf8 -m unittest discover -s .\tests -p '测试契约.py' -v
```

- [ ] **1.4 最小实现。** 解析只读 UTF-8 请求，拒绝重复对象键、非有限常量和未知字段。校验版本、目标、来源类型互斥、唯一 id、工作表引用、single 与 compare 授权范围。纯直传不触碰 exe，含 cli 时才要求绝对路径。按以下关键判断实现。

```python
if any(s["type"] == "cli" for s in req["sources"]) and not req.get("exe"):
    raise ValueError("含 cli 来源必须提供 exe")
```

- [ ] **1.5 逐例补红再实现。** 对 meta 六项、books 键映射、唯一列键、行宽、金额字符串及 JSON 小数做参数化测试。使用 json.loads 的 parse_float=Decimal，拒绝布尔金额、非有限数、无效日期类型和公式对象。所有文本保留空格、前导零和等号。明确测试 null、空串、0 三种状态不混淆。
- [ ] **1.6 校验状态。** 空行缺省 empty，非空缺省 ok。empty 有行、failed/missing/skipped 有行或无原因、expected 为负数均拒绝。实交 1 行声明 2 行返回 failed、read=1，不能进入计算。无 expected 时记录按提交行数核对。失败来源不能把未取得的数据记成 0。
- [ ] **1.7 重跑 1.3 及总回归。** 预期 OK。两个来源的合法混合请求通过结构校验，纯 inline 子进程调用次数为 0。

### Task 2: 版面、精度、公式、追溯及续表规划

**Files:** 修改 `scripts\查账表格导出.py` 的规范直传之后部分，新增 `tests\测试规划.py`。

**Interfaces:** 使用 `校验请求(req: dict) -> None` 和 `规范直传(src: dict) -> dict`。提供 `规划工作簿(req: dict, records: list[dict]) -> dict`、`分段行数(n: int, head: int, tail: int) -> list[int]`。head 为每张表固定头部行数，tail 为仅末张所需的表尾行数。规划结果含 status、sheets、items。每张物理表至少含 name、headerRow、start、count、decimals、rich、formulas，start 从 0 起，headerRow 从 1 起，decimals 按列键存显示位数。

- [ ] **2.1 写失败测试。** 验证末行精度、表头位置和容量边界。

```python
q = 请求()
s = q["sources"][0]
s["rows"] += [["0013", "=1+1", None], ["0014", "", "0.0001"]]
p = 引擎.规划工作簿(q, [引擎.规范直传(s)])
page = p["sheets"][0]
self.assertEqual((page["headerRow"], page["count"], page["decimals"]["amt"]), (2, 3, 4))
self.assertEqual(引擎.分段行数(1048574, 2, 0), [1048574])
self.assertEqual(引擎.分段行数(1048575, 2, 0), [1048574, 1])
self.assertEqual(引擎.分段行数(1048574, 2, 1), [1048573, 1])
```

- [ ] **2.2 运行红灯。** 预期缺少规划工作簿或分段行数。再测仅看首行会把四位误判成三位。

```powershell
$OutputEncoding = [Console]::OutputEncoding = [Text.Encoding]::UTF8
& 'C:\Users\27651\AppData\Local\Programs\Python\Python314\python.exe' -B -X utf8 -m unittest discover -s .\tests -p '测试规划.py' -v
```

- [ ] **2.3 最小实现。** 先排除无效来源，按设计 7.2 生成 ok、partial、empty 或 error。后两者无输出表。标题、副标题、口径行、表头逐行计数，按可用位置放明细，最后再定小计和注释。简单续表切分函数主体如下。

```python
容量 = 1_048_576 - head
if n < 0 or head < 0 or not 0 <= tail < 容量:
    raise ValueError("固定内容超过工作表容量")
分段 = []
while n > 容量 - tail:
    本段 = min(容量, n - 1)
    分段.append(本段)
    n -= 本段
return 分段 + ([n] if n else [])
```

- [ ] **2.4 逐例验证列规划。** 用 1200.5000、−4.125、0.0001 三列分别断言 2、3、4 位。按精确十进制原文扫描全部逻辑行，末尾零不扩位。15 位数值、16 位文本及静态合计的限制逐级传递，超限说明需计入表尾容量。按实际格式化宽度计算列宽。9,999、10,000 行 rich 为真，10,001 行为假，续表继承。
- [ ] **2.5 逐例验证公式。** 使用设计 6.2 的 D4:D6=40、60、100，E7 为基数 100 的行布局作引用单测。断言小计只覆盖前两条，总计覆盖三条且不含 D7。分别检查差额、变动率、占比、分母为零、循环引用。对父子级 100 与 40、60，辅助行、单价、比率、命中分录与整张凭证、直传归纳与对应 cli 明细，逐例断言不会重复加总。不能证明范围无重叠就不自动相加。
- [ ] **2.6 逐例验证来源与说明页。** 普通单账独立，多账 compare 仅按明确对齐键并列，甲 100、乙 −80 分列。跨账、复杂核对、部分完成自动加首张说明页。对齐键重复分表，来源键缺失拒绝。测试实际零金额、空账、失败账、依赖未执行项同存，校对状态及有效范围。表名去禁用字符、限制 31 字符、保留后缀并忽略大小写去重。表名和分界固定后才绑定跨表公式。
- [ ] **2.7 重跑 2.2 及总回归。** 预期 OK。检查每个分段非空、区间相接、总数等于有效来源行数，标题和备注未计入明细。

### Task 3: 双字体及分块写入工作簿

**Files:** 修改 `scripts\查账表格导出.py` 的规划函数之后部分，新增 `tests\测试写入.py`。

**Interfaces:** 使用 `规范直传(src: dict) -> dict`、`规划工作簿(req: dict, records: list[dict]) -> dict`。新增 `写入工作簿(plan: dict, target: Path) -> None`。规划结果按来源引用可重复遍历的明细，写入器不重新查询，不变更原记录。

- [ ] **3.1 写失败测试。** 用 ZIP 和标准 XML 解析器读取实际成品，验证混排、数值类型、冻结、筛选及拒绝覆盖。该样本的可加范围未声明，不自动新加汇总行。

```python
from zipfile import ZipFile
from xml.etree import ElementTree as ET
q = 请求()
path = Path(q["target"])
p = 引擎.规划工作簿(q, [引擎.规范直传(q["sources"][0])])
引擎.写入工作簿(p, path)
with ZipFile(path) as z:
    self.assertIsNone(z.testzip())
    sheet = ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
    self.assertEqual(sheet.find(".//{*}pane").get("ySplit"), "2")
    self.assertEqual(sheet.find("{*}autoFilter").get("ref"), "A2:C3")
    self.assertGreater(len(sheet.findall(".//{*}c[@r='B3']/{*}is/{*}r")), 1)
    self.assertEqual(Decimal(sheet.find(".//{*}c[@r='C3']/{*}v").text), Decimal("-4.125"))
old = path.read_bytes()
with self.assertRaises(FileExistsError):
    引擎.写入工作簿(p, path)
self.assertEqual(path.read_bytes(), old)
```

- [ ] **3.2 运行红灯。** 预期写入工作簿不存在，随后应能检出缺部件、错误行号或错误字体段。

```powershell
$OutputEncoding = [Console]::OutputEncoding = [Text.Encoding]::UTF8
& 'C:\Users\27651\AppData\Local\Programs\Python\Python314\python.exe' -B -X utf8 -m unittest discover -s .\tests -p '测试写入.py' -v
```

- [ ] **3.3 最小实现。** 在内存中创建缓冲区（io.BytesIO），按设计 5.2 生成内容类型、入口、工作簿及关系、主题、样式和每张 sheet。用 ZIP_DEFLATED 级别 1，按部件关闭写入流，每批约 256 KiB。大部件按需开启 ZIP64。压缩包关闭后使用下列独占方式传送，已存在的目标绝不替换。

```python
from shutil import copyfileobj
缓冲区.seek(0)
with target.open("xb") as 输出:
    copyfileobj(缓冲区, 输出, length=256 * 1024)
```

- [ ] **3.4 补测并实现双字体。** 生成主次主题字体、常规及粗体、颜色、填充、细边、格式和组合样式。按设计 5.3 分段，合并连续同类字符，显式保留空格、换行、字号、粗体、颜色。贴近阈值分别检查 rFont、中文与西文拼回、纯主题无分段及金额始终为数值。测等号文本、XML 特殊字符、字面转义串和超长单元格，后者报位置并停止。
- [ ] **3.5 补测并实现排版和计算。** 有无标题、副标题各测，口径行六项完整。视图隐藏网格线，冻结至列名下方，筛选排除合计及注释。检查宽度、换行、行高、异常原因、打印区及重复行。只输出规划中的受控公式，f 不带等号，v 缓存值与类型一致，自动计算及打开重算。核对所有关系、命名空间和 mc:Ignorable 所列前缀。
- [ ] **3.6 重跑 3.2 及总回归。** 预期 OK，另模拟预检后出现同名目标，原内容逐字节不变。仅结构通过不能宣称实机显示合格。

### Task 4: 独立只读回读与直传端到端交付

**Files:** 修改 `scripts\查账表格导出.py` 的写入函数之后部分，新增 `tests\测试回读.py`。

**Interfaces:** 使用 `解析请求(data: bytes) -> dict`、`校验请求(req: dict) -> None`、`规范直传(src: dict) -> dict`、`规划工作簿(req: dict, records: list[dict]) -> dict`、`写入工作簿(plan: dict, target: Path) -> None`。新增 `只读核验(target: Path, records: list[dict], plan: dict) -> None`，差异抛 ValueError。新增 `执行导出(req: dict) -> dict` 和 `主入口() -> int`。主入口从标准输入读字节，输出设计 3.1 的单一 JSON 对象，进程返回主入口的退出码。

- [ ] **4.1 写失败测试。** 直传无 exe 走到真实文件，核验不得改动文件。另用内容不同的独立源触发差异。

```python
q = 请求()
with patch("subprocess.run", side_effect=AssertionError("禁止启动主程序")):
    result = 引擎.执行导出(q)
self.assertEqual((result["status"], result["verified"]), ("ok", True))
path = Path(result["file"])
before = path.read_bytes()
records = [引擎.规范直传(q["sources"][0])]
plan = 引擎.规划工作簿(q, records)
引擎.只读核验(path, records, plan)
q["sources"][0]["rows"][0][2] = "9.99"
other = [引擎.规范直传(q["sources"][0])]
with self.assertRaisesRegex(ValueError, "C3|第3行"):
    引擎.只读核验(path, other, plan)
self.assertEqual(before, path.read_bytes())
```

- [ ] **4.2 运行红灯。** 预期执行导出不存在。再验证相同行数、不同金额会触发坐标差异，避免仅检查行数。

```powershell
$OutputEncoding = [Console]::OutputEncoding = [Text.Encoding]::UTF8
& 'C:\Users\27651\AppData\Local\Programs\Python\Python314\python.exe' -B -X utf8 -m unittest discover -s .\tests -p '测试回读.py' -v
```

- [ ] **4.3 最小实现。** 只读打开 ZIP，完整读取并核验 CRC，核对部件、重复项、关系、前缀、样式及外部引用。用 Expat 事件按行解码，合并分段，处理稀疏格和 XML 转义。禁用外部实体。按原行位置比较源记录，不用写入器生成预期 XML。字段级差异先报告坐标，再复核总行数、顺序摘要、金额和范围。读取比较的核心断言如下。

```python
if 实际类型 != 预期类型 or 实际原值 != 预期原值:
    raise ValueError(f"{表名} {坐标} 与来源不一致")
```

- [ ] **4.4 分项反例。** 以测试模块单独构造的内存 ZIP 生成不同新文件，逐一制造少一行、调序、错金额、坏关系、未声明前缀、无效样式、外部引用、公式漏行、错误缓存。原样本不改。独立按来源和计算定义重建引用集合及预期金额，防止写入与核验共用同一错误公式。每个坏样本必须报具体部件或坐标且日志无原始客户内容。
- [ ] **4.5 贯通脚本。** 对合法请求先锁定独立的来源预期，再规划、写入、回读和返回。用 subprocess.run 运行已核实的 sys.executable，参数为 `-B -X utf8 scripts\查账表格导出.py`，input 为测试请求 UTF-8 字节，capture_output=True。逐项断言 stdout 只有一个 JSON，status/file/items/verified/timingMs 到位，ok、empty 返回 0，partial 返回 2，error 返回 1。empty 与 error 的 file 为 null 且 verified 为假。
- [ ] **4.6 测部分与全失败。** 甲有效、乙空、丙失败时仅写甲和说明页。另测所有来源 expected 不符、全空、全失败、目标重名、磁盘不足和核验失败。不能把失败文件列为已交付，若目标已出现仅在脱敏说明列出位置。既有文件不动，未实现的 cli 不能被当作成功或零命中。
- [ ] **4.7 重跑 4.2 及总回归。** 预期 OK，直传端到端可用，纯 inline 的 fetch、csvRead 均为 0。

### Task 5: 主程序只读取数、合规中转和混合请求

**Files:** 修改 `scripts\查账表格导出.py` 中执行导出的来源收集分支，在其前增加 cli 适配函数。修改 `tests\样本.py` 增加合成的帮助、info、query、page 响应。新增 `tests\测试取数.py`。

**Interfaces:** 使用 `校验请求(req: dict) -> None`、`规范直传(src: dict) -> dict`、`执行导出(req: dict) -> dict` 和任务 4 已贯通的后续流程。新增 `分页偏移(n: int) -> list[int]`、`检查程序(exe: Path) -> dict`、`调用主程序(exe: Path, payload: dict) -> tuple[int, dict]`、`读取来源(exe: Path, src: dict, help_data: dict) -> dict`、`读取筛选CSV(stream: TextIO, columns: list[dict]) -> Iterator[tuple]`。TextIO 来自 typing，Iterator 来自 collections.abc。读取来源返回统一来源记录。

- [ ] **5.1 写失败测试。** 先测试偏移，再测试混合请求只对 cli 调用一次取数、程序失败时保留直传结果。

```python
self.assertEqual(引擎.分页偏移(848), [0, 512])
q = 请求()
q["exe"] = r"D:\工具\超级小账套2.2.0.exe"
q["sources"].append(dict(id="b", type="cli", book=r"D:\核对\甲.auditbook",
    steps=[{"op":"query","a":{"q":{"page":"序时账"}}}], scope="filtered",
    basis="命中分录", unit="元"))
q["sheets"].append(dict(name="原始明细", kind="detail", sources=["b"]))
with patch.object(引擎, "检查程序", return_value={"version":"2.2.0"}), \
     patch.object(引擎, "读取来源", side_effect=OSError("账套占用")) as read:
    result = 引擎.执行导出(q)
self.assertEqual(read.call_count, 1)
self.assertEqual(result["status"], "partial")
self.assertTrue(result["verified"])
self.assertEqual([i["state"] for i in result["items"]], ["ok", "failed"])
```

- [ ] **5.2 运行红灯。** 预期分页偏移未实现。引入适配器后必须确认丢弃全部结果或误调直传来源会让混合测试失败。

```powershell
$OutputEncoding = [Console]::OutputEncoding = [Text.Encoding]::UTF8
& 'C:\Users\27651\AppData\Local\Programs\Python\Python314\python.exe' -B -X utf8 -m unittest discover -s .\tests -p '测试取数.py' -v
```

- [ ] **5.3 最小实现。** 先从 Windows 文件版本资源核实版本，低于 2.2.0 或未知不启动。只对有 cli 的请求读取一次帮助，校验 ok、版本、只读操作与查询字段。用参数列表和 UTF-8 管道，无 shell 和界面。按下式取偏移，拒绝负数。

```python
def 分页偏移(n: int) -> list[int]:
    if n < 0:
        raise ValueError("无效总行数")
    return list(range(0, n, 512))
```

- [ ] **5.4 先模拟再联调。** 以原协议顶层 ok、books 及每本账的 book、ok、results 和每步 op、ok、data 或 error 模拟调用主程序的返回元组，逐本先 info 及原查询，再在同一个新请求中重放前置步骤和全部偏移。断言 0、511、512、513、848 行，848 必为 512+336。逐页检查 colKeys、cells、行序、rowId、凭证标识、期间和可用借贷总数。另测总数变化、漏页、重复页、合法同值多行、顶层或单步失败、非零退出、非 JSON 及前置步骤缺失。零命中不再联查或导出。
- [ ] **5.5 按取数范围逐例补齐。** 选区核对含末端的原坐标，完整凭证用唯一标识。报表、对方科目、分析重放对应条件，不能套用普通分页。不同口径分别记数。未验证的响应结构拒绝猜列。混合来源再测两者均成功、同账主体不一致、缺 exe、来源顺序互换、跨账 compare 与同一分录归纳结果不混加。
- [ ] **5.6 先写 CSV 反例再实现。** 用 io.StringIO 和 csv.reader 严格核对逻辑记录、列序、逗号、引号、换行、前导零、负数、第四位小数、空串与空值。对版本、页、列清单未证等价、标识缺失、筛选不一致、少于 10,000 行和无零残留能力的条件逐个断言只分页、从不请求临时导出。禁止把用户正式 CSV 当作可清理文件。
- [ ] **5.7 验证退出路径。** 用虚拟文件和模拟子进程测试合规候选，仅允许同一请求内重放 info、query 和 mode=筛选结果、format=csv 的 export。两遍核身份和内容，目标创建前失配时先清理再完整分页。成功、转换失败、取消均关闭句柄并在 finally 中仅处理本任务登记对象，清理失败为整单 error。当前机器无法保证真实自动清理，禁止创建临时客户 CSV，测试不得执行真实删除。未验证的真实 CSV 路径不得标为已通过。
- [ ] **5.8 重跑 5.2 及总回归。** 预期 OK。再用已核准的测试账套及实际 2.2.0 程序验证帮助、一次筛选、逐页取全和直传混合工作簿。没有获准测试账套时只验证真实帮助并单列联调缺口，不擅自选客户账套。

### Task 6: 三档性能、临界点及客户端实机验收

**Files:** 新建 `tests\基准验收.py`、`tests\测试性能.py`。仅根据测量结果调整 `scripts\查账表格导出.py` 的计时、字体阈值、缓冲和压缩参数，变化后同步检查 `tests\测试规划.py`、`tests\测试写入.py` 的阈值断言。

**Interfaces:** 使用 `执行导出(req: dict) -> dict`、`规划工作簿(req: dict, records: list[dict]) -> dict`、`写入工作簿(plan: dict, target: Path) -> None`、`只读核验(target: Path, records: list[dict], plan: dict) -> None`。基准模块提供 `构造样本(n: int) -> dict`、`判定耗时(n: int, ms: float) -> str`、`运行基准() -> None`。仅显式运行模块才执行大表测试。

- [ ] **6.1 写失败测试。** 单独验证毫秒单位和等号边界，避免机器负荷左右单元测试结果。

```python
from 基准验收 import 判定耗时, 构造样本
for n, ms, want in [(1000, 200, "达标"), (1000, 201, "超时"),
                    (10000, 1000, "达标"), (10000, 1001, "超时"),
                    (100000, 5000, "达标"), (100000, 8000, "上限内"),
                    (100000, 8001, "超时")]:
    self.assertEqual(判定耗时(n, ms), want)
src = 构造样本(1000)["sources"][0]
self.assertEqual((len(src["rows"]), len(src["columns"])), (1000, 10))
```

- [ ] **6.2 运行红灯。** 预期缺少基准模块或判定耗时，补齐入口后分别检查 5 秒和 8 秒不能混为一档。

```powershell
$OutputEncoding = [Console]::OutputEncoding = [Text.Encoding]::UTF8
& 'C:\Users\27651\AppData\Local\Programs\Python\Python314\python.exe' -B -X utf8 -m unittest discover -s .\tests -p '测试性能.py' -v
```

- [ ] **6.3 最小实现。** 用下列判定处理三档样本。其他临界点记录实测值，不套用未经批准的新时限。

```python
def 判定耗时(n: int, ms: float) -> str:
    if n == 100000 and 5000 < ms <= 8000:
        return "上限内"
    限额 = 200 if 0 < n <= 1000 else {10000: 1000, 100000: 5000}[n]
    return "达标" if ms <= 限额 else "超时"
```

- [ ] **6.4 固定数据和计时边界。** 基准模块直接构造合成请求，按设计 8.1 的十列顺序，每行两个平均三段的混排格，保留红字、零、空值及末行四位小数。每次换新目标，基准目录限制在本机非同步合成测试区，报告位置，不自动删除。用 perf_counter_ns 记录各段，写入从取得输入后、列统计前开始，到最终文件关闭结束。输出 fetch、csvRead、write、verify、cleanup、total 毫秒及行列数、字体模式、峰值工作集、文件大小和环境。每份成品实际回读，失败即拒绝采信速度。
- [ ] **6.5 运行计时与边界批次。** 重跑 6.2 及总回归预期 OK。基准脚本在主模块保护下调用运行基准，使用下列命令从仓库根运行。通过 run_path 保留仓库根导入路径，基准模块直接导入生产入口，不依赖仅由 unittest 发现时可见的样本模块。

```powershell
$OutputEncoding = [Console]::OutputEncoding = [Text.Encoding]::UTF8
& 'C:\Users\27651\AppData\Local\Programs\Python\Python314\python.exe' -B -X utf8 -c "import runpy; runpy.run_path(r'tests\基准验收.py', run_name='__main__')"
```

- [ ] **6.6 对照结果。** 1,000、10,000、100,000 行各预热一次、正式五次，列每次、中位数、最大值及十万行达到 5 秒的次数。每次均需符合相应上限。另测 999、1,000、9,999、10,000、10,001、50,000、100,000 行，同一批记录在测试中切换分段和纯主题比较，生产请求不开放开关。调整阈值后重测相邻三点和全部三档，CSV 条件保持不变。若超时，分段定位并重测，保留不达标记录。
- [ ] **6.7 实写续表边界。** 另建只有序号文本列、口径和表头且无合计的两组数据，1,048,574 和 1,048,575 行分别产生一张与两张表。只读逐行检查分界序号、末行、总数及顺序。再加入标题、合计、跨页小计和注释，检查实际容量和跨表公式覆盖。基准命令应在全部硬上限、核验和拆表通过时退出 0，否则非零并列出失败项。
- [ ] **6.8 Excel 实机。** 基准模块另输出命名清晰的合成展示样本。用本机 Excel 16.0.20625.20254 或当时实测版本打开，记录有无修复提示、两种字体、数字可计算、口径、冻结、筛选、灰边、显示精度与打印预览。在独立合成副本按设计 6.2 将 60 改 80，确认 120、220、20、20%、120/220，关闭不改原件。包含零分母和超限文本的例子单独核实。记录版本、操作及实际结果，未实际检查的项不勾通过。WPS 未安装则写“WPS 未安装，未验证”，不自动安装。

### Task 7: 技能分流、使用说明和既有题库回归

**Files:** 以仓库基线为准，修改 `SKILL.md` 第 8～18、31～54 行，`README.md` 第 3～18、36～42、70～96 行，`references\操作说明.md` 第 5～13、23～24 行。向 `test-prompts.json` 第 50 行和 `trigger-tests.json` 第 33 行的数组结束符前追加新题。新建 `tests\测试技能.py`，调用 `scripts\查账表格导出.py`，不在说明文件中复制写表程序。

**Interfaces:** 使用 `解析请求(data: bytes) -> dict`、`校验请求(req: dict) -> None`、`执行导出(req: dict) -> dict` 及 `主入口() -> int`。题库保留 id、split、source、prompt、checks，触发集保留 query、should_trigger。无新增生产接口。

- [ ] **7.1 写失败测试。** 先从未改动的基线保留四道原题及八个触发样本的逐项对照，断言新规则出现且新 id 唯一。

```python
import json
skill = Path("SKILL.md").read_text(encoding="utf-8-sig")
for word in ("查账表格导出.py", "inline", "cli", "exportOriginal", "pack"):
    self.assertIn(word, skill)
cases = json.loads(Path("test-prompts.json").read_text(encoding="utf-8-sig"))
ids = [case["id"] for case in cases]
self.assertEqual(len(ids), len(set(ids)))
self.assertTrue({"dev-1","dev-2","hold-1","hold-2","excel-inline",
                 "excel-cli","excel-mixed","excel-empty","excel-original"} <= set(ids))
```

- [ ] **7.2 运行红灯。** 预期原技能缺少中文入口、直传规则或新增题号。

```powershell
$OutputEncoding = [Console]::OutputEncoding = [Text.Encoding]::UTF8
& 'C:\Users\27651\AppData\Local\Programs\Python\Python314\python.exe' -B -X utf8 -m unittest discover -s .\tests -p '测试技能.py' -v
```

- [ ] **7.3 最小修订。** 先核验备份。保留技能原触发范围和主程序只读规则。写清“查完账后已整理成表，优先 inline，未取数时用 cli，两类来源可同簿。明确要 Excel 时自动美化，只查询或只给请求时不生成文件。”区分主程序自身三个另存操作和技能本地生成工作簿，原表、账套副本、原始 CSV 不二次处理。保留单账独立和明确授权后跨账合并的例外。
- [ ] **7.4 核验文档示例。** 操作说明加入可解析的纯直传、纯主程序、混合三份 JSON 请求及状态解释，使用虚构路径。按代码围栏提取版本 1 请求，解析、校验并断言来源组合。替换成唯一本机合成目标后，直传执行真实回读，cli 和混合请求用模拟响应验证，不连接示例路径。README 说明环境、入口、部分失败、时限范围、WPS 验证边界及回滚，变更日志仅列已实现并核实的能力，阶段 6 再复核。
- [ ] **7.5 追加并实际复核题目。** 五个新 id 依次覆盖异常清单直传、848 行直连、混合部分失败、零命中、原表原样。追加“已核清分录，整理异常底稿并出 Excel”“查超级小账套并横向对比”两个触发正例和“美化普通 Excel”“批量导入建账”两个反例。核对原题内容未变化。用实际技能调用或记录的请求核验只查数、原始 CSV、原表、副本、同号凭证定位及重分类试算，不把字符串检查当作助手行为验证。
- [ ] **7.6 重跑 7.2 和总回归。** 预期 OK，新题与原题全部可解析，纯查询无文件，三个原操作各走原路。回读所有修改文件检查 BOM、中文和链接。核对 Git 差异，确认无测试明细、客户文件、主程序改动和未授权提交。

## Plan Self-Review 与交付证据

| 需求 | 任务及可核验结果 |
|---|---|
| A01、A02 | 1、4、5、7。无第三方依赖，直传、直连、混合路由正确，只查数和三种原操作不误入写入器 |
| A03 | 5。逐页取全、重放条件、CSV 等价及回退分别记录，模拟与真实联调分列 |
| A04、A05 | 2、3、6。单层表头、样式、打印、跨账来源和说明页可核对 |
| A06、A07 | 1～4。空零、末行扩位、超限文本、静态核对值及原值逐格保真 |
| A08、A09 | 2～4、6。计算依赖、去重范围、公式缓存及真实编辑联动 |
| A10、A11 | 2、3、6。阈值左右、双字体、百万行实写及续表分界 |
| A12、A13、A14 | 1、4、5。部分完成、失败原因、并发重名、清理边界、损坏样本拒绝交付 |
| 三档性能 | 6。200、1,000、5,000／8,000 毫秒的判定、五次实测和全程计时 |

阶段 4 每个循环留存失败原因、通过命令、退出码和实际测试数。性能、真实账套联调、Excel 与 WPS 实机各列证据和缺口。阶段 5 按需求逐项复核，阶段 6 核对说明与变更记录后再处理版本交付。计划中的预期值均不代表测试已经通过。
