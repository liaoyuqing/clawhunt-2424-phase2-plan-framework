# 二期规划文档框架与方向评估打分表（S6-PLAN-001）

会员空间平台二期规划的**统一文档框架**与**技术方向评估口径**：
后续各预研工单按本仓库的同一套格式交付，核心团队统一验收与集成。

本仓库交付四件事：

1. `docs/phase2-plan-outline.md` —— 二期规划总文档目录（9 章，每章写明产出来源与篇幅建议）。
2. `templates/direction-scorecard-template.md` —— 方向评估卡模板（9 个栏目）。
3. `templates/phase2-direction-scoring-template.xlsx` —— 打分表模板（5 维度，1/3/5 分锚点，加权总分为 SUMPRODUCT 公式）。
4. `examples/` —— 虚构方向「会员积分商城」的完整填写示例（评估卡 + 打分表）。

## 一、目录结构

```text
.
├── README.md                              本文件
├── docs/
│   └── phase2-plan-outline.md             AC1：二期规划总文档目录（框架模板）
├── templates/
│   ├── direction-scorecard-template.md     AC2：方向评估卡模板（9 栏目）
│   ├── phase2-direction-scoring-template.xlsx  AC2：打分表模板（含加权公式）
│   └── scoring-rubric.md                   打分口径、锚点与加权公式说明
├── examples/
│   ├── direction-scorecard-example.md      AC3：虚构方向「会员积分商城」评估卡填写示例
│   └── phase2-direction-scoring-example.xlsx   AC3：同一方向的打分表填写示例
├── scripts/
│   ├── scoring_data.py                    5 维度权重与锚点的唯一事实源
│   ├── build_xlsx.py                      生成模板与示例两份 xlsx
│   ├── xlsx_formula_eval.py               仓库自带的最小 Excel 公式求值器
│   ├── check_plan_framework.py            自检脚本（AC1/AC2/AC3 全量断言）
│   ├── check_deliverables.py              交付物清单与本单范围复核（第二轮）
│   └── stage_release.py                   生成发布目录 release/（仓库内容来源）
└── evidence/
    ├── framework-check.log                自检脚本完整输出
    ├── deliverables-check.log             交付物清单复核输出
    ├── excel-formula-check.log             Excel 公式求值实测输出（两条独立路径）
    └── ac-states.log                      AC × 状态项 × 期望值 × 实测值 × 证据文件
```

## 二、依赖与运行环境

### 2.1 运行依赖

| 项 | 版本 | 用途 |
| --- | --- | --- |
| Python | 3.11 或更高 | 运行自检脚本与 Excel 生成脚本 |
| openpyxl | 3.1.5 | 读写 .xlsx（生成模板、读回公式串） |
| formulas | **不锁定版本，可不装** | 独立公式求值引擎，只用于给 AC3 多加一条交叉验证；只要环境里 `import formulas` 成功就自动参与，失败/未装则该条记 `SKIP`，不影响 `RESULT`（见 2.6） |

### 2.2 非依赖（明确不引入）

- 不依赖数据库、Redis、消息队列；本单不连任何中间件，也不需要连。
- 不依赖后端框架（FastAPI）、前端构建链（React / TDesign）、微信开发者工具。
- 不引入任何向境外发送数据的第三方 SDK，不引入任何境外服务。
- 本单不涉及客户真实数据，全部示例数据为虚构数据。

### 2.3 安装

```bash
python -m pip install -r requirements.txt     # 只有 openpyxl==3.1.5

# 可选：安装独立公式求值引擎做交叉验证。不装也能跑，自带求值器足以完成 AC3 校验
# 可选：想多一条交叉验证就自行安装任意可用版本的 formulas（本仓库不锁定版本）
# python -m pip install formulas
# 不装也完全不影响任何 AC：必过路径只用 openpyxl
```

### 2.4 运行

```bash
# 1) 重新生成两份 xlsx（可选，仓库里已带生成结果）
python scripts/build_xlsx.py

# 2) 第一轮验证：按需求逐条自检（AC1 / AC2 / AC3）
python scripts/check_plan_framework.py --log evidence/framework-check.log

# 3) 第二轮验证：按本单范围与交付物清单复核
python scripts/check_deliverables.py --log evidence/deliverables-check.log

# 4) 生成发布目录（仓库内容的唯一来源）
python scripts/stage_release.py
```

### 2.5 预期输出

两个自检脚本都以 `RESULT: PASS` 结尾并返回退出码 0；失败时打印 `RESULT: FAIL` 并返回退出码 1。
`scripts/check_plan_framework.py` 的最后四行固定为：

```text
INFO   示例方向 会员积分商城（虚构示例方向） 的 5 维得分 [4, 3, 3, 2, 4]
INFO   加权总分公式 =ROUND(SUMPRODUCT($B$4:$B$8,F4:F8),2)
CHECK [HYGIENE] 交付文件无密钥形态字符串                                   PASS | 命中: 无
RESULT: PASS
```

### 2.6 可选依赖缺失时的行为（可复现性）

`formulas` **不是运行依赖**，只是给 AC3 多加一条独立交叉验证。是否必需，看两点即可：

1. `scripts/xlsx_formula_eval.py` 只 import `openpyxl`，是本仓库自带的求值器，AC3 的必过证据由它 + 手算复核提供；
2. `scripts/check_plan_framework.py` 用 `try: import formulas / except Exception` 包裹取用，取不到时把该条 CHECK 记为 `SKIP`（不计失败、不影响 `RESULT`）。

实测（新建干净 venv，只装 `openpyxl==3.1.5`；`python -c "import formulas"` 报 `ModuleNotFoundError: No module named 'formulas'`）：

```text
$ python scripts/check_plan_framework.py
CHECK [AC3] 路径1 formulas 引擎交叉验证（可选依赖）                      SKIP | formulas 不可用: No module named 'formulas'
INFO   CHECK 总数 86，通过 85，失败 0
RESULT: PASS
EXIT=0

$ python scripts/check_excel_formula.py
[path-1 formulas engine] SKIPPED | No module named 'formulas'
[verdict] 求值路径 2 条，与手算期望值 3.25 逐位比对 | 一致=True
RESULT: PASS
EXIT=0

$ python scripts/check_deliverables.py
INFO   CHECK 总数 27，通过 27，失败 0
RESULT: PASS
EXIT=0
```

完整输出见 `evidence/optional-dep-offline.log`。装了 `formulas` 时是 89 条 CHECK 全 PASS、三条求值路径一致（见 `evidence/framework-check.log`、`evidence/excel-formula-check.log`）。**两种环境都 `RESULT: PASS`**，复现不依赖任何未声明的第三方包。

### 2.7 mock、外部账号与权限说明

- 本单**没有外部依赖**：不连数据库、不连 Redis、不连任何第三方服务、不需要外部账号。
- 唯一的后续对接点是**文档层面**的：评估卡里列出的表名与接口名是设计稿命名，
  与一期实际表名以对应工单为准；示例表已按「用接口桩 / mock 先行」的口径标注（如
  `GET /api/v1/members/{member_id}/points-account`）。仓库里**不含任何 mock 服务代码**，
  因为本单是文档类交付。
- 无密钥、无环境变量依赖：仓库不含任何 `.env` 文件，也不读取任何凭据。

## 三、逐条复现

### AC1 —— 总文档目录不少于 8 章，每章写明产出来源与篇幅建议

- **入口/输入**：`docs/phase2-plan-outline.md`
- **操作**：`python scripts/check_plan_framework.py`
- **预期结果**：编号章节数 ≥ 8；每章正文都含「产出来源」与「篇幅建议」两个小节；
  覆盖需求点名的 8 个主题（一期上线数据回顾、二期目标、四个技术方向、新会所复制、
  多会所数据模型结论、风险与依赖、路线图、附录）。
- **实测值**：见下方第 4 节的真实输出与 `evidence/framework-check.log`。
- **证据文件**：`evidence/framework-check.log`、`evidence/ac-states.log`。

### AC2 —— 评估卡模板 9 个栏目；打分表 5 个维度都有 1/3/5 分锚点

- **入口/输入**：`templates/direction-scorecard-template.md`、
  `templates/phase2-direction-scoring-template.xlsx`、`templates/scoring-rubric.md`
- **操作**：`python scripts/check_plan_framework.py`
- **预期结果**：9 个栏目标题齐全（要解决的业务问题、目标用户角色、方案选项、推荐方案与理由、
  对一期系统的改动面、工作量估算、主要风险与缓解、外部依赖、上线前置条件）；
  5 个维度（价值、紧迫度、技术风险、实施成本、合规风险）各有 1 分、3 分、5 分锚点，
  且锚点在 `scripts/scoring_data.py`、口径 Markdown、Excel 三处**逐字一致**（drift check）。
- **实测值**：见下方第 4 节与 `evidence/framework-check.log`。
- **证据文件**：`evidence/framework-check.log`、`evidence/ac-states.log`。

### AC3 —— 虚构示例「会员积分商城」填写完整，加权总分在 Excel 中自动计算且结果正确

- **入口/输入**：`examples/direction-scorecard-example.md`、
  `examples/phase2-direction-scoring-example.xlsx`
- **操作**：`python scripts/check_plan_framework.py`
- **预期结果**：
  1. 评估卡 9 个栏目全部填写（非空、正文长度达标）。
  2. 打分表 `Scoring!G10` 是公式串 `=ROUND(SUMPRODUCT($B$4:$B$8,F4:F8),2)`，**不是硬编码数值**；
     `Scoring!B9` 是 `=SUM(B4:B8)`，`Scoring!G13` 是一致性核对公式。
  3. 两条独立求值路径都算出 **3.25**：路径 1 = `formulas` 引擎；路径 2 = 仓库自带的
     `scripts/xlsx_formula_eval.py`。两者与示例手算期望值 `Scoring!G12 = 3.25` 相等，
     `Scoring!G13` 求值为「一致」。
- **实测值**：见下方第 4 节与 `evidence/excel-formula-check.log`。
- **证据文件**：`evidence/excel-formula-check.log`、`evidence/framework-check.log`、
  `evidence/ac-states.log`。

## 四、真实实测输出

以下为在本机实跑命令的真实输出（完整版见 `evidence/` 目录，退出码均为 0）。

### 4.1 自检脚本（AC1 / AC2 / AC3）

```text
$ python scripts/check_plan_framework.py --log evidence/framework-check.log
...
CHECK [AC1] 编号章节数 >= 8                                     PASS | 实际 9 章（1,2,3,4,5,6,7,8,9）
CHECK [AC1] 每章写明产出来源                                       PASS | 缺失章节: 无
CHECK [AC1] 每章写明篇幅建议                                       PASS | 缺失章节: 无
CHECK [AC1] 覆盖需求点名的 8 个章节主题                              PASS | 缺失主题: 无
CHECK [AC2] 栏目 9 上线前置条件 存在                                 PASS | 模板正文 226 字符
CHECK [AC3] 示例表 G10 是 SUMPRODUCT 公式串（非硬编码）                 PASS | '=ROUND(SUMPRODUCT($B$4:$B$8,F4:F8),2)'
CHECK [AC3] 路径1 formulas 结果 = 期望总分                         PASS | 求值 3.25 / 期望 3.25
CHECK [AC3] 路径2 自带求值器结果 = 期望总分                             PASS | 求值 3.25 / 期望 3.25
CHECK [AC3] 两条求值路径结果一致                                     PASS | formulas 3.25 vs 自带求值器 3.25
CHECK [AC3] G13 核对结果显示「一致」                                 PASS | '一致'
CHECK [AC3] 百分制换算正确                                        PASS | 65.0
INFO   CHECK 总数 89，通过 89，失败 0
RESULT: PASS
$ echo $?
0
```

### 4.2 Excel 公式求值实测（AC3 的核心证据）

```text
$ python scripts/check_excel_formula.py
[read-back] Scoring!G10 (data_only=False) = '=ROUND(SUMPRODUCT($B$4:$B$8,F4:F8),2)'
[read-back] Scoring!B9  (data_only=False) = '=SUM(B4:B8)'
[read-back] Scoring!G12 (data_only=False) = 3.25
[path-1 formulas engine] Scoring!G10 = 3.25
[path-1 formulas engine] Scoring!G13 = 一致
[path-2 repo evaluator ] Scoring!G10 = 3.25
[path-2 repo evaluator ] Scoring!G13 = 一致
[manual recompute] 4*0.30 + 3*0.20 + 3*0.15 + 2*0.20 + 4*0.15 = 3.25
[manual recompute] percent = 3.25 / 5 * 100 = 65.0
[verdict] 3 条求值路径一致（3.25 == 3.25 == 3.25）
RESULT: PASS
$ echo $?
0
```

完整输出见 `evidence/excel-formula-check.log`。

## 五、Excel 打开时自动重算的前提，以及怎么核对

### 5.1 前提

打分表里的加权总分**不是写死的数字**，而是公式串：

| 单元格 | 公式 | 含义 |
| --- | --- | --- |
| `G4:G8` | `=F4*$B4` | 逐维加权得分（得分 × 该维度权重） |
| `B9` | `=SUM(B4:B8)` | 权重合计，改权重后必须仍为 1.00 |
| `G10` | `=ROUND(SUMPRODUCT($B$4:$B$8,F4:F8),2)` | **加权总分**（满分 5.00） |
| `G11` | `=ROUND(G10/5*100,1)` | 百分制得分（满分 100） |
| `G12` | 手填常量 | 填写者手算的期望总分 |
| `G13` | `=IF(ROUND(G10,2)=ROUND(G12,2),"一致","不一致")` | 公式值与期望值自动核对 |

`G10`、`G11`、`G13` 是公式单元格，**用 Excel / WPS / LibreOffice 打开时会自动重算**。
权重单元格 `B4:B8` 是可改的常量，公式引用它们，所以改权重或改得分后总分自动变。

### 5.2 三种核对办法

1. **表格软件里看**（最直观）：打开 xlsx，看 `Scoring!G10` 的数值，
   再对照 `Scoring!G12` 手填值与 `Scoring!G13` 的「一致 / 不一致」。
2. **Python 读回公式串**：`openpyxl.load_workbook(path, data_only=False)`，
   读到的是 `'=ROUND(SUMPRODUCT($B$4:$B$8,F4:F8),2)'` 这样的公式串本身，
   这就证明它不是硬编码数值。
3. **Python 求值**：用 `scripts/xlsx_formula_eval.py`（仓库自带）或 `formulas` 引擎求值，
   结果都应为 3.25。命令见第 2.4 节的 `scripts/check_excel_formula.py`。

> 注意：用 `openpyxl` 以 `data_only=True` 读取时，拿到的是**上次被表格软件保存时缓存的值**，
> 本仓库的 xlsx 由 openpyxl 直接生成、从未经表格软件保存，所以该模式下读到的是 `None`。
> 要核对请用上面第 2、3 种办法，或直接用表格软件打开。

## 六、二期四个技术方向怎么用这套口径

四个方向 —— 资源图谱完整版、Agent 运行时、企业微信接入、开放平台 —— 一律使用同一张评估卡
与同一份打分表口径，保证可横向比较：

| 方向 | 规划文档章节 | 评估卡 | 打分表 |
| --- | --- | --- | --- |
| 资源图谱完整版 | `docs/phase2-plan-outline.md` 第 4.1 节 | `templates/direction-scorecard-template.md` | `templates/phase2-direction-scoring-template.xlsx` |
| Agent 运行时 | 第 4.2 节 | 同上 | 同上（每方向复制一份 Scoring 工作表） |
| 企业微信接入 | 第 4.3 节 | 同上 | 同上 |
| 开放平台 | 第 4.4 节 | 同上 | 同上 |

本单给出的是**框架与口径**，四个方向的实际填写由二期各预研工单完成；
`examples/` 里的「会员积分商城」是虚构方向，用来演示填法与公式校验流程。

## 七、数据与保密

- 全部示例数据为虚构数据，不含任何真实个人信息或企业信息。
- 交付物中不出现客户名称或任何真实会员单位名称。
- 系统私有化部署、数据主权归客户的约定，已在评估卡模板「外部依赖」栏目与
  `docs/phase2-plan-outline.md` 第 7 章固化为必答项（是否涉及数据出境、是否引入境外第三方 SDK）。
- 仓库不含任何密钥、口令、环境变量文件或本机绝对路径。
