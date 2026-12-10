# VAVE-Proposal-maker

**VAVE-Proposal-maker** 是一套面向汽车及制造工程研发的**全链路价值工程（VAVE / Value Engineering）自动化技能套件与标准化实操工作台（v4.x）**。系统内置 **7 个协同 Agent Skills**、**9 份标准化执行 SOP**、**19 表全公式 Excel 工作台**、**43 行透明成本基准字典**与**独立第三方质检门禁（QA Gatekeeper）**，覆盖从 RD BOM 输入体检（P0）到双轨防编造 ROI 终裁（P5）的完整闭环。

> **VAVE-Proposal-maker** is an end-to-end automated **Value Analysis / Value Engineering (VAVE)** workflow suite for automotive and manufacturing engineering. Built on **7 orchestrated Agent Skills**, **9 standardized SOPs**, a **19-sheet formula-driven Excel workbench**, a **transparent 43-row cost dictionary**, and an **independent SHA-256 QA gatekeeper**, it enforces strict anti-fabrication rules, safety redline interception, and human-review/traceability output isolation from BOM intake (`P0`) through dual-track ROI sign-off (`P5`).

---

## 核心架构与工作流（P0 → P5）

```mermaid
flowchart LR
    IN["RD BOM (.xlsx)<br/>RD_输入模版-v4.0"] --> P0["P0 输入体检与硬阻断<br/>vave-p0-p1-intake-cost"]
    P0 -->|QA Gate P0| P1["P1 四段式成本基线<br/>COST_L1 / L1_MIXED / L2 / L3"]
    P1 -->|QA Gate P1| P2["P2 功能分级 / 5人评分 / FAST<br/>vave-p2-function-fast"]
    P2 -->|QA Gate P2| P3["P3 五维创新与 P3-6 收敛<br/>vave-p3-innovation"]
    P3 -->|QA Gate P3| P4["P4 Stage1 红线与 FAST-FMEA<br/>vave-p4-eval-fmea"]
    P4 -->|QA Gate P4| P5["P5 双轨 ROI 与 MUTEX 决策<br/>vave-p5-roi-decision"]
    P5 -->|QA Gate P5| FINAL["终版隔离交付<br/>outputs/final/*.xlsx & *.md"]

    P2 -.->|LOOP-01 安全漏项| P1
    P4 -.->|LOOP-02 全被红线拦截| P3
    P5 -.->|LOOP-03 回收期超上限| P4
```

### 三泳道 Cost-FAST 手术导航示例

![ASSY-ELATCH-01 Cost-FAST 手术导航图](./fast_elatch_v4.png)

---

## 核心设计亮点

1. **防编造四级自适应成本模式（Zero-Fabrication Cost Engine）**：
   - `COST_L1`：全实价直采并核对总价锚差额；
   - `COST_L1_MIXED`：实价与四段式估算混合归一化求相对占比 `ci_share`；
   - `COST_L2`：基于总成合同/目标总价锚按相对占比拆分；
   - `COST_L3`：无单价且无总价锚时**严禁编造人民币合同单价**，仅输出守恒占比 `ci_share`、参考指数 `est_index` 与盈亏平衡总成单价门槛 $P_{\text{breakeven}}$，并自动挂载诚实黄签。
2. **双阶漏斗主分析锁定（L2 主分析 → 穿透 L3..Ln）**：
   - 支持任意深度 `L1..Ln` BOM；自动以 L2 子组件功能层为主分析层避免矩阵维数爆炸，再通过 `RULE-1 ~ RULE-4`（含 `P1!Q` 表面处理费活公式引用）将低价值子组件穿透至 L3 底层零件落地。
3. **跨领域客观打分与传递环归零**：
   - 5 席独立专业判据 `0-4` 矩阵强制评分，极差 `>=3` 触发事实仲裁收敛至 `<=2`，并校验互补误差 `=0` 与传递环 `=0`。
4. **独立第三方 QA 门禁与单向哈希锁（`vave-qa-gatekeeper`）**：
   - P0–P5 每一步出口均由独立只读门禁签发 `gate_report.json`（绑定 `input_sha256` 与 `artifact_hashes`），严禁未验签草稿流入下游或跨 `run_id` 上下文污染。
5. **双页人审 / 溯源物理隔离导出**：
   - `outputs/audit_trail/<run_id>/P0..P5/` 存全量过程快照、`REJECT`/`DROP` 废案与中间 JSON；
   - `outputs/final/YYYYMMDD_<零部件名称>_v<X.Y>.(xlsx|md)` 仅输出入围方案，且工作簿严格拆分 **Sheet 1 `降本提案汇总（人审页）`（12 列）** 与 **Sheet 2 `全量过程与证据溯源页`（29 列）**。

---

## 7 个核心 Agent Skills

| Skill 名称 | 职责范围 | 入口说明 |
|---|---|---|
| `vave-orchestrator` | 全链路状态机编排、前置输入拦截、`LOOP-01~03` 回环与熔断 | [SKILL.md](./.agents/skills/vave-orchestrator/SKILL.md) |
| `vave-p0-p1-intake-cost` | P0 三级必填硬阻断校验 & P1 四段式成本基线计算（43 行公开字典） | [SKILL.md](./.agents/skills/vave-p0-p1-intake-cost/SKILL.md) |
| `vave-p2-function-fast` | P2 动宾功能提取、5 专业 0-4 评分、双口径 VI/田中诊断与 Cost-FAST | [SKILL.md](./.agents/skills/vave-p2-function-fast/SKILL.md) |
| `vave-p3-innovation` | P3 五维创新发散（第一性原理/TRIZ/对标/DFMA/材工BOP）与 P3-6 收敛 | [SKILL.md](./.agents/skills/vave-p3-innovation/SKILL.md) |
| `vave-p4-eval-fmea` | P4 Stage 1 安全红线一票否决、5D 加权评价、AIAG-VDA FAST-FMEA 与隔离导出 | [SKILL.md](./.agents/skills/vave-p4-eval-fmea/SKILL.md) |
| `vave-p5-roi-decision` | P5 双轨防编造 ROI、`MUTEX-*` 去重、同件乘法衰减、`TARGET_GAP_REPORT` 与 `GATE-03` | [SKILL.md](./.agents/skills/vave-p5-roi-decision/SKILL.md) |
| `vave-qa-gatekeeper` | 独立第三方防幻觉质检与全阶段单向哈希门禁（含 22 项修复回归测试套件） | [SKILL.md](./.agents/skills/vave-qa-gatekeeper/SKILL.md) |

## 9 份标准化执行 SOP

| 编号 | 标准名称 | 覆盖阶段 / 作用 |
|---|---|---|
| `SOP-E1` | [成本检出与四段式估算标准](./SOPs/SOP-E1-成本检出与四段式估算标准.md) | `01` / `P0` / `P1`：三级必填、防重计价与 L1/L2/L3 成本模式 |
| `SOP-E2` | [三层功能分级FAST与5人评分标准](./SOPs/SOP-E2-三层功能分级FAST与5人评分标准.md) | `P0` / `P2a` / `P2d`：L2 主层锁定、四问判定树与 Cost-FAST |
| `SOP-E3` | [方案五维评价FMEA与三账ROI门禁标准](./SOPs/SOP-E3-方案五维评价FMEA与三账ROI门禁标准.md) | `P4` ~ `P7`：5D 客观锚点、FMEA S/O/D 与三账 ROI 压测 |
| `SOP-E4` | [多专业客观打分标准与组件功能成本分配规范](./SOPs/SOP-E4-多专业客观打分标准与组件功能成本分配规范.md) | `P2b` / `P2c`：5 专业独立判据 & `RULE-1 ~ RULE-4` 成本分配 |
| `SOP-I1` | [第一性原理降本创新流程](./SOPs/SOP-I1-第一性原理降本创新流程.md) | `P3-1`：物理方程拆解与隐含假设剥离 |
| `SOP-I2` | [TRIZ矛盾矩阵与裁剪实操流程](./SOPs/SOP-I2-TRIZ矛盾矩阵与裁剪实操流程.md) | `P3-2`：矛盾提取、物理分离与跨 L2 组件裁剪 |
| `SOP-I3` | [竞品拆解与跨行业对标流程](./SOPs/SOP-I3-竞品拆解与跨行业对标流程.md) | `P3-3`：参数化对标与 Worth 提取（无实拆严禁编数） |
| `SOP-I4` | [DFMA四问与ECRS精简流程](./SOPs/SOP-I4-DFMA四问与ECRS精简流程.md) | `P3-4`：最小零件四问扫描与 ECRS 工艺精简 |
| `SOP-I5` | [材工切换与BOP平台化流程](./SOPs/SOP-I5-材工切换与BOP平台化流程.md) | `P3-5`：材料/表面处理切换与 BOP 平台化降本 |

---

## 快速开始（Quick Start）

### 1. 环境准备

- Python 3.10+
- 安装依赖：

```bash
pip install -r requirements.txt
```

### 2. 准备输入文件

复制并填写项目根目录的标准模板 [RD_输入模版-v4.0.xlsx](./RD_输入模版-v4.0.xlsx)（包含 `RD-BOM输入表` 与 `项目上下文与商业约束卡` 两张核心表；模板第 22 列内置实时必填自检公式）。

### 3. 运行工作台生成 / 命令行执行

```bash
# 生成或校验标准输入模板与 5 表独立成本计算工具
python cost_calculator_v4.py

# 生成 19 表全公式 VAVE 实操工作台（VE-V8-实操工作台-v4.0.xlsx）及 Cost-FAST 导航图
python vave_v4_engine.py
```

### 4. 通过 Agent Skill 编排运行全链路

在支持 `.agents/skills/` 的 AI 编码助手（如 Antigravity / Codex / Claude Code 等）中直接调用：

```text
请使用 vave-orchestrator 对 ./RD_输入模版-v4.0.xlsx 执行 VAVE 全链路分析
```

或按阶段通过 CLI 调用（详细 JSON Schema 请参见 [input-schemas.md](./.agents/skills/vave-orchestrator/references/input-schemas.md)）：

```bash
# 1. 初始化运行目录（含前置输入拦截）
python .agents/skills/vave-orchestrator/scripts/pipeline_state.py init --run-dir outputs/audit_trail/demo_run --final-dir outputs/final --input ./RD_输入模版-v4.0.xlsx

# 2. P0 输入体检与 P0 QA 门禁
python .agents/skills/vave-p0-p1-intake-cost/scripts/p0_input_validator.py --input ./RD_输入模版-v4.0.xlsx --run-dir outputs/audit_trail/demo_run
python .agents/skills/vave-qa-gatekeeper/scripts/qa_gate_runner.py --phase P0 --run-dir outputs/audit_trail/demo_run

# 3. P1 成本基线与 P1 QA 门禁
python .agents/skills/vave-p0-p1-intake-cost/scripts/p1_cost_engine.py --run-dir outputs/audit_trail/demo_run
python .agents/skills/vave-qa-gatekeeper/scripts/qa_gate_runner.py --phase P1 --run-dir outputs/audit_trail/demo_run

# 4. 生成 P2~P5 输入骨架并做预检
python .agents/skills/vave-orchestrator/scripts/pipeline_state.py scaffold --run-dir outputs/audit_trail/demo_run --phase P2
```

### 5. 运行自动化验证与回归测试

```bash
# 12 项工作台与 SOP 交付物验收
python verify_v4_deliverables.py

# Skill 合规性、前置拦截、端到端交付与基准 SHA-256 冒烟测试
python .agents/skills/vave-qa-gatekeeper/scripts/run_smoke_tests.py

# 22 项修复全量定向回归测试（Sprint 2 / 3 / 4）
python .agents/skills/vave-qa-gatekeeper/scripts/run_all_22_fix_tests.py
```

> [!NOTE]
> 已知问题：`run_smoke_tests.py` 中 TEST 0 / 1A / 1B 均可通过；TEST 2 / 3 使用的 `ASSY-ELATCH-01` 内置 P2/P3 演示夹具早于当前更严格的 ORG-01 安全标识与 P3 结构化 `reasoning_matrix` 门禁，会被门禁正确拦截，待后续版本更新夹具。`verify_v4_deliverables.py`（12 项）与 `run_all_22_fix_tests.py`（22 项）全部通过。

---

## 仓库目录结构

```text
VAVE-Proposal-maker/
├── .agents/skills/                      # 7 个 VAVE 核心 Agent Skills、参考契约与 QA 测试套件
│   ├── vave-orchestrator/
│   ├── vave-p0-p1-intake-cost/
│   ├── vave-p2-function-fast/
│   ├── vave-p3-innovation/
│   ├── vave-p4-eval-fmea/
│   ├── vave-p5-roi-decision/
│   └── vave-qa-gatekeeper/
├── SOPs/                                # 9 份标准化执行 SOP (SOP-E1~E4, SOP-I1~I5)
├── tests/real_boms/                     # 基于 NHTSA 公开报告的真实汽车零部件 BOM 测试集
├── RD_输入模版-v4.0.xlsx                 # 22 列标准化研发 BOM 输入模板（含实时必填自检）
├── VAVE-组件成本标准计算工具-v4.0.xlsx   # 5 表独立标准成本计算与负向阻断演练工具
├── VE-V8-实操工作台-v4.0.xlsx            # 自动生成的 19 表全公式 VAVE 实操工作台
├── VE-V8-实操工作台-v4.1.xlsx            # 增强版 19 表全公式 VAVE 实操工作台
├── cost_calculator_v4.py                # 43 行透明成本基准字典与四段式计算内核
├── vave_v4_engine.py                    # 19 表工作台生成引擎与三泳道 Cost-FAST 渲染器
├── verify_v4_deliverables.py            # 12 项交付物全自动验收脚本
├── VAVE方法论与实操工作台执行指导手册-v4.0.md  # v4.0 执行指导手册
├── fast_elatch_v4.png                   # 三泳道 Cost-FAST 手术导航示例图
├── requirements.txt                     # Python 第三方依赖
├── LICENSE                              # Apache License 2.0
├── NOTICE                               # Apache 2.0 Attribution Notice
└── README.md
```

---

## 公开基准测试集来源说明

[tests/real_boms/](./tests/real_boms/sources.md) 中的 3 份真实汽车零部件测试 BOM（前悬架核心结构总成、轻量化后衣帽架焊接总成、后桥多连杆缺项阻断测试件）均严格摘录自美国国家公路交通安全管理局（NHTSA）公开技术报告 `DOT HS 811 666`（*Mass Reduction for Light-Duty Vehicles for Model Years 2017–2025*，2011 Honda Accord 公开数据），**零模拟、零涉密信息**。详见 [sources.md](./tests/real_boms/sources.md)。

---

## License

本项目基于 [Apache License 2.0](./LICENSE)（详见 [NOTICE](./NOTICE)）开源。欢迎通过 Issue 或 Pull Request 交流与改进！
