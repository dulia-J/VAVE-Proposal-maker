# VAVE 全链路 I/O 工件契约与溯源规范

## 1. 目录物理隔离契约
- **过程复核区**：`outputs/audit_trail/<run_id>/<phase>/`（`<phase>` ∈ `{P0, P1, P2, P3, P4, P5}`），保存每阶段输入快照、分析中间表、SOP 执行记录（含 `REJECT` 与 `DROP` 全量记录）、`P4/final_manifest.json`、`P5/p5_roi_decision.(json|md)`、`_loopback_history/` 归档及独立校验报告 `gate_report.json`。
- **终版交付区**：`outputs/final/` 根目录下直接交付（不建运行子目录、不含 `.json` 或过程杂件），仅在 `P4` 门禁 `PASS` 后生成：
  - `YYYYMMDD_<零部件名称>_v<X.Y>.xlsx`（同日同零部件重复生成自动递增版本号如 `v1.0 → v1.1`，统一人民币 CNY 口径），采用 **2-Sheet 人审 / 溯源严格分离结构**：
    - Sheet 1 `降本提案汇总（人审页）`（固定 12 列 `A~L`）：`提案包编号`、`对应组件/子总成名称`、`对应零部件名称`、`降本方案核心内容`、`预估降本幅度(%)`、`预计单车降本(CNY)`、`预估B+C投入(CNY)`、`预计实施周期(月)`、`主要工程风险与落地必做验证`、`伴随增本与对冲说明`、`专家评审意见`（留空供人审）、`备注`（单车降本依据与 B+C 数据属性来源）；严禁出现任何过程字段或 `REJECT`/`DROP`/`HOLD_BACKUP`；
    - Sheet 2 `全量过程与证据溯源页`（29 列 `A~AC` + 嵌入式 `§C` 台账）：以唯一 `提案包编号`（A 列）关联 Sheet 1，完整留存五维打分、冻结权重、`BASELINE=3.00`、组件层级路径、FAST-FMEA 风控、证据来源、黄签、`CALC:` 推导式及 B+C 分项明细与来源分级；**严禁含任何 `REJECT` 或 `DROP` 行**；
  - `YYYYMMDD_<零部件名称>_v<X.Y>.md`：同名双段隔离报告（第一部分管理层与工程人审 12 列表；第二部分附录全量 29 列溯源台账与黄签清单）。
- **终版指纹契约**：`outputs/audit_trail/<run_id>/P4/final_manifest.json`（含 `final_shortlisted_count`、`final_reject_count: 0`、`final_drop_count: 0`、`excluded_reject_ids`、`excluded_drop_ids`、`audit_trail_path`、`deliverables`）。

## 2. 标准化 `evidence_source` 溯源正则契约
所有阶段工件的每条核心记录、数值与结论均必须包含非空 `evidence_source` 字段，且匹配正则：
`^(INPUT|DICT|SOP|CALC|RESEARCH):.+`

| 前缀 | 适用场景 | 示例 |
|---|---|---|
| `INPUT:` | 直接取自 RD 输入表或上下文卡单元格 | `INPUT:RD-BOM输入表!R9` / `INPUT:项目上下文与商业约束卡!B8` |
| `DICT:` | 取自 `01-边界治理与成本字典` 公开参数 | `DICT:materials.HSS-590` / `DICT:finish.局部镀银` |
| `SOP:` | 依据 `SOPs/` 或补齐参考规范条款 | `SOP:SOP-E4#2.1` / `SOP:SOP-E3#2.1` |
| `CALC:` | 由上游已溯源字段经明确数学公式导出 | `CALC:MIN(0.95,finish_cost/est_index)` |
| `RESEARCH:` | 无 SOP 环节经调研沉淀的工程/行业依据 | `RESEARCH:ref-p36-convergence-and-dedup#2` |

## 3. 各阶段核心输出 Schema 摘要
- **P0**：`input_snapshot.json`、`p0_inspection.json`、`missing_data_checklist.md`（阻塞时）、`gate_report.json`。
- **P1**：`p1_cost_baseline.json`、`p1_cost_baseline.md`、`gate_report.json`。
- **P2**：`p2a_functions.json`、`p2b_scoring.json`、`p2c_value_matrix.json`、`p2d_fast.json`、`p2d_fast.md`、`gate_report.json`。
- **P3**：`p3_1_first_principles.json` ~ `p3_5_material_bop.json`、`p3_6_convergence_pool.json`、`p3_6_convergence_pool.md`、`gate_report.json`。
- **P4**：`p4_full_evaluation_incl_reject.json`、`p4_fmea_baseline.json`、`p4_merged_shortlist.json`、`final_manifest.json`、`gate_report.json`；门禁 `PASS` 后另直出至 `outputs/final/YYYYMMDD_<零部件名称>_v<X.Y>.(xlsx|md)`（禁止在 `outputs/final/` 下新建 `<run_id>` 子目录）。
- **P5**：`p5_roi_decision.json`、`p5_roi_decision.md`、`target_gap_report.md`（未达标时）、`gate_report.json`。

## 4. `gate_report.json` 标准结构与单向哈希门禁
- 每阶段 `PASS` 由**独立只读 QA 子代理**签发时自动写入 `verifier_mode`、`baseline_lock_status`、`input_sha256`、`upstream_input_hashes`、`artifact_hashes` 与 `final_deliverable_hashes`（P4/P5），并透传 `warnings`；下游脚本与状态机 `check_unlock()`/`record_gate()` 强制校验全上游链哈希一致且未触发熔断；`P2~P5` 含强制防污染泄露扫描（`QA-P2-09` / `QA-P3-06` / `QA-P4-11` / `QA-P5-05`）。
```json
{
  "run_id": "<run_id>",
  "phase": "P0|P1|P2|P3|P4|P5",
  "status": "PASS|FAIL|BLOCKED",
  "verifier_mode": "INDEPENDENT_SUBAGENT|CLI_AUDIT",
  "baseline_lock_status": "PASS|FAIL",
  "qa_blind_review_path": "<phase>/qa_blind_review.md",
  "checked_at": "ISO-8601",
  "input_sha256": "<sha256>",
  "upstream_input_hashes": {"<phase>/<input.json>": "<sha256>"},
  "artifact_hashes": {"<phase>/<file>": "<sha256>"},
  "final_deliverable_hashes": {"<final_file>": "<sha256>"},
  "assertions": [
    {"id": "QA-...", "rule": "...", "expected": "...", "actual": "...", "status": "PASS|FAIL|BLOCKED"}
  ],
  "blocking_errors": [],
  "warnings": [],
  "yellow_signs": []
}
```
