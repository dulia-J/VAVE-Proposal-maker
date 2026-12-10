---
name: vave-orchestrator
description: >-
  Orchestrates the end-to-end automated VAVE workflow from RD input validation (P0)
  through cost baselining (P1), function/FAST analysis (P2), five-lens innovation (P3),
  benchmark evaluation and FAST-FMEA export (P4), to dual-track anti-fabrication ROI
  decision (P5) with strict stage gates, automated loopback, and output isolation.
  Use when running a full or partial VAVE analysis on an RD BOM workbook.
---

# VAVE 全链路主控编排器 (`vave-orchestrator`)

## 核心铁律（不可逾越）
1. **基准资产只读**：严禁修改 `RD_输入模版-v4.0.xlsx`、`VE-V8-实操工作台-v4.1.xlsx`、`VE-V8-实操工作台-v4.0.xlsx`、`VAVE-组件成本标准计算工具-v4.0.xlsx` 及原始计算核心脚本。
2. **零臆想与单向哈希门禁硬锁**：任何阶段推进前必须由独立质检层 [vave-qa-gatekeeper](../vave-qa-gatekeeper/SKILL.md) 签发 `gate_report.json`（含 `status == "PASS"`、`input_sha256` 及 `artifact_hashes`）；P0 缺失立即中止，未验签或被篡改草稿严禁流入下游。
3. **防污染四严禁**：① 严禁读取 `outputs/final/` 下任何历史终版产物；② 严禁跨 `run_id` 读取其他历史 `outputs/audit_trail/` 数据；③ 严禁将 SOP 附录示范案例的件号、工艺假设或结构套入当前零件；④ 保持跨材料/跨工艺/跨结构与 `L1..Ln` 任意深度 BOM 的通用建模。
4. **产物物理隔离**：过程快照、中间 JSON（含 `P4/final_manifest.json`、`REJECT`、`DROP` 与 `P5` 决策报告）全部存至 `outputs/audit_trail/<run_id>/P0..P5/`；终版直接落盘至 `outputs/final/YYYYMMDD_<零部件名称>_v<X.Y>.(xlsx|md)`（**2-Sheet 严格人审/溯源分离**：Sheet 1 `降本提案汇总（人审页）` 12 列含 `对应组件/子总成名称`/`对应零部件名称`/`专家评审意见`/`备注`，Sheet 2 `全量过程与证据溯源页` 29 列，严禁在人审页泄露过程码或含 `REJECT/DROP`/过程杂件）。

## 前置输入拦截规范（无输入 / 不可识别输入）
- 在调用 `init` 或创建任何 `outputs/` 目录前，必须确认用户已提供符合 `RD_输入模版-v4.0.xlsx` 结构的 `.xlsx` 文件（含 `RD-BOM输入表` 与 `项目上下文与商业约束卡`）。
- 若未附带输入文件、路径不存在、非 `.xlsx` 或缺少标准工作表/表头，**立即中止，严禁创建运行或输出目录**，直接返回 [p0_input_validator.py](../vave-p0-p1-intake-cost/scripts/p0_input_validator.py) 定义的简洁《VAVE Skill 操作指引》（含 `RD_输入模版-v4.0.xlsx` 路径与 `.xlsx` 格式、必填工作表与关键必填项摘要、标准调用示例）。

## 渐进式参考契约
- 工件 Schema 与溯源正则规范：[io-contracts.md](./references/io-contracts.md)
- 各阶段结构化输入 JSON Schema：[input-schemas.md](./references/input-schemas.md)
- 回退、重试上限与熔断协议：[loopback-protocol.md](./references/loopback-protocol.md)
- 状态机管理脚本：[pipeline_state.py](./scripts/pipeline_state.py)

## 标准编排步骤
1. **初始化运行目录（内置前置拦截）**：
   `python .agents/skills/vave-orchestrator/scripts/pipeline_state.py init --run-dir outputs/audit_trail/<run_id> --final-dir outputs/final --input <input.xlsx>`
2. **执行 P0 + P1**：调用 [vave-p0-p1-intake-cost](../vave-p0-p1-intake-cost/SKILL.md) 完成 P0 体检 → 调用 `vave-qa-gatekeeper` 验 P0（若 `BLOCKED` 立即向用户输出《缺失数据明细与补充清单》并终止） → 执行 P1 成本基线 → `vave-qa-gatekeeper` 验 P1。
3. **执行 P2**：检查 `check-unlock --phase P2`，调用 [vave-p2-function-fast](../vave-p2-function-fast/SKILL.md) → `vave-qa-gatekeeper` 验 P2（若发现安全/法规漏项，按 `LOOP-01` 回退 P1 一次）。
4. **执行 P3**：检查 `check-unlock --phase P3`，调用 [vave-p3-innovation](../vave-p3-innovation/SKILL.md) → `vave-qa-gatekeeper` 验 P3。
5. **执行 P4 并隔离交付**：检查 `check-unlock --phase P4`，调用 [vave-p4-eval-fmea](../vave-p4-eval-fmea/SKILL.md) 导出 `outputs/final/YYYYMMDD_<零部件名称>_v<X.Y>.(xlsx|md)` → `vave-qa-gatekeeper` 验 P4（含 2-Sheet 人审12列+溯源29列、`QA-P4-13~17` 统一 CNY、评分锚点、人审纯洁性/1:1关联/B+C数据来源与物理隔离校验）。若高降本方案全被红线否决，执行 `pipeline_state.py loopback --loop LOOP-02` 回退 `P3` 一次。
6. **执行 P5 双轨 ROI 决策与终版权威回写**：检查 `check-unlock --phase P5`，调用 [vave-p5-roi-decision](../vave-p5-roi-decision/SKILL.md) 完成 `MUTEX-*` 唯一主推消歧、同件乘法衰减、双轨防编造 ROI / `P_breakeven` / `TARGET_GAP_REPORT`、`GATE-03` 校验，并自动同步权威回写 `outputs/final/` 消除 `P4_PREVIEW_PENDING_P5` → `vave-qa-gatekeeper` 验 P5（含 `QA-P5-06`）。若 Track A 回收期超上限，执行 `pipeline_state.py loopback --loop LOOP-03` 回退 `P4` 一次。
7. **门禁重试与输入契约校验**：`P0=0`（立即中止）；`P1~P5` 单阶段最多返工 `2` 次，`LOOP-01/02/03` 各最多 `1` 次，超限触发 `LOOP_CIRCUIT_BREAKER`；各阶段均可通过 `pipeline_state.py scaffold --run-dir <dir> --phase <P2..P5>` 生成合契约 JSON 骨架，并通过 `pipeline_state.py validate-input --phase <P2..P5> --input <json>` 做零执行前预检。
