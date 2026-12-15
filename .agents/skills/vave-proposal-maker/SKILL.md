---
name: vave-proposal-maker
description: >-
  Orchestrates the end-to-end automated VAVE workflow from RD input validation (P0)
  through cost baselining (P1), function/FAST analysis (P2), five-lens innovation (P3),
  benchmark evaluation and FAST-FMEA export (P4), to dual-track anti-fabrication ROI
  decision (P5) with strict stage gates, automated loopback, and output isolation.
  Use when running a full or partial VAVE analysis on an RD BOM workbook.
---

# VAVE Proposal Maker 全链路主控入口 (`vave-proposal-maker`)

## 核心铁律（不可逾越）
1. **基准资产只读**：严禁修改 `RD_输入模版-v4.0.xlsx`、`SOPs/*.md` 及受 `.agents/skills/vave-qa-gatekeeper/references/baseline_hashes.json` 锁定的核心基准资产。
2. **零臆想、独立子代理盲审与全链哈希熔断锁**：任何阶段推进前必须通过 `invoke_subagent` 启动**全新只读隔离上下文的独立质检子代理**执行 [vave-qa-gatekeeper](../vave-qa-gatekeeper/SKILL.md) 签发 `gate_report.json`（含 `verifier_mode: "INDEPENDENT_SUBAGENT"`、`status == "PASS"`、`input_sha256`、`upstream_input_hashes`、`artifact_hashes`、`baseline_lock_status`）与 `qa_blind_review.md`；主控/生产代理严禁在同一会话内自跑质检自签放行。`check_unlock()` 与 `record_gate()` 强制核验熔断状态与 P0..Pk 全链哈希；真人类专家仅在 `GATE-03`（`host_home_post=RD` 或未声明）、目标缺口/熔断超限裁决、Sheet 1 `专家评审意见` 及量产前核价/DV 试验闭环时介入，其余中间质量/数学/机理验签均由独立子代理自动闭环。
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
   `python .agents/skills/vave-proposal-maker/scripts/pipeline_state.py init --run-dir outputs/audit_trail/<run_id> --final-dir outputs/final --input <input.xlsx>`
2. **执行 P0 + P1**：调用 [vave-p0-p1-intake-cost](../vave-p0-p1-intake-cost/SKILL.md) 完成 P0 体检（仅产出 `p0_inspection.json`/`missing_data_checklist.md`） → **委托独立只读 QA 子代理**运行 `vave-qa-gatekeeper` 验签 P0（若 `BLOCKED` 立即中止并输出清单） → 执行 P1 成本基线 → **委托独立只读 QA 子代理**验签 P1。
3. **执行 P2**：检查 `check-unlock --phase P2`，调用 [vave-p2-function-fast](../vave-p2-function-fast/SKILL.md) → **委托独立只读 QA 子代理**盲审并验签 P2（若发现安全/法规漏项，按 `LOOP-01` 回退 P1 一次）。
4. **执行 P3**：检查 `check-unlock --phase P3`，调用 [vave-p3-innovation](../vave-p3-innovation/SKILL.md) → **委托独立只读 QA 子代理**盲审材料方向/五棱镜并验签 P3。
5. **执行 P4 并隔离交付**：检查 `check-unlock --phase P4`，调用 [vave-p4-eval-fmea](../vave-p4-eval-fmea/SKILL.md) 导出 `outputs/final/YYYYMMDD_<零部件名称>_v<X.Y>.(xlsx|md)` → **委托独立只读 QA 子代理**验签 P4（强制自动解析 `final_dir`，含 2-Sheet 人审12列+溯源29列、`QA-P4-13~17`、物理隔离校验与 `qa_blind_review.md`）。若高降本方案全被红线否决，执行 `pipeline_state.py loopback --loop LOOP-02` 回退 `P3` 一次。
6. **执行 P5 双轨 ROI 决策与终版权威回写**：检查 `check-unlock --phase P5`，调用 [vave-p5-roi-decision](../vave-p5-roi-decision/SKILL.md) 完成 `MUTEX-*` 唯一主推消歧、同件乘法衰减、双轨防编造 ROI / `P_breakeven` / `TARGET_GAP_REPORT`、`GATE-03` 校验，并自动同步权威回写 `outputs/final/` 消除 `P4_PREVIEW_PENDING_P5` → **委托独立只读 QA 子代理**验签 P5（含 `QA-P5-06` 终版回写后全量数值与污染重检；若 `host_home_post=RD` 或未声明且无真实外部审批凭据，如实挂起 `HOLD_GATE_03` 移交真人复核）。若 Track A 回收期超上限，执行 `pipeline_state.py loopback --loop LOOP-03` 回退 `P4` 一次。
7. **门禁重试、熔断硬锁与输入契约校验**：`P0=0`（立即中止）；`P1~P5` 单阶段最多返工 `2` 次，`LOOP-01/02/03` 各最多 `1` 次，超限触发 `CIRCUIT_BREAKER_TRIPPED` / `LOOP_CIRCUIT_BREAKER` 并锁定状态机禁止绕过重跑；各阶段均可通过 `pipeline_state.py scaffold --run-dir <dir> --phase <P2..P5>` 生成合契约 JSON 骨架，并通过 `pipeline_state.py validate-input --phase <P2..P5> --input <json> --run-dir <dir>` 做零执行前预检。
